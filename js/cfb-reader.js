/*!
 * cfb-reader.js — đọc container OLE2/CFB (Compound File Binary) ở mức tối giản, chỉ để đọc.
 *
 * Mục đích: tách các stream cần thiết (EncryptionInfo, EncryptedPackage) và nhận diện
 * định dạng Office cũ (.xls/.doc/.ppt) để đưa ra thông báo phù hợp.
 * Thuần JS, không phụ thuộc DOM, không ghi/sửa container.
 */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.CfbReader = api;
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  var FREESECT = 0xffffffff;
  var ENDOFCHAIN = 0xfffffffe;
  var MAX_CHAIN = 4000000;

  function makeError(code) {
    var err = new Error('Container OLE2 không hợp lệ hoặc đã hỏng.');
    err.code = code;
    return err;
  }

  function toBytes(input) {
    if (input instanceof Uint8Array) return input;
    if (typeof ArrayBuffer !== 'undefined' && input instanceof ArrayBuffer) {
      return new Uint8Array(input);
    }
    if (typeof ArrayBuffer !== 'undefined' && ArrayBuffer.isView(input)) {
      return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
    }
    throw makeError('CFB_INPUT');
  }

  function readU16(bytes, off) {
    return bytes[off] | (bytes[off + 1] << 8);
  }

  function readU32(bytes, off) {
    return (bytes[off] | (bytes[off + 1] << 8) | (bytes[off + 2] << 16) | (bytes[off + 3] << 24)) >>> 0;
  }

  function readU64(bytes, off) {
    var lo = readU32(bytes, off);
    var hi = readU32(bytes, off + 4);
    return hi * 0x100000000 + lo;
  }

  function isCfb(input) {
    var bytes;
    if (input == null) return false;
    try {
      bytes = toBytes(input);
    } catch (err) {
      return false;
    }
    if (bytes.length < 8) return false;
    for (var i = 0; i < 8; i++) {
      if (bytes[i] !== SIGNATURE[i]) return false;
    }
    return true;
  }

  function CfbFile(bytes) {
    this.bytes = bytes;
    this.sectorSize = 512;
    this.miniSectorSize = 64;
    this.miniCutoff = 4096;
    this.fat = [];
    this.miniFat = [];
    this.dir = [];
    this.byName = {};
    this.root = null;
    this._miniStream = null;
    this._parse();
  }

  CfbFile.prototype._parse = function () {
    var bytes = this.bytes;
    if (bytes.length < 512) throw makeError('CFB_TRUNCATED');
    for (var i = 0; i < 8; i++) {
      if (bytes[i] !== SIGNATURE[i]) throw makeError('CFB_SIGNATURE');
    }

    var sectorShift = readU16(bytes, 30);
    var miniSectorShift = readU16(bytes, 32);
    if (sectorShift !== 9 && sectorShift !== 12) throw makeError('CFB_SECTOR_SIZE');

    this.sectorSize = 1 << sectorShift;
    this.miniSectorSize = 1 << (miniSectorShift & 0x1f);
    this.miniCutoff = readU32(bytes, 56) || 4096;
    this.totalSectors = Math.max(0, Math.floor(bytes.length / this.sectorSize) - 1);

    var firstDirSector = readU32(bytes, 48);
    var firstMiniFatSector = readU32(bytes, 60);
    var firstDifatSector = readU32(bytes, 68);

    // DIFAT: 109 mục trong header, sau đó nối tiếp qua các sector DIFAT.
    var difat = [];
    for (i = 0; i < 109; i++) {
      var entry = readU32(bytes, 76 + i * 4);
      if (entry !== FREESECT) difat.push(entry);
    }
    var perSector = this.sectorSize >> 2;
    var sect = firstDifatSector;
    var guard = 0;
    var seen = {};
    while (sect !== ENDOFCHAIN && sect !== FREESECT && guard++ < MAX_CHAIN) {
      if (seen[sect] || sect >= this.totalSectors) break;
      seen[sect] = 1;
      var off = (sect + 1) * this.sectorSize;
      for (i = 0; i < perSector - 1; i++) {
        var v = readU32(bytes, off + i * 4);
        if (v !== FREESECT) difat.push(v);
      }
      sect = readU32(bytes, off + (perSector - 1) * 4);
    }

    // FAT: nối tất cả sector FAT lại thành một bảng.
    var fat = [];
    for (i = 0; i < difat.length; i++) {
      var fatSector = difat[i];
      if (fatSector >= this.totalSectors) continue;
      var foff = (fatSector + 1) * this.sectorSize;
      for (var j = 0; j < perSector; j++) fat.push(readU32(bytes, foff + j * 4));
    }
    this.fat = fat;

    // MiniFAT: chuỗi sector theo FAT.
    var miniFat = [];
    var chain = this._chain(firstMiniFatSector, fat);
    for (i = 0; i < chain.length; i++) {
      var moff = (chain[i] + 1) * this.sectorSize;
      for (j = 0; j < perSector; j++) miniFat.push(readU32(bytes, moff + j * 4));
    }
    this.miniFat = miniFat;

    this._readDirectory(firstDirSector);
  };

  CfbFile.prototype._chain = function (start, table) {
    var list = [];
    if (start === FREESECT || start === ENDOFCHAIN || start == null) return list;
    var sect = start;
    var seen = {};
    var guard = 0;
    while (sect !== ENDOFCHAIN && sect !== FREESECT) {
      if (sect >= table.length || seen[sect]) break;
      if (guard++ > MAX_CHAIN) break;
      seen[sect] = 1;
      list.push(sect);
      sect = table[sect];
    }
    return list;
  };

  CfbFile.prototype._readDirectory = function (firstDirSector) {
    var chain = this._chain(firstDirSector, this.fat);
    var perSector = this.sectorSize >> 7;
    for (var s = 0; s < chain.length; s++) {
      var off = (chain[s] + 1) * this.sectorSize;
      for (var e = 0; e < perSector; e++) {
        var base = off + e * 128;
        if (base + 128 > this.bytes.length) continue;
        var nameLen = readU16(this.bytes, base + 64);
        var type = this.bytes[base + 66];
        if (type === 0 || nameLen < 2 || nameLen > 64) continue;
        var name = this._readName(base, nameLen);
        var entry = {
          name: name,
          upper: name.toUpperCase(),
          type: type,
          start: readU32(this.bytes, base + 116),
          size: readU64(this.bytes, base + 120)
        };
        this.dir.push(entry);
        if (!this.byName[entry.upper]) this.byName[entry.upper] = entry;
        if (type === 5) this.root = entry;
      }
    }
  };

  CfbFile.prototype._readName = function (base, nameLen) {
    var chars = (nameLen - 2) >> 1;
    var out = '';
    for (var i = 0; i < chars; i++) {
      out += String.fromCharCode(readU16(this.bytes, base + i * 2));
    }
    return out;
  };

  CfbFile.prototype._fatData = function (start, size) {
    var chain = this._chain(start, this.fat);
    var out = new Uint8Array(size);
    var pos = 0;
    for (var i = 0; i < chain.length && pos < size; i++) {
      var off = (chain[i] + 1) * this.sectorSize;
      var n = Math.min(this.sectorSize, size - pos);
      if (off + n > this.bytes.length) break;
      out.set(this.bytes.subarray(off, off + n), pos);
      pos += n;
    }
    return out;
  };

  CfbFile.prototype._miniStreamData = function () {
    if (this._miniStream) return this._miniStream;
    if (!this.root) {
      this._miniStream = new Uint8Array(0);
      return this._miniStream;
    }
    this._miniStream = this._fatData(this.root.start, this.root.size);
    return this._miniStream;
  };

  CfbFile.prototype._miniData = function (start, size) {
    var stream = this._miniStreamData();
    var chain = this._chain(start, this.miniFat);
    var out = new Uint8Array(size);
    var pos = 0;
    for (var i = 0; i < chain.length && pos < size; i++) {
      var off = chain[i] * this.miniSectorSize;
      var n = Math.min(this.miniSectorSize, size - pos);
      if (off + n > stream.length) break;
      out.set(stream.subarray(off, off + n), pos);
      pos += n;
    }
    return out;
  };

  CfbFile.prototype.getEntry = function (name) {
    if (typeof name !== 'string') return null;
    return this.byName[name.toUpperCase()] || null;
  };

  CfbFile.prototype.hasStream = function (name) {
    return !!this.getEntry(name);
  };

  CfbFile.prototype.readStream = function (name) {
    var entry = this.getEntry(name);
    if (!entry || entry.size <= 0) return null;
    if (entry.size < this.miniCutoff && entry.type === 2) {
      return this._miniData(entry.start, entry.size);
    }
    return this._fatData(entry.start, entry.size);
  };

  CfbFile.prototype.streamNames = function () {
    var names = [];
    for (var i = 0; i < this.dir.length; i++) {
      if (this.dir[i].type === 2) names.push(this.dir[i].name);
    }
    return names;
  };

  function open(input) {
    var bytes = toBytes(input);
    if (!isCfb(bytes)) throw makeError('CFB_SIGNATURE');
    return new CfbFile(bytes);
  }

  return {
    open: open,
    isCfb: isCfb,
    FREESECT: FREESECT,
    ENDOFCHAIN: ENDOFCHAIN
  };
});
