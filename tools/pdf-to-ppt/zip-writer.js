/**
 * ZIP 文件写入器 — 手写，零依赖
 * 支持 STORE（无压缩）模式，用于生成 PPTX
 */

const ZipWriter = (() => {
  // CRC32 查找表
  function makeCRCTable() {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[i] = c;
    }
    return table;
  }

  const CRC_TABLE = makeCRCTable();

  function crc32(data) {
    let crc = 0xFFFFFFFF;
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  /**
   * @param {Array<{filename: string, data: Uint8Array}>} files
   * @returns {Uint8Array} 完整 ZIP 文件
   */
  function build(files) {
    const localHeaders = [];
    const centralHeaders = [];
    const fileDataChunks = [];
    let centralOffset = 0;

    for (const file of files) {
      const filenameBytes = new TextEncoder().encode(file.filename);
      const data = file.data;
      const crc = crc32(data);

      // 本地文件头
      const localHeader = new Uint8Array(30 + filenameBytes.length);
      const lhView = new DataView(localHeader.buffer);
      lhView.setUint32(0, 0x04034b50, true);         // 签名
      lhView.setUint16(4, 20, true);                  // 提取所需版本
      lhView.setUint16(6, 0x0800, true);              // 通用标志 (UTF-8)
      lhView.setUint16(8, 0, true);                   // 压缩方法 (STORE)
      lhView.setUint16(10, 0, true);                  // 修改时间
      lhView.setUint16(12, 0, true);                  // 修改日期
      lhView.setUint32(14, crc, true);                // CRC32
      lhView.setUint32(18, data.length, true);        // 压缩后大小
      lhView.setUint32(22, data.length, true);        // 原始大小
      lhView.setUint16(26, filenameBytes.length, true); // 文件名长度
      lhView.setUint16(28, 0, true);                  // 额外字段长度
      localHeader.set(filenameBytes, 30);

      // 中央目录条目
      const centralEntry = new Uint8Array(46 + filenameBytes.length);
      const ceView = new DataView(centralEntry.buffer);
      ceView.setUint32(0, 0x02014b50, true);           // 签名
      ceView.setUint16(4, 20, true);                    // 创建版本
      ceView.setUint16(6, 20, true);                    // 提取所需版本
      ceView.setUint16(8, 0x0800, true);               // 通用标志 (UTF-8)
      ceView.setUint16(10, 0, true);                    // 压缩方法
      ceView.setUint16(12, 0, true);                    // 修改时间
      ceView.setUint16(14, 0, true);                    // 修改日期
      ceView.setUint32(16, crc, true);                  // CRC32
      ceView.setUint32(20, data.length, true);          // 压缩后大小
      ceView.setUint32(24, data.length, true);          // 原始大小
      ceView.setUint16(28, filenameBytes.length, true);  // 文件名长度
      ceView.setUint16(30, 0, true);                    // 额外字段长度
      ceView.setUint16(32, 0, true);                    // 注释长度
      ceView.setUint16(34, 0, true);                    // 磁盘号
      ceView.setUint16(36, 0, true);                    // 内部属性
      ceView.setUint32(38, 0, true);                    // 外部属性
      ceView.setUint32(42, centralOffset, true);         // 本地头偏移
      centralEntry.set(filenameBytes, 46);

      localHeaders.push(localHeader);
      centralHeaders.push(centralEntry);
      fileDataChunks.push(data);

      centralOffset += localHeader.length + data.length;
    }

    // EOCD
    const cdStart = centralOffset;
    let cdSize = 0;
    for (const ch of centralHeaders) cdSize += ch.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, cdStart, true);
    ev.setUint16(20, 0, true);

    // 拼接
    let totalSize = 0;
    for (const lh of localHeaders) totalSize += lh.length;
    for (const d of fileDataChunks) totalSize += d.length;
    for (const ch of centralHeaders) totalSize += ch.length;
    totalSize += eocd.length;

    const result = new Uint8Array(totalSize);
    let pos = 0;
    for (let i = 0; i < files.length; i++) {
      result.set(localHeaders[i], pos); pos += localHeaders[i].length;
      result.set(fileDataChunks[i], pos); pos += fileDataChunks[i].length;
    }
    for (const ch of centralHeaders) {
      result.set(ch, pos); pos += ch.length;
    }
    result.set(eocd, pos);

    return result;
  }

  return { build };
})();
