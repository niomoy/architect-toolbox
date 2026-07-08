/**
 * LIVP → JPG 转换器 — 核心逻辑
 * 最小 ZIP 解析器，零依赖，纯浏览器端运行
 */

const LivpConverter = (() => {
  // ZIP 魔数
  const SIG_LOCAL_FILE = 0x04034b50;
  const SIG_CENTRAL_DIR = 0x02014b50;
  const SIG_EOCD = 0x06054b50;

  // 支持的图片扩展名
  const IMAGE_EXTENSIONS = ['.jpg', '.jpeg', '.png', '.heic', '.heif'];

  /**
   * 从 ArrayBuffer 末尾向前查找 EOCD 记录
   */
  function findEOCD(buffer) {
    const view = new DataView(buffer);
    const searchStart = Math.max(0, buffer.byteLength - 65557);
    for (let i = buffer.byteLength - 22; i >= searchStart; i--) {
      if (view.getUint32(i, true) === SIG_EOCD) {
        return {
          offset: i,
          cdSize: view.getUint32(i + 12, true),
          cdOffset: view.getUint32(i + 16, true),
        };
      }
    }
    return null;
  }

  /**
   * 读取中央目录，返回所有图片文件条目
   */
  function readImageEntries(buffer, cdOffset, cdSize) {
    const view = new DataView(buffer);
    const entries = [];
    let pos = cdOffset;
    const endPos = cdOffset + cdSize;

    while (pos < endPos) {
      if (view.getUint32(pos, true) !== SIG_CENTRAL_DIR) break;

      const filenameLength = view.getUint16(pos + 28, true);
      const extraLength = view.getUint16(pos + 30, true);
      const commentLength = view.getUint16(pos + 32, true);
      const compressionMethod = view.getUint16(pos + 10, true);
      const compressedSize = view.getUint32(pos + 20, true);
      const localHeaderOffset = view.getUint32(pos + 42, true);

      const filenameBytes = new Uint8Array(buffer, pos + 46, filenameLength);
      const filename = new TextDecoder().decode(filenameBytes);

      const lowerName = filename.toLowerCase();
      const isImage = IMAGE_EXTENSIONS.some(ext => lowerName.endsWith(ext));

      if (isImage) {
        entries.push({
          filename,
          compressionMethod,
          compressedSize,
          localHeaderOffset,
        });
      }

      pos += 46 + filenameLength + extraLength + commentLength;
    }

    return entries;
  }

  /**
   * 从本地文件头中提取文件数据
   */
  function extractFileData(buffer, entry) {
    const view = new DataView(buffer);
    const pos = entry.localHeaderOffset;

    if (view.getUint32(pos, true) !== SIG_LOCAL_FILE) {
      throw new Error('无效的本地文件头');
    }

    const filenameLength = view.getUint16(pos + 26, true);
    const extraLength = view.getUint16(pos + 28, true);
    const dataOffset = pos + 30 + filenameLength + extraLength;

    const rawData = new Uint8Array(buffer, dataOffset, entry.compressedSize);

    if (entry.compressionMethod === 0) {
      return rawData;
    }

    if (entry.compressionMethod === 8) {
      throw new Error('不支持压缩的 LIVP 文件，请尝试其他转换工具');
    }

    throw new Error(`不支持的压缩方式: ${entry.compressionMethod}`);
  }

  function canPreviewHEIC() {
    return /^((?!chrome|android).)*safari/i.test(navigator.userAgent);
  }

  function getMimeType(filename) {
    const ext = filename.split('.').pop().toLowerCase();
    const mimeMap = {
      jpg: 'image/jpeg', jpeg: 'image/jpeg',
      png: 'image/png', heic: 'image/heic', heif: 'image/heif',
    };
    return mimeMap[ext] || 'image/jpeg';
  }

  /**
   * 解析单个 LIVP 文件
   * @param {File} file
   * @returns {Promise<{sourceName:string, images:Array}>}
   */
  async function parse(file) {
    const buffer = await file.arrayBuffer();

    const eocd = findEOCD(buffer);
    if (!eocd) {
      throw new Error('不是有效的 LIVP 文件（未找到 ZIP 结构）');
    }

    const entries = readImageEntries(buffer, eocd.cdOffset, eocd.cdSize);
    if (entries.length === 0) {
      throw new Error('LIVP 文件中未找到可提取的图片');
    }

    const images = entries.map(entry => {
      const data = extractFileData(buffer, entry);
      const mimeType = getMimeType(entry.filename);
      const blob = new Blob([data], { type: mimeType });
      const url = URL.createObjectURL(blob);

      const isHEIC = entry.filename.toLowerCase().endsWith('.heic') ||
                     entry.filename.toLowerCase().endsWith('.heif');

      return {
        filename: entry.filename,
        mimeType,
        blob,
        url,
        size: data.byteLength,
        isHEIC,
        canPreview: !isHEIC || canPreviewHEIC(),
      };
    });

    return { sourceName: file.name, images };
  }

  /**
   * 批量解析多个文件，串行处理避免内存峰值
   * @param {File[]} files
   * @param {Function} onProgress - (index, total, result|error)
   * @returns {Promise<Array>}
   */
  async function parseMultiple(files, onProgress) {
    const results = [];
    for (let i = 0; i < files.length; i++) {
      try {
        const result = await parse(files[i]);
        results.push(result);
        onProgress && onProgress(i, files.length, result, null);
      } catch (err) {
        onProgress && onProgress(i, files.length, null, { sourceName: files[i].name, error: err.message });
      }
    }
    return results;
  }

  /**
   * 触发单个文件下载
   */
  function download(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  /**
   * 批量下载，逐个触发避免浏览器拦截
   * @param {Array} items - [{blob, filename}]
   * @param {number} delay - 每次下载间隔 ms
   */
  function downloadBatch(items, delay = 250) {
    items.forEach((item, i) => {
      setTimeout(() => download(item.blob, item.filename), i * delay);
    });
  }

  function toJpgFilename(originalName) {
    const base = originalName.replace(/\.\w+$/, '');
    return `${base}.jpg`;
  }

  return { parse, parseMultiple, download, downloadBatch, toJpgFilename, canPreviewHEIC };
})();
