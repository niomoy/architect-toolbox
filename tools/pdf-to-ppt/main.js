/**
 * PDF → PPTX 主流程
 * 双文件输出：图片版（全保真）+ 文字版（纯净可编辑）
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144;
  const SAME_LINE_THRESHOLD = 4;
  const TABLE_MIN_COLS = 3;
  const TABLE_MIN_ITEMS = 20;

  function isTablePage(textItems) {
    if (textItems.length < TABLE_MIN_ITEMS) return false;
    const xs = new Set();
    for (const t of textItems) xs.add(Math.round(t.x / 10) * 10);
    return xs.size >= TABLE_MIN_COLS;
  }

  function isCertificatePage(textItems, hasLargeImages) {
    const meaningful = textItems.filter(t => t.str && t.str.trim().length > 2);
    return meaningful.length <= 8 && hasLargeImages;
  }

  function mergeTextItems(textItems, pageW, pageH) {
    if (textItems.length === 0) return [];

    const items = textItems.map(t => {
      const tx = t.transform;
      const fs = Math.abs(tx[3]) || Math.abs(tx[0]) || 12;
      return {
        str: t.str,
        x: tx[4], y: tx[5], fontSize: fs,
        width: t.width || fs * t.str.length * 0.55,
        color: t.color || [0, 0, 0],
      };
    });

    items.sort((a, b) => b.y - a.y);

    const lines = [];
    for (const item of items) {
      let matched = false;
      for (const line of lines) {
        const avgY = line.reduce((s, i) => s + i.y, 0) / line.length;
        if (Math.abs(item.y - avgY) <= SAME_LINE_THRESHOLD) {
          line.push(item); matched = true; break;
        }
      }
      if (!matched) lines.push([item]);
    }

    const result = [];
    for (const line of lines) {
      line.sort((a, b) => a.x - b.x);
      const str = line.map(i => i.str).join(' ');
      const minX = Math.min(...line.map(i => i.x));
      const maxR = Math.max(...line.map(i => i.x + i.width));
      const fs = Math.max(...line.map(i => i.fontSize));
      const pdfY = Math.max(...line.map(i => i.y));
      result.push({
        str,
        emuX: Math.max(0, minX * PptxBuilder.EMU_PER_POINT),
        emuY: Math.max(0, (pageH - pdfY - fs) * PptxBuilder.EMU_PER_POINT),
        emuW: Math.max(1, (maxR - minX + 10) * PptxBuilder.EMU_PER_POINT),
        emuH: Math.max(1, fs * 1.6 * PptxBuilder.EMU_PER_POINT),
        fontSize: Math.max(1, fs),
        color: line[0].color,
        fontName: 'Arial',
      });
    }
    return result;
  }

  async function convert(file, onProgress) {
    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    if (pdf._pdfInfo && pdf._pdfInfo.isEncrypted) {
      throw new Error('PDF 文件已加密，无法处理。');
    }

    const totalPages = pdf.numPages;
    if (totalPages === 0) throw new Error('PDF 文件没有页面');

    const imgSlides = [];  // 图片版：每页纯背景图
    const txtSlides = [];  // 文字版：只提取有效文字

    for (let i = 0; i < totalPages; i++) {
      const page = await pdf.getPage(i + 1);
      const vp = page.getViewport({ scale: 1 });
      const pageW = vp.width;
      const pageH = vp.height;

      // 渲染背景图
      const rs = RENDER_DPI / 72;
      const rv = page.getViewport({ scale: rs });
      const canvas = document.createElement('canvas');
      canvas.width = rv.width; canvas.height = rv.height;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport: rv }).promise;

      const bgBlob = await new Promise(r => canvas.toBlob(r, 'image/jpeg', 0.92));
      const bgData = new Uint8Array(await bgBlob.arrayBuffer());

      const emuW = Math.round(pageW * PptxBuilder.EMU_PER_POINT);
      const emuH = Math.round(pageH * PptxBuilder.EMU_PER_POINT);

      // === 图片版：纯背景图，不提取任何文字 ===
      imgSlides.push({
        textItems: [], imageItems: [],
        emuW, emuH,
        bgImageData: bgData, bgImageRelId: 'rId2', bgImageExt: 'jpg',
      });

      // === 文字版：智能判断 ===
      const textContent = await page.getTextContent();
      const rawItems = textContent.items.filter(t => t.str && t.str.trim().length > 0);

      let hasLargeImages = false;
      try {
        const opList = await page.getOperatorList();
        const OPS = pdfjsLib.OPS;
        for (let j = 0; j < opList.fnArray.length; j++) {
          if (opList.fnArray[j] === OPS.paintImageXObject) { hasLargeImages = true; break; }
        }
      } catch (e) { /* ignore */ }

      const isTable = isTablePage(rawItems);
      const isCert = isCertificatePage(rawItems, hasLargeImages);

      if (isTable || isCert || rawItems.length === 0) {
        // 表格/证书/纯图 → 保留背景图，不提取文字
        txtSlides.push({
          textItems: [], imageItems: [],
          emuW, emuH,
          bgImageData: bgData, bgImageRelId: 'rId2', bgImageExt: 'jpg',
        });
      } else {
        // 正常文字页 → 纯白底 + 文本框
        const textItems = mergeTextItems(rawItems, pageW, pageH);
        txtSlides.push({
          textItems, imageItems: [],
          emuW, emuH,
          bgImageData: null, bgImageRelId: null, bgImageExt: null,
        });
      }

      const label = isTable ? '表格' : isCert ? '证书' : rawItems.length === 0 ? '纯图' : '文字';
      onProgress && onProgress(i + 1, totalPages, `第${i+1}/${totalPages}页 [${label}] ✓`);
    }

    return {
      imgPptx: PptxBuilder.build(imgSlides),
      txtPptx: PptxBuilder.build(txtSlides),
      slideCount: totalPages,
    };
  }

  return { convert };
})();
