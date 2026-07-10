/**
 * PDF → PPTX 主流程
 * 策略：每页背景图 + 智能文字提取
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144;
  const SAME_LINE_THRESHOLD = 4;    // Y 偏差 ≤4pt 视为同一行
  const TABLE_MIN_COLS = 3;         // 至少3列才判定为表格
  const TABLE_MIN_ITEMS = 20;       // 至少20个文本项才考虑表格

  // 检测表格页：大量短文本排列在多列中
  function isTablePage(textItems) {
    if (textItems.length < TABLE_MIN_ITEMS) return false;
    // 统计唯一 X 坐标（列）
    const xPositions = new Set();
    for (const item of textItems) {
      xPositions.add(Math.round(item.x / 10) * 10); // 10pt 粒度
    }
    // 列数多 + 文本项多 = 表格
    return xPositions.size >= TABLE_MIN_COLS;
  }

  // 检测证书/扫描件：文字极少 + 有大图
  function isCertificatePage(textItems, hasLargeImages) {
    const meaningfulText = textItems.filter(t => t.str && t.str.trim().length > 2);
    return meaningfulText.length <= 8 && hasLargeImages;
  }

  // 将文本项按行合并为段落文本框
  function mergeTextItems(textItems, pageW, pageH) {
    if (textItems.length === 0) return [];

    // 计算每个文本项的基础属性
    const items = textItems.map(t => {
      const tx = t.transform;
      const fontSize = Math.abs(tx[3]) || Math.abs(tx[0]) || 12;
      return {
        str: t.str,
        x: tx[4],
        y: tx[5],
        fontSize,
        width: t.width || fontSize * t.str.length * 0.55,
        color: t.color || [0, 0, 0],
        fontName: (t.fontName || 'Arial').replace(/^[A-Z]{6}\+/, '') || 'Arial',
      };
    });

    // 按 Y 坐标排序（从上到下 = PDF 中 Y 从大到小）
    items.sort((a, b) => b.y - a.y);

    // 按行分组
    const lines = [];
    for (const item of items) {
      // 找最近的匹配行
      let matched = false;
      for (const line of lines) {
        const avgY = line.reduce((s, i) => s + i.y, 0) / line.length;
        if (Math.abs(item.y - avgY) <= SAME_LINE_THRESHOLD) {
          line.push(item);
          matched = true;
          break;
        }
      }
      if (!matched) {
        lines.push([item]);
      }
    }

    // 每行：按 X 排序，合并文字
    const paragraphs = [];
    for (const line of lines) {
      line.sort((a, b) => a.x - b.x);
      // 合并同一行 -> 用一个文本框
      const mergedStr = line.map(i => i.str).join(' ');
      const minX = Math.min(...line.map(i => i.x));
      const maxRight = Math.max(...line.map(i => i.x + i.width));
      const maxFontSize = Math.max(...line.map(i => i.fontSize));
      const firstColor = line[0].color;
      const firstFont = line[0].fontName;
      // PDF Y 转 PPT Y（左上原点）
      const pdfY = Math.max(...line.map(i => i.y));
      const fontSize = maxFontSize;

      paragraphs.push({
        str: mergedStr,
        emuX: Math.max(0, minX * PptxBuilder.EMU_PER_POINT),
        emuY: Math.max(0, (pageH - pdfY - fontSize) * PptxBuilder.EMU_PER_POINT),
        emuW: Math.max(1, (maxRight - minX + 10) * PptxBuilder.EMU_PER_POINT),
        emuH: Math.max(1, fontSize * 1.6 * PptxBuilder.EMU_PER_POINT),
        fontSize: Math.max(1, fontSize),
        color: firstColor,
        fontName: firstFont,
      });
    }

    return paragraphs;
  }

  async function convert(file, onProgress) {
    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    if (pdf._pdfInfo && pdf._pdfInfo.isEncrypted) {
      throw new Error('PDF 文件已加密，无法处理。请先解除密码保护。');
    }

    const totalPages = pdf.numPages;
    if (totalPages === 0) throw new Error('PDF 文件没有页面');

    const slides = [];

    for (let i = 0; i < totalPages; i++) {
      onProgress && onProgress(i + 1, totalPages, `正在处理第 ${i + 1}/${totalPages} 页…`);

      const page = await pdf.getPage(i + 1);
      const viewport = page.getViewport({ scale: 1 });
      const pageW = viewport.width;
      const pageH = viewport.height;

      // 渲染背景图
      const renderScale = RENDER_DPI / 72;
      const renderViewport = page.getViewport({ scale: renderScale });
      const canvas = document.createElement('canvas');
      canvas.width = renderViewport.width;
      canvas.height = renderViewport.height;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;

      // 检查是否有大图
      let hasLargeImages = false;
      try {
        const opList = await page.getOperatorList();
        const OPS = pdfjsLib.OPS;
        for (let j = 0; j < opList.fnArray.length; j++) {
          if (opList.fnArray[j] === OPS.paintImageXObject) { hasLargeImages = true; break; }
        }
      } catch (e) { /* ignore */ }

      // 提取文字
      const textContent = await page.getTextContent();
      const rawTextItems = textContent.items.filter(t => t.str && t.str.trim().length > 0);

      // 决定是否提取文字
      let textItems = [];
      const isTable = isTablePage(rawTextItems);
      const isCert = isCertificatePage(rawTextItems, hasLargeImages);

      if (!isTable && !isCert && rawTextItems.length > 0) {
        textItems = mergeTextItems(rawTextItems, pageW, pageH);
      }

      // 诊断信息
      const pageType = isTable ? '表格页' : isCert ? '证书/扫描页' :
                       textItems.length > 0 ? `文字页(${textItems.length}段)` : '纯图页';
      onProgress && onProgress(i + 1, totalPages, `第 ${i + 1}/${totalPages} 页 [${pageType}] ✓`);

      // 背景图转 Blob
      const bgBlob = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg', 0.92));
      const bgData = new Uint8Array(await bgBlob.arrayBuffer());

      slides.push({
        textItems,
        imageItems: [],
        emuW: Math.round(pageW * PptxBuilder.EMU_PER_POINT),
        emuH: Math.round(pageH * PptxBuilder.EMU_PER_POINT),
        bgImageData: bgData,
        bgImageRelId: 'rId2',
        bgImageExt: 'jpg',
      });
    }

    const pptxData = PptxBuilder.build(slides);
    return { pptxData, slideCount: totalPages };
  }

  return { convert };
})();
