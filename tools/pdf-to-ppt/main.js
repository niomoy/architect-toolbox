/**
 * PDF → PPTX 主流程
 * 使用 pdf.js 解析 + PPTX Builder 生成
 * 策略：每页渲染为背景图（保留所有图片）+ 提取文字为可编辑文本框
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144;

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

      // 渲染页面为高清背景图（保留所有图片、线条等视觉内容）
      const renderScale = RENDER_DPI / 72;
      const renderViewport = page.getViewport({ scale: renderScale });
      const canvas = document.createElement('canvas');
      canvas.width = renderViewport.width;
      canvas.height = renderViewport.height;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;

      // 提取文字
      const textContent = await page.getTextContent();
      const textItems = [];
      for (const item of textContent.items) {
        if (!item.str || item.str.trim().length === 0) continue;
        const tx = item.transform;
        const fontSize = Math.abs(tx[3]) || Math.abs(tx[0]) || 12;
        textItems.push({
          str: item.str,
          emuX: Math.max(0, tx[4] * PptxBuilder.EMU_PER_POINT),
          emuY: Math.max(0, (pageH - tx[5] - fontSize) * PptxBuilder.EMU_PER_POINT),
          emuW: Math.max(1, (item.width || fontSize * item.str.length * 0.6) * PptxBuilder.EMU_PER_POINT),
          emuH: Math.max(1, fontSize * 1.5 * PptxBuilder.EMU_PER_POINT),
          fontSize: Math.max(1, fontSize),
          color: item.color || [0, 0, 0],
          fontName: (item.fontName || 'Arial').replace(/^[A-Z]{6}\+/, '') || 'Arial',
        });
      }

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

      onProgress && onProgress(i + 1, totalPages, `第 ${i + 1}/${totalPages} 页完成 ✓`);
    }

    const pptxData = PptxBuilder.build(slides);
    return { pptxData, slideCount: totalPages };
  }

  return { convert };
})();
