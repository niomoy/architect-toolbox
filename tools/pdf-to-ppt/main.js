/**
 * PDF → PPTX 主流程
 * 使用 pdf.js 解析 + PPTX Builder 生成
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144; // 页面渲染分辨率

  /**
   * 解析 PDF 并生成 PPTX 数据
   * @param {File} file
   * @param {Function} onProgress - (current, total, status)
   * @returns {Promise<{pptxData: Uint8Array, slideCount: number}>}
   */
  async function convert(file, onProgress) {
    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    // 检查是否加密
    if (pdf._pdfInfo && pdf._pdfInfo.isEncrypted) {
      throw new Error('PDF 文件已加密，无法处理。请先解除密码保护。');
    }

    const totalPages = pdf.numPages;
    if (totalPages === 0) throw new Error('PDF 文件没有页面');

    const slides = [];

    for (let i = 0; i < totalPages; i++) {
      onProgress && onProgress(i + 1, totalPages, `正在解析第 ${i + 1}/${totalPages} 页…`);

      const page = await pdf.getPage(i + 1);
      const viewport = page.getViewport({ scale: 1 });
      const pageW = viewport.width;  // points
      const pageH = viewport.height; // points

      // 检查是否有文本内容
      const textContent = await page.getTextContent();
      const hasText = textContent.items.some(item => item.str && item.str.trim().length > 0);

      // 处理文本项
      const textItems = [];
      if (hasText) {
        for (const item of textContent.items) {
          if (!item.str || item.str.trim().length === 0) continue;
          const tx = item.transform;
          const emuX = tx[4] * PptxBuilder.EMU_PER_POINT;
          // PDF y 从底部算，PPT y 从顶部算
          const fontSize = Math.abs(tx[3]) || Math.abs(tx[0]) || 12;
          const emuY = (pageH - tx[5] - fontSize) * PptxBuilder.EMU_PER_POINT;
          const emuW = (item.width || fontSize * item.str.length * 0.6) * PptxBuilder.EMU_PER_POINT;
          const emuH = fontSize * 1.5 * PptxBuilder.EMU_PER_POINT;
          const color = item.color || [0, 0, 0];
          const fontName = item.fontName || 'Arial';
          // 去除 pdf.js 字体名前缀
          const cleanFont = fontName.replace(/^[A-Z]{6}\+/, '');

          textItems.push({
            str: item.str,
            emuX, emuY, emuW, emuH,
            fontSize,
            color,
            fontName: cleanFont,
          });
        }
      }

      // 渲染页面为高清背景图
      const renderScale = RENDER_DPI / 72; // 72 points per inch → target DPI
      const renderViewport = page.getViewport({ scale: renderScale });

      const canvas = document.createElement('canvas');
      canvas.width = renderViewport.width;
      canvas.height = renderViewport.height;
      const ctx = canvas.getContext('2d');

      await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;

      // 转为 Blob
      const bgBlob = await new Promise(resolve => {
        canvas.toBlob(blob => resolve(blob), 'image/jpeg', 0.92);
      });
      const bgData = new Uint8Array(await bgBlob.arrayBuffer());

      slides.push({
        textItems,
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
