/**
 * PDF → PPTX 主流程
 * 使用 pdf.js 解析 + PPTX Builder 生成
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144;

  // CTM 矩阵乘法
  function multiplyCTM(m1, m2) {
    return [
      m1[0] * m2[0] + m1[2] * m2[1],
      m1[1] * m2[0] + m1[3] * m2[1],
      m1[0] * m2[2] + m1[2] * m2[3],
      m1[1] * m2[2] + m1[3] * m2[3],
      m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
      m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
    ];
  }

  /**
   * 提取页面中的嵌入图片
   */
  async function extractImages(page, pageH) {
    const opList = await page.getOperatorList();
    const OPS = pdfjsLib.OPS;
    const imageRefs = [];
    const ctmStack = [[1, 0, 0, 1, 0, 0]];
    let currentCTM = [1, 0, 0, 1, 0, 0];

    // 第一遍：收集图片引用及 CTM
    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      const args = opList.argsArray[i];

      switch (fn) {
        case OPS.save:
          ctmStack.push([...currentCTM]);
          break;
        case OPS.restore:
          if (ctmStack.length > 1) currentCTM = ctmStack.pop();
          break;
        case OPS.transform:
          currentCTM = multiplyCTM(currentCTM, args);
          break;
        case OPS.paintImageXObject:
        case OPS.paintInlineImageXObject: {
          const imageName = args[0];
          imageRefs.push({
            name: imageName,
            ctm: [...currentCTM],
          });
          break;
        }
        case OPS.paintFormXObject:
        case OPS.beginInlineImage:
        case OPS.paintImageMaskXObject:
          // skip
          break;
      }
    }

    if (imageRefs.length === 0) return [];

    // 第二遍：解析图片数据
    const images = [];
    const seen = new Set();

    for (const ref of imageRefs) {
      if (seen.has(ref.name)) continue;
      seen.add(ref.name);

      try {
        const imgData = await new Promise((resolve, reject) => {
          const timeout = setTimeout(() => reject(new Error('timeout')), 5000);
          page.objs.get(ref.name, (img) => {
            clearTimeout(timeout);
            resolve(img);
          });
        });

        if (!imgData || !imgData.data) continue;

        // 确定格式
        let ext = 'jpg';
        let mimeType = 'image/jpeg';
        if (imgData.data.length > 2) {
          const b0 = imgData.data[0], b1 = imgData.data[1];
          if (b0 === 0x89 && b1 === 0x50) { ext = 'png'; mimeType = 'image/png'; }
          else if (b0 === 0xFF && b1 === 0xD8) { ext = 'jpg'; mimeType = 'image/jpeg'; }
          else if (b0 === 0x47 && b1 === 0x49) { ext = 'gif'; mimeType = 'image/gif'; }
          else if (b0 === 0x52 && b1 === 0x49) { ext = 'webp'; mimeType = 'image/webp'; }
        }

        const ctm = ref.ctm;
        // 位置：右下为正(w,h)，处理翻转
        const w = Math.abs(ctm[0]);
        const h = Math.abs(ctm[3]);
        const x = Math.min(ctm[4], ctm[4] + ctm[0]);
        const pdfY = Math.max(ctm[5], ctm[5] + ctm[3]);

        const emuX = Math.round(x * PptxBuilder.EMU_PER_POINT);
        const emuY = Math.round((pageH - pdfY) * PptxBuilder.EMU_PER_POINT);
        const emuW = Math.round(w * PptxBuilder.EMU_PER_POINT);
        const emuH = Math.round(h * PptxBuilder.EMU_PER_POINT);

        // 过滤太小的图（可能是装饰元素）
        if (emuW < 5000 || emuH < 5000) continue;

        images.push({
          data: imgData.data,
          ext,
          mimeType,
          emuX, emuY, emuW, emuH,
          width: imgData.width,
          height: imgData.height,
        });
      } catch (e) {
        // 跳过无法提取的图片
      }
    }

    return images;
  }

  /**
   * 解析 PDF 并生成 PPTX 数据
   */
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
      onProgress && onProgress(i + 1, totalPages, `正在解析第 ${i + 1}/${totalPages} 页…`);

      const page = await pdf.getPage(i + 1);
      const viewport = page.getViewport({ scale: 1 });
      const pageW = viewport.width;
      const pageH = viewport.height;

      // 文本提取
      const textContent = await page.getTextContent();
      const hasText = textContent.items.some(item => item.str && item.str.trim().length > 0);

      const textItems = [];
      if (hasText) {
        for (const item of textContent.items) {
          if (!item.str || item.str.trim().length === 0) continue;
          const tx = item.transform;
          const fontSize = Math.abs(tx[3]) || Math.abs(tx[0]) || 12;
          textItems.push({
            str: item.str,
            emuX: tx[4] * PptxBuilder.EMU_PER_POINT,
            emuY: (pageH - tx[5] - fontSize) * PptxBuilder.EMU_PER_POINT,
            emuW: (item.width || fontSize * item.str.length * 0.6) * PptxBuilder.EMU_PER_POINT,
            emuH: fontSize * 1.5 * PptxBuilder.EMU_PER_POINT,
            fontSize,
            color: item.color || [0, 0, 0],
            fontName: (item.fontName || 'Arial').replace(/^[A-Z]{6}\+/, ''),
          });
        }
      }

      // 图片提取
      let imageItems = [];
      try {
        imageItems = await extractImages(page, pageH);
      } catch (e) {
        // 图片提取失败不影响整体流程
      }

      // 背景图：仅无文字页面使用
      let bgData = null;
      let bgImageRelId = null;
      let bgImageExt = null;

      if (!hasText && imageItems.length === 0) {
        const renderScale = RENDER_DPI / 72;
        const renderViewport = page.getViewport({ scale: renderScale });
        const canvas = document.createElement('canvas');
        canvas.width = renderViewport.width;
        canvas.height = renderViewport.height;
        const ctx = canvas.getContext('2d');
        await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;
        const bgBlob = await new Promise(resolve => {
          canvas.toBlob(blob => resolve(blob), 'image/jpeg', 0.92);
        });
        bgData = new Uint8Array(await bgBlob.arrayBuffer());
        bgImageRelId = 'rId2';
        bgImageExt = 'jpg';
      }

      slides.push({
        textItems,
        imageItems,
        emuW: Math.round(pageW * PptxBuilder.EMU_PER_POINT),
        emuH: Math.round(pageH * PptxBuilder.EMU_PER_POINT),
        bgImageData: bgData,
        bgImageRelId: bgImageRelId,
        bgImageExt: bgImageExt,
      });

      onProgress && onProgress(i + 1, totalPages, `第 ${i + 1}/${totalPages} 页完成 ✓`);
    }

    const pptxData = PptxBuilder.build(slides);
    return { pptxData, slideCount: totalPages };
  }

  return { convert };
})();
