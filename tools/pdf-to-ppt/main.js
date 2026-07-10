/**
 * PDF → PPTX 主流程
 * 使用 pdf.js 解析 + PPTX Builder 生成
 */

const PdfToPpt = (() => {
  const RENDER_DPI = 144;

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
   * 从已渲染的页面中提取嵌入图片
   */
  async function extractImages(page, pageH) {
    const opList = await page.getOperatorList();
    const OPS = pdfjsLib.OPS;
    const imageRefs = [];
    const ctmStack = [[1, 0, 0, 1, 0, 0]];
    let ctm = [1, 0, 0, 1, 0, 0];

    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      const args = opList.argsArray[i];

      switch (fn) {
        case OPS.save:
          ctmStack.push([...ctm]);
          break;
        case OPS.restore:
          if (ctmStack.length > 1) ctm = ctmStack.pop();
          break;
        case OPS.transform:
          ctm = multiplyCTM(ctm, args);
          break;
        case OPS.paintImageXObject:
        case OPS.paintInlineImageXObject:
          imageRefs.push({ name: args[0], ctm: [...ctm] });
          break;
        case OPS.paintFormXObject:
        case OPS.paintImageMaskXObject:
          break;
      }
    }

    if (imageRefs.length === 0) return [];

    const images = [];
    const seen = new Set();

    // 遍历 imageRefs，用 page.objs.get 异步获取图片数据
    const imgDataMap = new Map();

    for (const ref of imageRefs) {
      if (imgDataMap.has(ref.name)) continue;

      const img = await new Promise((resolve) => {
        let settled = false;
        const done = (result) => {
          if (!settled) { settled = true; resolve(result); }
        };

        try {
          page.objs.get(ref.name, (obj) => {
            done(obj && obj.data ? obj : null);
          });
        } catch (e) {
          done(null);
        }

        // 超时保护
        setTimeout(() => done(null), 800);
      });

      if (img) {
        imgDataMap.set(ref.name, img);
      }
    }

    for (const ref of imageRefs) {
      const imgData = imgDataMap.get(ref.name);
      if (!imgData || !imgData.data || imgData.data.length < 100) continue;

      const data = imgData.data;
      let ext = 'jpg';
      const b0 = data[0], b1 = data[1];
      if (b0 === 0x89 && b1 === 0x50) ext = 'png';
      else if (b0 === 0xFF && b1 === 0xD8) ext = 'jpg';
      else if (b0 === 0x47 && b1 === 0x49) ext = 'gif';
      else if (b0 === 0x52 && b1 === 0x49) ext = 'webp';

      const m = ref.ctm;
      const w = Math.abs(m[0]);
      const h = Math.abs(m[3]);
      const x = Math.min(m[4], m[4] + m[0]);
      const pdfY = Math.max(m[5], m[5] + m[3]);

      // 转换到 PPT 坐标
      const emuX = Math.round(x * PptxBuilder.EMU_PER_POINT);
      const emuY = Math.round((pageH - pdfY) * PptxBuilder.EMU_PER_POINT);
      const emuW = Math.round(w * PptxBuilder.EMU_PER_POINT);
      const emuH = Math.round(h * PptxBuilder.EMU_PER_POINT);

      // 过滤极小图（可能是一像素的装饰点）
      if (emuW < 5000 && emuH < 5000) continue;

      images.push({ data, ext, emuX, emuY, emuW, emuH,
        width: imgData.width, height: imgData.height });
    }

    return images;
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
      onProgress && onProgress(i + 1, totalPages, `正在解析第 ${i + 1}/${totalPages} 页…`);

      const page = await pdf.getPage(i + 1);
      const viewport = page.getViewport({ scale: 1 });
      const pageW = viewport.width;
      const pageH = viewport.height;

      // 先渲染页面（加载所有资源包括图片到 page.objs）
      const renderScale = RENDER_DPI / 72;
      const renderViewport = page.getViewport({ scale: renderScale });
      const canvas = document.createElement('canvas');
      canvas.width = renderViewport.width;
      canvas.height = renderViewport.height;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;

      // 渲染后再提取文本和图片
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

      const imageItems = await extractImages(page, pageH);

      // 背景图：仅无文字、无图片时使用
      let bgData = null, bgImageRelId = null, bgImageExt = null;
      if (!hasText && imageItems.length === 0) {
        const bgBlob = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg', 0.92));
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
