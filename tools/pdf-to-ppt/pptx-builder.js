/**
 * PPTX 构建器 — 生成标准 Office Open XML 格式
 * 手写 XML 生成，零依赖
 */

const PptxBuilder = (() => {
  const EMU_PER_POINT = 12700; // 1 point = 12700 EMU

  // XML 转义 + 剔除非法控制字符
  function esc(str) {
    return String(str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // 确保数值合法（≥0，整数）
  function validEmu(v, min) {
    const n = Math.max(min || 0, Math.round(v || 0));
    return isFinite(n) ? n : (min || 0);
  }

  // 字号校验 (hundredths of point, 100=1pt, max 4000pt)
  function validFontSize(fs) {
    const n = Math.round((fs || 12) * 100);
    return Math.min(400000, Math.max(100, isFinite(n) ? n : 1200));
  }

  // 颜色校验
  function validHexColor(hex) {
    return /^[0-9a-fA-F]{6}$/.test(hex) ? hex : '000000';
  }

  // 字体名校验
  function validFontName(name) {
    const cleaned = String(name || '').replace(/[^a-zA-Z0-9\-_\s,]/g, '').trim();
    return cleaned || 'Arial';
  }

  // 颜色转换：pdf.js 颜色数组 [r, g, b] (0-1) → hex
  function colorToHex(color) {
    if (!color || color.length < 3) return '000000';
    const r = Math.round(color[0] * 255).toString(16).padStart(2, '0');
    const g = Math.round(color[1] * 255).toString(16).padStart(2, '0');
    const b = Math.round(color[2] * 255).toString(16).padStart(2, '0');
    return `${r}${g}${b}`;
  }

  // 字号：pdf.js fontSize (points) → PPTX 字号 (100ths of a point)
  function fontSizeToPptx(fontSize) {
    return Math.round((fontSize || 12) * 100);
  }

  function buildSlideXml(slide, slideIndex) {
    let shapes = '';
    let shapeId = slideIndex * 1000 + 1;

    // 背景图（页面渲染，仅无文字无图片页）
    if (slide.bgImageRelId) {
      shapes += `
    <p:pic>
      <p:nvPicPr>
        <p:cNvPr id="${shapeId++}" name="PageBg"/>
        <p:cNvPicPr/>
        <p:nvPr/>
      </p:nvPicPr>
      <p:blipFill>
        <a:blip r:embed="${slide.bgImageRelId}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </p:blipFill>
      <p:spPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="${validEmu(slide.emuW,1)}" cy="${validEmu(slide.emuH,1)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </p:spPr>
    </p:pic>`;
    }

    // 嵌入图片
    if (slide.imageItems) {
      for (const img of slide.imageItems) {
        shapes += `
    <p:pic>
      <p:nvPicPr>
        <p:cNvPr id="${shapeId++}" name="Img ${img.relId}"/>
        <p:cNvPicPr/>
        <p:nvPr/>
      </p:nvPicPr>
      <p:blipFill>
        <a:blip r:embed="${img.relId}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </p:blipFill>
      <p:spPr>
        <a:xfrm>
          <a:off x="${validEmu(img.emuX)}" y="${validEmu(img.emuY)}"/>
          <a:ext cx="${validEmu(img.emuW,1)}" cy="${validEmu(img.emuH,1)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </p:spPr>
    </p:pic>`;
      }
    }

    // 文本框
    for (const text of slide.textItems) {
      const x = validEmu(text.emuX);
      const y = validEmu(text.emuY);
      const w = validEmu(text.emuW, 1);
      const h = validEmu(text.emuH, 1);
      const fontSize = validFontSize(text.fontSize);
      const hexColor = validHexColor(colorToHex(text.color));
      const fontName = validFontName(text.fontName);
      const safeText = esc(text.str);
      if (!safeText) continue;

      shapes += `
    <p:sp>
      <p:nvSpPr>
        <p:cNvPr id="${shapeId++}" name="Text ${shapeId}"/>
        <p:cNvSpPr txBox="1"/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm>
          <a:off x="${x}" y="${y}"/>
          <a:ext cx="${w}" cy="${h}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:noFill/>
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square" rtlCol="0" lIns="0" tIns="0" rIns="0" bIns="0"/>
        <a:p>
          <a:r>
            <a:rPr sz="${fontSize}" b="0" i="0" u="none" strike="noStrike" baseline="0">
              <a:solidFill><a:srgbClr val="${hexColor}"/></a:solidFill>
              <a:latin typeface="${fontName}"/>
              <a:ea typeface="${fontName}"/>
            </a:rPr>
            <a:t>${safeText}</a:t>
          </a:r>
          <a:endParaRPr sz="${fontSize}"/>
        </a:p>
      </p:txBody>
    </p:sp>`;
      shapeId++;
    }

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="${validEmu(slide.emuW,1)}" cy="${validEmu(slide.emuH,1)}"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="${slide.emuW}" cy="${slide.emuH}"/>
        </a:xfrm>
      </p:grpSpPr>
      ${shapes}
    </p:spTree>
  </p:cSld>
</p:sld>`;
  }

  function buildSlideRelXml(slide) {
    let rels = '';
    if (slide.bgImageRelId) {
      rels += `<Relationship Id="${slide.bgImageRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/slide${slide.index}_bg.jpg"/>`;
    }
    if (slide.imageItems) {
      for (const img of slide.imageItems) {
        rels += `<Relationship Id="${img.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${img.mediaName}"/>`;
      }
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  ${rels}
</Relationships>`;
  }

  function buildPresentationXml(slideCount, emuW, emuH) {
    let slideList = '';
    for (let i = 0; i < slideCount; i++) {
      slideList += `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`;
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId0"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>${slideList}</p:sldIdLst>
  <p:sldSz cx="${emuW}" cy="${emuH}"/>
  <p:notesSz cx="${emuW}" cy="${emuH}"/>
</p:presentation>`;
  }

  function buildPresRelXml(slideCount) {
    let rels = `<Relationship Id="rId0" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`;
    for (let i = 0; i < slideCount; i++) {
      rels += `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`;
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`;
  }

  // 精简版默认主题
  function buildThemeXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Default">
  <a:themeElements>
    <a:clrScheme name="Default">
      <a:dk1><a:srgbClr val="000000"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Default">
      <a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/></a:majorFont>
      <a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Default">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
  }

  function buildSlideMasterXml(emuW, emuH) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emuW}" cy="${emuH}"/><a:chOff x="0" y="0"/><a:chExt cx="${emuW}" cy="${emuH}"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`;
  }

  function buildSlideLayoutXml(emuW, emuH) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emuW}" cy="${emuH}"/><a:chOff x="0" y="0"/><a:chExt cx="${emuW}" cy="${emuH}"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;
  }

  function buildContentTypesXml(slideCount, hasImages) {
    let types = `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`;
    for (let i = 0; i < slideCount; i++) {
      types += `\n  <Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
    }
    if (hasImages) {
      types += `\n  <Default Extension="jpg" ContentType="image/jpeg"/>`;
      types += `\n  <Default Extension="jpeg" ContentType="image/jpeg"/>`;
      types += `\n  <Default Extension="png" ContentType="image/png"/>`;
      types += `\n  <Default Extension="gif" ContentType="image/gif"/>`;
      types += `\n  <Default Extension="webp" ContentType="image/webp"/>`;
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${types}
</Types>`;
  }

  function buildCoreXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>PDF Conversion</dc:title>
  <dc:creator>Architect Tools</dc:creator>
  <cp:lastModifiedBy>Architect Tools</cp:lastModifiedBy>
  <cp:revision>1</cp:revision>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>
</cp:coreProperties>`;
  }

  function buildAppXml(slideCount) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Architect Tools PDF-to-PPT</Application>
  <Slides>${slideCount}</Slides>
  <PresentationFormat>Widescreen</PresentationFormat>
</Properties>`;
  }

  function buildRelsXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;
  }

  /**
   * 主入口
   * @param {Array} slides - [{textItems, imageItems, emuW, emuH, bgImageData, ...}]
   * @returns {Uint8Array} PPTX 文件的 ZIP 数据
   */
  function build(slides) {
    if (!slides.length) throw new Error('没有页面数据');

    const emuW = slides[0].emuW;
    const emuH = slides[0].emuH;
    const slideCount = slides.length;
    const hasBgImages = slides.some(s => s.bgImageData);
    const hasEmbedImages = slides.some(s => s.imageItems && s.imageItems.length > 0);
    const hasImages = hasBgImages || hasEmbedImages;

    // 为每张嵌入图片分配 relId 和 mediaName
    let globalImgIdx = 0;
    for (let i = 0; i < slides.length; i++) {
      if (slides[i].imageItems) {
        for (const img of slides[i].imageItems) {
          globalImgIdx++;
          img.relId = `rId_img${globalImgIdx}`;
          img.mediaName = `img${globalImgIdx}.${img.ext}`;
        }
      }
    }

    const files = [];

    // 内容类型（OPC 要求必须第一）
    files.push({ filename: '[Content_Types].xml', data: new TextEncoder().encode(buildContentTypesXml(slideCount, hasImages)) });
    // 根关系
    files.push({ filename: '_rels/.rels', data: new TextEncoder().encode(buildRelsXml()) });
    // docProps
    files.push({ filename: 'docProps/core.xml', data: new TextEncoder().encode(buildCoreXml()) });
    files.push({ filename: 'docProps/app.xml', data: new TextEncoder().encode(buildAppXml(slideCount)) });
    // 演示文稿
    files.push({ filename: 'ppt/presentation.xml', data: new TextEncoder().encode(buildPresentationXml(slideCount, emuW, emuH)) });
    files.push({ filename: 'ppt/_rels/presentation.xml.rels', data: new TextEncoder().encode(buildPresRelXml(slideCount)) });
    // 主题
    files.push({ filename: 'ppt/theme/theme1.xml', data: new TextEncoder().encode(buildThemeXml()) });
    // 母版
    files.push({ filename: 'ppt/slideMasters/slideMaster1.xml', data: new TextEncoder().encode(buildSlideMasterXml(emuW, emuH)) });
    files.push({ filename: 'ppt/slideLayouts/slideLayout1.xml', data: new TextEncoder().encode(buildSlideLayoutXml(emuW, emuH)) });
    // 母版关系
    files.push({ filename: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId0" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`
    )});

    // 每页幻灯片
    for (let i = 0; i < slides.length; i++) {
      const slide = slides[i];
      slide.index = i + 1;
      files.push({ filename: `ppt/slides/slide${i + 1}.xml`, data: new TextEncoder().encode(buildSlideXml(slide, i)) });
      files.push({ filename: `ppt/slides/_rels/slide${i + 1}.xml.rels`, data: new TextEncoder().encode(buildSlideRelXml(slide)) });

      // 背景图
      if (slide.bgImageData) {
        const ext = slide.bgImageExt || 'jpg';
        files.push({ filename: `ppt/media/slide${i + 1}_bg.${ext}`, data: slide.bgImageData });
      }
      // 嵌入图片
      if (slide.imageItems) {
        for (const img of slide.imageItems) {
          files.push({ filename: `ppt/media/${img.mediaName}`, data: img.data });
        }
      }
    }

    return ZipWriter.build(files);
  }

  return { build, EMU_PER_POINT };
})();
