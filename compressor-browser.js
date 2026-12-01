/**
 * PPTX 초고화질 10MB 압축 엔진 (100% 브라우저 클라이언트 사이드)
 * - 슬라이드 XML, 한글 텍스트, 도형, 차트, 수식, 벡터(SVG/EMF/WMF), 임베디드 폰트 바이트 단위 100% 보존
 * - 슬라이드 표시 크기(EMU) + 자르기(Crop) 영역 보정
 * - 투명도(Alpha) 픽셀 정밀 감지 (불투명 PNG만 고화질 JPEG로 안전 전환 + .rels/[Content_Types].xml 완벽 동기화)
 * - 다단계 고선명 리샘플링(Progressive Step-Down) + 24단계 이진 탐색으로 10MB 이하 최고 화질 자동 선택
 */
(function (global) {
  'use strict';

  const EMU_PER_INCH = 914400;
  const MIN_COMPRESS_SIZE_BYTES = 12 * 1024; // 12KB 미만 소형 아이콘은 원본 유지

  const RASTER_EXTS = new Set(['jpg', 'jpeg', 'png', 'bmp', 'tif', 'tiff', 'webp', 'gif']);
  const VECTOR_EXTS = new Set(['svg', 'emf', 'wmf', 'eps']);
  const MEDIA_AV_EXTS = new Set([
    'mp4', 'mov', 'wmv', 'avi', 'mkv', 'm4v', 'webm', 'mpg', 'mpeg',
    'mp3', 'wav', 'm4a', 'wma', 'aac', 'ogg', 'flac',
  ]);
  const ALREADY_COMPRESSED_EXTS = new Set([
    'jpg', 'jpeg', 'png', 'webp', 'gif', 'mp4', 'mov', 'm4v', 'mp3', 'm4a', 'aac', 'zip',
  ]);

  // 화질 최우선 24단계 프로파일 (0 = 최고 화질, 23 = 최대 압축)
  const QUALITY_PROFILES = [
    { level: 0,  label: '최상위 무손실급',   dpi: 300, maxDim: 3840, jpegQ: 0.96 },
    { level: 1,  label: '초고화질 (4K)',     dpi: 300, maxDim: 3200, jpegQ: 0.94 },
    { level: 2,  label: '초고화질',          dpi: 260, maxDim: 2880, jpegQ: 0.92 },
    { level: 3,  label: '최상 화질 (QHD)',   dpi: 240, maxDim: 2560, jpegQ: 0.90 },
    { level: 4,  label: '최상 화질',         dpi: 220, maxDim: 2400, jpegQ: 0.88 },
    { level: 5,  label: '고화질+ (선명)',    dpi: 200, maxDim: 2200, jpegQ: 0.86 },
    { level: 6,  label: '고화질+ (FHD+)',    dpi: 190, maxDim: 2048, jpegQ: 0.84 },
    { level: 7,  label: '고화질 (FHD)',      dpi: 180, maxDim: 1920, jpegQ: 0.82 },
    { level: 8,  label: '고화질 균형',       dpi: 170, maxDim: 1920, jpegQ: 0.80 },
    { level: 9,  label: '고화질 표준',       dpi: 160, maxDim: 1800, jpegQ: 0.78 },
    { level: 10, label: '선명 균형',         dpi: 150, maxDim: 1680, jpegQ: 0.76 },
    { level: 11, label: '표준 고화질',       dpi: 150, maxDim: 1600, jpegQ: 0.74 },
    { level: 12, label: '표준 화질',         dpi: 140, maxDim: 1500, jpegQ: 0.71 },
    { level: 13, label: '균형 최적화',       dpi: 130, maxDim: 1440, jpegQ: 0.68 },
    { level: 14, label: '효율 압축',         dpi: 120, maxDim: 1360, jpegQ: 0.65 },
    { level: 15, label: '효율 압축+',        dpi: 115, maxDim: 1280, jpegQ: 0.62 },
    { level: 16, label: '경량 압축',         dpi: 110, maxDim: 1200, jpegQ: 0.58 },
    { level: 17, label: '경량 압축+',        dpi: 100, maxDim: 1120, jpegQ: 0.54 },
    { level: 18, label: '고효율 압축',       dpi: 96,  maxDim: 1080, jpegQ: 0.50 },
    { level: 19, label: '고효율 압축+',      dpi: 90,  maxDim: 1000, jpegQ: 0.46 },
    { level: 20, label: '강력 압축',         dpi: 84,  maxDim: 960,  jpegQ: 0.42 },
    { level: 21, label: '강력 압축+',        dpi: 78,  maxDim: 880,  jpegQ: 0.38 },
    { level: 22, label: '초강력 압축',       dpi: 72,  maxDim: 800,  jpegQ: 0.33 },
    { level: 23, label: '극한 압축',         dpi: 64,  maxDim: 720,  jpegQ: 0.28 },
  ];

  // --- POSIX 경로 유틸리티 ---
  function normalizePosix(p) {
    const parts = p.split('/');
    const stack = [];
    for (const part of parts) {
      if (!part || part === '.') continue;
      if (part === '..') {
        if (stack.length > 0) stack.pop();
      } else {
        stack.push(part);
      }
    }
    return stack.join('/');
  }

  function dirnamePosix(p) {
    const idx = p.lastIndexOf('/');
    return idx < 0 ? '' : p.slice(0, idx);
  }

  function basenamePosix(p) {
    const idx = p.lastIndexOf('/');
    return idx < 0 ? p : p.slice(idx + 1);
  }

  function relativePosix(fromDir, toPath) {
    const fromParts = fromDir ? normalizePosix(fromDir).split('/') : [];
    const toParts = normalizePosix(toPath).split('/');
    let common = 0;
    while (common < fromParts.length && common < toParts.length && fromParts[common] === toParts[common]) {
      common++;
    }
    const ups = Array(fromParts.length - common).fill('..');
    return ups.concat(toParts.slice(common)).join('/');
  }

  function getExt(filePath) {
    const idx = filePath.lastIndexOf('.');
    return idx >= 0 ? filePath.slice(idx + 1).toLowerCase() : '';
  }

  function classifyEntry(zipPath) {
    const lower = zipPath.toLowerCase();
    const ext = getExt(lower);
    if (lower.startsWith('ppt/fonts/')) return 'fonts';
    if (lower.startsWith('ppt/media/')) {
      if (RASTER_EXTS.has(ext)) return 'images';
      if (VECTOR_EXTS.has(ext)) return 'vectors';
      if (MEDIA_AV_EXTS.has(ext)) return 'avMedia';
      return 'xmlAndOther';
    }
    return 'xmlAndOther';
  }

  function resolveRelsTarget(relsPath, target) {
    if (!target || /^(https?:|mailto:|file:|#)/i.test(target)) return null;
    if (target.startsWith('/')) return normalizePosix(target.slice(1));
    const relsDir = dirnamePosix(relsPath);
    const ownerDir = relsDir === '_rels' ? '' : dirnamePosix(relsDir);
    return normalizePosix(ownerDir ? `${ownerDir}/${target}` : target);
  }

  function yieldUI() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  // GIF89a 다중 프레임(애니메이션 GIF) 여부 검사
  function isAnimatedGif(u8) {
    if (u8.length < 14) return false;
    // GIF87a 또는 GIF89a 헤더 확인
    if (u8[0] !== 0x47 || u8[1] !== 0x49 || u8[2] !== 0x46) return false;
    let frames = 0;
    for (let i = 0; i < u8.length - 3; i++) {
      // Graphic Control Extension: 0x21 0xF9 0x04
      if (u8[i] === 0x21 && u8[i + 1] === 0xf9 && u8[i + 2] === 0x04) {
        frames++;
        if (frames >= 2) return true;
      }
    }
    return false;
  }

  function mimeFromExt(ext) {
    const map = {
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      png: 'image/png',
      webp: 'image/webp',
      gif: 'image/gif',
      bmp: 'image/bmp',
      tif: 'image/tiff',
      tiff: 'image/tiff',
    };
    return map[ext] || 'application/octet-stream';
  }

  // 이미지 바이트 -> ImageBitmap 또는 HTMLImageElement 로드
  async function decodeImage(u8, ext) {
    const blob = new Blob([u8], { type: mimeFromExt(ext) });
    if (typeof createImageBitmap === 'function') {
      try {
        const bitmap = await createImageBitmap(blob);
        return { source: bitmap, width: bitmap.width, height: bitmap.height, close: () => bitmap.close() };
      } catch (_) {
        // fallback to HTMLImageElement
      }
    }
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        resolve({ source: img, width: img.naturalWidth, height: img.naturalHeight, close: () => {} });
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error('이미지 디코딩 실패'));
      };
      img.src = url;
    });
  }

  // 캔버스 기반 실제 투명 픽셀(alpha < 255) 존재 여부 검사
  function detectRealAlpha(decoded) {
    const maxCheck = 1536;
    const scale = Math.min(1, maxCheck / Math.max(decoded.width, decoded.height));
    const w = Math.max(1, Math.round(decoded.width * scale));
    const h = Math.max(1, Math.round(decoded.height * scale));
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.clearRect(0, 0, w, h);
    ctx.drawImage(decoded.source, 0, 0, w, h);
    const data = ctx.getImageData(0, 0, w, h).data;
    for (let i = 3; i < data.length; i += 4) {
      if (data[i] < 250) return true;
    }
    return false;
  }

  // 다단계 고선명 리샘플링 (축소 비율이 클 때 50%씩 단계 축소하여 선명도 극대화)
  function renderHighQualityCanvas(source, srcW, srcH, dstW, dstH, fillWhite) {
    let curSource = source;
    let curW = srcW;
    let curH = srcH;
    const tempCanvases = [];

    // 2배 이상 축소할 경우 50%씩 단계적 다운샘플링
    while (curW * 0.5 > dstW && curH * 0.5 > dstH) {
      const nextW = Math.max(dstW, Math.round(curW * 0.5));
      const nextH = Math.max(dstH, Math.round(curH * 0.5));
      const stepCanvas = document.createElement('canvas');
      stepCanvas.width = nextW;
      stepCanvas.height = nextH;
      const sctx = stepCanvas.getContext('2d');
      sctx.imageSmoothingEnabled = true;
      sctx.imageSmoothingQuality = 'high';
      sctx.drawImage(curSource, 0, 0, nextW, nextH);
      tempCanvases.push(stepCanvas);
      curSource = stepCanvas;
      curW = nextW;
      curH = nextH;
    }

    const finalCanvas = document.createElement('canvas');
    finalCanvas.width = dstW;
    finalCanvas.height = dstH;
    const fctx = finalCanvas.getContext('2d');
    if (fillWhite) {
      fctx.fillStyle = '#ffffff';
      fctx.fillRect(0, 0, dstW, dstH);
    }
    fctx.imageSmoothingEnabled = true;
    fctx.imageSmoothingQuality = 'high';
    fctx.drawImage(curSource, 0, 0, dstW, dstH);

    // 임시 캔버스 메모리 즉시 해제
    for (const c of tempCanvases) {
      c.width = 0;
      c.height = 0;
    }
    return finalCanvas;
  }

  function canvasToUint8Array(canvas, mime, quality) {
    return new Promise((resolve, reject) => {
      canvas.toBlob(
        async (blob) => {
          if (!blob) return reject(new Error('이미지 인코딩 실패'));
          const ab = await blob.arrayBuffer();
          resolve(new Uint8Array(ab));
        },
        mime,
        quality
      );
    });
  }

  // DOMParser로 슬라이드/레이아웃 XML에서 이미지별 최대 유효 표시 크기(인치, Crop 보정 포함) 추출
  function extractImageDisplaySizesFromDoc(xmlStr, relMap, slideSizeIn, usageMap) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlStr, 'application/xml');
    const visitedRids = new Set();

    function recordUsage(rid, wIn, hIn) {
      const mediaPath = relMap.get(rid);
      if (!mediaPath) return;
      visitedRids.add(rid);
      const prev = usageMap.get(mediaPath);
      if (!prev) {
        usageMap.set(mediaPath, { widthIn: wIn, heightIn: hIn });
      } else {
        usageMap.set(mediaPath, {
          widthIn: Math.max(prev.widthIn, wIn),
          heightIn: Math.max(prev.heightIn, hIn),
        });
      }
    }

    // <p:pic> 요소 탐색
    const pics = doc.getElementsByTagNameNS('*', 'pic');
    for (let i = 0; i < pics.length; i++) {
      const pic = pics[i];
      const blips = pic.getElementsByTagNameNS('*', 'blip');
      if (!blips.length) continue;

      let wIn = slideSizeIn.widthIn;
      let hIn = slideSizeIn.heightIn;
      const exts = pic.getElementsByTagNameNS('*', 'ext');
      if (exts.length > 0) {
        const cx = Number(exts[0].getAttribute('cx')) || 0;
        const cy = Number(exts[0].getAttribute('cy')) || 0;
        if (cx > 0 && cy > 0) {
          wIn = cx / EMU_PER_INCH;
          hIn = cy / EMU_PER_INCH;
        }
      }

      // 자르기(Crop: <a:srcRect>) 보정
      const srcRects = pic.getElementsByTagNameNS('*', 'srcRect');
      if (srcRects.length > 0) {
        const sr = srcRects[0];
        const l = Number(sr.getAttribute('l') || 0) / 100000;
        const r = Number(sr.getAttribute('r') || 0) / 100000;
        const t = Number(sr.getAttribute('t') || 0) / 100000;
        const b = Number(sr.getAttribute('b') || 0) / 100000;
        wIn = wIn / Math.max(0.1, 1 - l - r);
        hIn = hIn / Math.max(0.1, 1 - t - b);
      }

      for (let j = 0; j < blips.length; j++) {
        const rid =
          blips[j].getAttribute('r:embed') ||
          blips[j].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
        if (rid) recordUsage(rid, wIn, hIn);
      }
    }

    // 그 외 배경/도형 채우기 <a:blip>는 안전하게 슬라이드 전체 크기로 보호
    const allBlips = doc.getElementsByTagNameNS('*', 'blip');
    for (let i = 0; i < allBlips.length; i++) {
      const rid =
        allBlips[i].getAttribute('r:embed') ||
        allBlips[i].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
      if (rid && !visitedRids.has(rid)) {
        recordUsage(rid, slideSizeIn.widthIn, slideSizeIn.heightIn);
      }
    }
  }

  async function analyzePptx(zip, originalFileSize) {
    const entries = Object.keys(zip.files).filter((p) => !zip.files[p].dir);
    const relsFiles = entries.filter((p) => p.endsWith('.rels'));

    // 1. 슬라이드 크기 및 슬라이드 수 추출
    let slideSizeIn = { widthIn: 13.333, heightIn: 7.5 };
    let slideCount = 0;
    if (zip.files['ppt/presentation.xml']) {
      try {
        const presXml = await zip.files['ppt/presentation.xml'].async('string');
        const doc = new DOMParser().parseFromString(presXml, 'application/xml');
        const sldSz = doc.getElementsByTagNameNS('*', 'sldSz')[0];
        if (sldSz) {
          const cx = Number(sldSz.getAttribute('cx')) || 0;
          const cy = Number(sldSz.getAttribute('cy')) || 0;
          if (cx > 0 && cy > 0) {
            slideSizeIn = { widthIn: cx / EMU_PER_INCH, heightIn: cy / EMU_PER_INCH };
          }
        }
        slideCount = doc.getElementsByTagNameNS('*', 'sldId').length;
      } catch (_) {}
    }
    if (slideCount === 0) {
      slideCount = entries.filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p)).length;
    }

    // 2. 모든 .rels 파싱
    const referencedPaths = new Set();
    const relsByOwner = new Map();
    const parser = new DOMParser();

    for (const relsPath of relsFiles) {
      try {
        const xmlStr = await zip.files[relsPath].async('string');
        const doc = parser.parseFromString(xmlStr, 'application/xml');
        const relEls = doc.getElementsByTagName('Relationship');
        const relMap = new Map();
        for (let i = 0; i < relEls.length; i++) {
          const el = relEls[i];
          if (el.getAttribute('TargetMode') === 'External') continue;
          const id = el.getAttribute('Id');
          const target = el.getAttribute('Target');
          const resolved = resolveRelsTarget(relsPath, target);
          if (resolved) {
            referencedPaths.add(resolved.toLowerCase());
            if (id) relMap.set(id, resolved);
          }
        }
        const ownerPath = relsPath.replace('/_rels/', '/').replace(/\.rels$/, '');
        relsByOwner.set(ownerPath, relMap);
      } catch (_) {}
    }

    // 3. 이미지 표시 크기 추출
    const imageDisplayUsage = new Map();
    const xmlOwners = entries.filter((p) =>
      /^ppt\/(slides|slideLayouts|slideMasters|notesSlides)\/[^/]+\.xml$/i.test(p)
    );
    for (const ownerPath of xmlOwners) {
      const relMap = relsByOwner.get(ownerPath);
      if (!relMap || relMap.size === 0) continue;
      try {
        const xmlStr = await zip.files[ownerPath].async('string');
        extractImageDisplaySizesFromDoc(xmlStr, relMap, slideSizeIn, imageDisplayUsage);
      } catch (_) {}
    }

    // 4. 파일 분류 및 버퍼 로드
    const breakdown = {
      images: { count: 0, bytes: 0 },
      fonts: { count: 0, bytes: 0 },
      vectors: { count: 0, bytes: 0 },
      avMedia: { count: 0, bytes: 0 },
      xmlAndOther: { count: 0, bytes: 0 },
    };

    const rasterImages = [];
    const unusedMedia = [];
    const fontFiles = [];
    const entryBuffers = new Map();

    for (const entryPath of entries) {
      const u8 = await zip.files[entryPath].async('uint8array');
      entryBuffers.set(entryPath, u8);
      const cat = classifyEntry(entryPath);
      breakdown[cat].count += 1;
      breakdown[cat].bytes += u8.length;

      if (entryPath.toLowerCase().startsWith('ppt/fonts/')) {
        fontFiles.push(entryPath);
      }

      if (entryPath.toLowerCase().startsWith('ppt/media/')) {
        const isReferenced = referencedPaths.has(entryPath.toLowerCase());
        if (!isReferenced) {
          unusedMedia.push({ path: entryPath, bytes: u8.length });
        }
        if (cat === 'images') {
          rasterImages.push({
            path: entryPath,
            ext: getExt(entryPath),
            originalSize: u8.length,
            buffer: u8,
            isReferenced,
            usage: imageDisplayUsage.get(entryPath) || null,
          });
        }
      }
    }

    return {
      originalFileSize,
      slideCount,
      slideSizeIn,
      breakdown,
      rasterImages,
      unusedMedia,
      fontFiles,
      entryBuffers,
      entries,
    };
  }

  async function inspectRasterImages(rasterImages, onProgress) {
    const inspected = [];
    for (let i = 0; i < rasterImages.length; i++) {
      const img = rasterImages[i];
      const info = {
        ...img,
        width: 0,
        height: 0,
        hasRealAlpha: false,
        isAnimated: false,
        canOptimize: false,
      };

      if (img.ext === 'gif' && isAnimatedGif(img.buffer)) {
        info.isAnimated = true;
      } else {
        try {
          const decoded = await decodeImage(img.buffer, img.ext);
          info.width = decoded.width;
          info.height = decoded.height;

          if (img.ext !== 'jpg' && img.ext !== 'jpeg' && img.ext !== 'bmp') {
            info.hasRealAlpha = detectRealAlpha(decoded);
          }
          decoded.close();
          info.canOptimize = info.width > 0 && info.height > 0 && img.originalSize >= MIN_COMPRESS_SIZE_BYTES;
        } catch (_) {
          // 브라우저가 디코딩 못 하는 포맷(TIFF 등)은 원본 100% 유지
          info.canOptimize = false;
        }
      }

      inspected.push(info);
      if (onProgress && (i % 3 === 0 || i === rasterImages.length - 1)) {
        onProgress({
          stage: 'inspect',
          message: `이미지 정밀 분석 중 (${i + 1}/${rasterImages.length})`,
          percent: 10 + Math.round(((i + 1) / Math.max(1, rasterImages.length)) * 16),
        });
        await yieldUI();
      }
    }
    return inspected;
  }

  async function optimizeSingleImage(imgInfo, profile, options) {
    if (!imgInfo.canOptimize) {
      return {
        buffer: imgInfo.buffer,
        ext: imgInfo.ext,
        width: imgInfo.width,
        height: imgInfo.height,
        changed: false,
        convertedFormat: false,
      };
    }

    let targetMaxW = profile.maxDim;
    let targetMaxH = profile.maxDim;

    if (options.smartResize && imgInfo.usage) {
      const dpiW = Math.round(imgInfo.usage.widthIn * profile.dpi);
      const dpiH = Math.round(imgInfo.usage.heightIn * profile.dpi);
      const minGuard = profile.level <= 8 ? 960 : profile.level <= 15 ? 720 : 540;
      targetMaxW = Math.min(profile.maxDim, Math.max(dpiW, minGuard));
      targetMaxH = Math.min(profile.maxDim, Math.max(dpiH, minGuard));
    }

    const scale = Math.min(targetMaxW / imgInfo.width, targetMaxH / imgInfo.height, 1);
    const dstW = Math.max(1, Math.round(imgInfo.width * scale));
    const dstH = Math.max(1, Math.round(imgInfo.height * scale));
    const needResize = dstW < imgInfo.width || dstH < imgInfo.height;

    // 투명 배경 PNG인데 리사이즈도 필요 없다면 브라우저 Canvas PNG 재인코딩 시 오히려 커질 수 있으므로 원본 유지
    if (imgInfo.hasRealAlpha && !needResize && imgInfo.ext === 'png') {
      return {
        buffer: imgInfo.buffer,
        ext: imgInfo.ext,
        width: imgInfo.width,
        height: imgInfo.height,
        changed: false,
        convertedFormat: false,
      };
    }

    let decoded;
    try {
      decoded = await decodeImage(imgInfo.buffer, imgInfo.ext);
    } catch (_) {
      return {
        buffer: imgInfo.buffer,
        ext: imgInfo.ext,
        width: imgInfo.width,
        height: imgInfo.height,
        changed: false,
        convertedFormat: false,
      };
    }

    const outExt = imgInfo.hasRealAlpha ? 'png' : 'jpg';
    const canvas = renderHighQualityCanvas(decoded.source, decoded.width, decoded.height, dstW, dstH, !imgInfo.hasRealAlpha);
    decoded.close();

    let outU8;
    try {
      if (outExt === 'png') {
        outU8 = await canvasToUint8Array(canvas, 'image/png');
      } else {
        outU8 = await canvasToUint8Array(canvas, 'image/jpeg', profile.jpegQ);
      }
    } finally {
      canvas.width = 0;
      canvas.height = 0;
    }

    // 원본보다 절감 효과가 2% 미만이면 원본 100% 보존!
    if (outU8.length >= imgInfo.originalSize * 0.98) {
      return {
        buffer: imgInfo.buffer,
        ext: imgInfo.ext,
        width: imgInfo.width,
        height: imgInfo.height,
        changed: false,
        convertedFormat: false,
      };
    }

    const origExtNormalized = imgInfo.ext === 'jpeg' ? 'jpg' : imgInfo.ext;
    return {
      buffer: outU8,
      ext: outExt,
      width: dstW,
      height: dstH,
      changed: true,
      convertedFormat: origExtNormalized !== outExt,
    };
  }

  async function buildPptxBlob(analysis, optimizedMediaMap, options) {
    const outZip = new global.JSZip();
    const textDecoder = new TextDecoder('utf-8');
    const textEncoder = new TextEncoder();

    const removedPaths = new Set();
    if (options.removeUnusedMedia) {
      for (const u of analysis.unusedMedia) removedPaths.add(u.path);
    }
    if (!options.preserveFonts) {
      for (const f of analysis.fontFiles) removedPaths.add(f);
    }

    const existingPathsLower = new Set(
      analysis.entries.filter((p) => !removedPaths.has(p)).map((p) => p.toLowerCase())
    );
    const renameMap = new Map();
    const neededExtensions = new Set();

    for (const [oldPath, opt] of optimizedMediaMap.entries()) {
      if (removedPaths.has(oldPath)) continue;
      const oldExt = getExt(oldPath);
      if (opt.changed && opt.ext !== oldExt) {
        const base = oldPath.slice(0, oldPath.length - oldExt.length - 1);
        let candidate = `${base}.${opt.ext}`;
        let suffix = 1;
        while (
          candidate.toLowerCase() !== oldPath.toLowerCase() &&
          existingPathsLower.has(candidate.toLowerCase())
        ) {
          candidate = `${base}_opt${suffix}.${opt.ext}`;
          suffix += 1;
        }
        existingPathsLower.delete(oldPath.toLowerCase());
        existingPathsLower.add(candidate.toLowerCase());
        renameMap.set(oldPath, candidate);
        neededExtensions.add(opt.ext);
      }
    }

    const renameMapLower = new Map();
    for (const [oldP, newP] of renameMap.entries()) {
      renameMapLower.set(oldP.toLowerCase(), newP);
    }

    const escapeRegExp = (str) => str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

    for (const entryPath of analysis.entries) {
      if (removedPaths.has(entryPath)) continue;

      if (optimizedMediaMap.has(entryPath)) {
        const opt = optimizedMediaMap.get(entryPath);
        const finalPath = renameMap.get(entryPath) || entryPath;
        const finalExt = getExt(finalPath);
        outZip.file(finalPath, opt.buffer, {
          compression: ALREADY_COMPRESSED_EXTS.has(finalExt) ? 'STORE' : 'DEFLATE',
          compressionOptions: { level: 9 },
        });
        continue;
      }

      if (entryPath === '[Content_Types].xml') {
        let xml = textDecoder.decode(analysis.entryBuffers.get(entryPath));
        const mimeByExt = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png' };
        for (const ext of neededExtensions) {
          if (!new RegExp(`Extension=["']${ext}["']`, 'i').test(xml) && mimeByExt[ext]) {
            xml = xml.replace(
              /<\/Types>/i,
              `<Default Extension="${ext}" ContentType="${mimeByExt[ext]}"/></Types>`
            );
          }
        }
        for (const rem of removedPaths) {
          const overrideRe = new RegExp(
            `<Override\\b[^>]*PartName=["']${escapeRegExp('/' + rem)}["'][^>]*\\/>`,
            'gi'
          );
          xml = xml.replace(overrideRe, '');
        }
        for (const [oldPath, newPath] of renameMap.entries()) {
          const newMime = mimeByExt[getExt(newPath)] || 'image/jpeg';
          const overrideRe = new RegExp(
            `<Override\\b[^>]*PartName=["']${escapeRegExp('/' + oldPath)}["'][^>]*\\/>`,
            'gi'
          );
          xml = xml.replace(overrideRe, `<Override PartName="/${newPath}" ContentType="${newMime}"/>`);
        }
        outZip.file(entryPath, textEncoder.encode(xml), {
          compression: 'DEFLATE',
          compressionOptions: { level: 9 },
        });
        continue;
      }

      if (entryPath.endsWith('.rels')) {
        let xml = textDecoder.decode(analysis.entryBuffers.get(entryPath));
        let modified = false;

        if (renameMap.size > 0) {
          xml = xml.replace(
            /(<Relationship\b[^>]*\bTarget=(['"]))([^'"]+)(\2[^>]*>)/gi,
            (match, pre, _quote, target, post) => {
              const resolved = resolveRelsTarget(entryPath, target);
              const newResolved = resolved
                ? renameMap.get(resolved) || renameMapLower.get(resolved.toLowerCase())
                : null;
              if (newResolved) {
                let newTarget;
                if (target.startsWith('/')) {
                  newTarget = `/${newResolved}`;
                } else {
                  const relsDir = dirnamePosix(entryPath);
                  const ownerDir = relsDir === '_rels' ? '' : dirnamePosix(relsDir);
                  newTarget = ownerDir ? relativePosix(ownerDir, newResolved) : newResolved;
                }
                modified = true;
                return `${pre}${newTarget}${post}`;
              }
              return match;
            }
          );
        }

        if (!options.preserveFonts && entryPath === 'ppt/_rels/presentation.xml.rels') {
          const cleaned = xml.replace(
            /<Relationship\b[^>]*(?:Type="[^"]*\/font"|Target="fonts\/[^"]*")[^>]*\/>/gi,
            ''
          );
          if (cleaned !== xml) {
            xml = cleaned;
            modified = true;
          }
        }

        outZip.file(
          entryPath,
          modified ? textEncoder.encode(xml) : analysis.entryBuffers.get(entryPath),
          { compression: 'DEFLATE', compressionOptions: { level: 9 } }
        );
        continue;
      }

      if (!options.preserveFonts && entryPath === 'ppt/presentation.xml') {
        let xml = textDecoder.decode(analysis.entryBuffers.get(entryPath));
        xml = xml.replace(/<p:embeddedFontLst>[\s\S]*?<\/p:embeddedFontLst>/gi, '');
        outZip.file(entryPath, textEncoder.encode(xml), {
          compression: 'DEFLATE',
          compressionOptions: { level: 9 },
        });
        continue;
      }

      // 슬라이드 XML, 도형, 차트, 수식, 벡터, 동영상 등은 바이트 단위 100% 원본 유지
      const ext = getExt(entryPath);
      outZip.file(entryPath, analysis.entryBuffers.get(entryPath), {
        compression: ALREADY_COMPRESSED_EXTS.has(ext) ? 'STORE' : 'DEFLATE',
        compressionOptions: { level: 9 },
      });
    }

    return outZip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      compression: 'DEFLATE',
      compressionOptions: { level: 9 },
    });
  }

  async function evaluateProfile(analysis, inspectedImages, profile, options) {
    const optimizedMediaMap = new Map();
    const activeImages = inspectedImages.filter(
      (img) => !(options.removeUnusedMedia && !img.isReferenced)
    );

    for (let i = 0; i < activeImages.length; i++) {
      const img = activeImages[i];
      const res = await optimizeSingleImage(img, profile, options);
      optimizedMediaMap.set(img.path, res);
      if (i % 3 === 2) await yieldUI();
    }

    const blob = await buildPptxBlob(analysis, optimizedMediaMap, options);
    return { blob, optimizedMediaMap, profile };
  }

  async function compressPptxFile(file, userOptions = {}, onProgress = () => {}) {
    const startTime = performance.now();
    const targetMB = Number(userOptions.targetMB) > 0 ? Number(userOptions.targetMB) : 10;
    const targetBytes = Math.floor(targetMB * 995 * 1000);

    const options = {
      targetMB,
      targetBytes,
      preserveFonts: userOptions.preserveFonts !== false,
      removeUnusedMedia: userOptions.removeUnusedMedia !== false,
      smartResize: userOptions.smartResize !== false,
    };

    onProgress({ stage: 'load', message: 'PPTX 패키지 구조 분석 중...', percent: 5 });
    await yieldUI();

    const arrayBuffer = await file.arrayBuffer();
    let zip;
    try {
      zip = await global.JSZip.loadAsync(arrayBuffer);
    } catch (_) {
      throw new Error('올바른 PPTX 파일이 아닙니다. (.ppt 구버전 파일이라면 PowerPoint에서 .pptx로 저장 후 올려 주세요.)');
    }

    if (!zip.files['[Content_Types].xml'] || !zip.files['ppt/presentation.xml']) {
      throw new Error('표준 PowerPoint(.pptx) 구조가 아닙니다. 암호가 걸린 파일이거나 손상된 파일일 수 있습니다.');
    }

    const analysis = await analyzePptx(zip, file.size);
    const inspectedImages = await inspectRasterImages(analysis.rasterImages, onProgress);

    onProgress({
      stage: 'baseline',
      message: `슬라이드 ${analysis.slideCount}장 · 이미지 ${inspectedImages.length}개 확인 완료. 무손실 최적화 점검 중...`,
      percent: 28,
    });
    await yieldUI();

    // 1단계: 무손실 정리 + ZIP 재압축만으로 10MB 이하인지 확인
    const untouchedMap = new Map();
    for (const img of inspectedImages) {
      if (options.removeUnusedMedia && !img.isReferenced) continue;
      untouchedMap.set(img.path, {
        buffer: img.buffer,
        ext: img.ext,
        width: img.width,
        height: img.height,
        changed: false,
        convertedFormat: false,
      });
    }
    const losslessBlob = await buildPptxBlob(analysis, untouchedMap, options);

    let bestResult = null;
    const searchHistory = [];
    let appliedProfile = {
      level: -1,
      label: '무손실 원본 유지 (화질 100%)',
      dpi: null,
      maxDim: null,
      jpegQ: 1.0,
    };

    if (losslessBlob.size <= options.targetBytes) {
      bestResult = { blob: losslessBlob, optimizedMediaMap: untouchedMap, profile: appliedProfile };
      searchHistory.push({ label: appliedProfile.label, size: losslessBlob.size, passed: true });
    } else {
      // 2단계: 24단계 이진 탐색으로 목표 용량 이하의 최고 화질 탐색
      onProgress({
        stage: 'optimize',
        message: '목표 용량 이하의 최고 화질 구간을 자동 탐색 중...',
        percent: 35,
      });
      await yieldUI();

      const evalCache = new Map();
      let stepCount = 0;
      const maxExpectedSteps = 7;

      async function runLevel(idx) {
        if (evalCache.has(idx)) return evalCache.get(idx);
        const profile = QUALITY_PROFILES[idx];
        stepCount += 1;
        const pct = Math.min(92, 35 + Math.round((stepCount / maxExpectedSteps) * 55));
        const qPct = Math.round(profile.jpegQ * 100);
        onProgress({
          stage: 'optimize',
          message: `화질 탐색 [${profile.label} · Q${qPct} · ${profile.dpi}DPI] 테스트 중...`,
          percent: pct,
        });
        await yieldUI();

        const res = await evaluateProfile(analysis, inspectedImages, profile, options);
        evalCache.set(idx, res);
        searchHistory.push({
          level: idx,
          label: profile.label,
          jpegQ: qPct,
          dpi: profile.dpi,
          size: res.blob.size,
          passed: res.blob.size <= options.targetBytes,
        });
        return res;
      }

      const topRes = await runLevel(0);
      if (topRes.blob.size <= options.targetBytes) {
        bestResult = topRes;
      } else {
        let low = 1;
        let high = QUALITY_PROFILES.length - 1;
        let candidate = null;

        while (low <= high) {
          const mid = Math.floor((low + high) / 2);
          const res = await runLevel(mid);
          if (res.blob.size <= options.targetBytes) {
            candidate = res;
            high = mid - 1;
          } else {
            low = mid + 1;
          }
        }

        bestResult = candidate || (await runLevel(QUALITY_PROFILES.length - 1));
      }
      appliedProfile = bestResult.profile;
    }

    onProgress({ stage: 'finalize', message: '최종 리포트 생성 중...', percent: 97 });
    await yieldUI();

    const finalBlob = bestResult.blob;
    const targetAchieved = finalBlob.size <= options.targetBytes;

    const afterBreakdown = {
      images: { count: 0, bytes: 0 },
      fonts: {
        count: options.preserveFonts ? analysis.breakdown.fonts.count : 0,
        bytes: options.preserveFonts ? analysis.breakdown.fonts.bytes : 0,
      },
      vectors: { ...analysis.breakdown.vectors },
      avMedia: { ...analysis.breakdown.avMedia },
      xmlAndOther: { ...analysis.breakdown.xmlAndOther },
    };

    const imageDetails = [];
    for (const img of inspectedImages) {
      if (options.removeUnusedMedia && !img.isReferenced) {
        imageDetails.push({
          name: basenamePosix(img.path),
          status: '미사용 제거',
          origFormat: img.ext.toUpperCase(),
          newFormat: '-',
          origSize: img.originalSize,
          newSize: 0,
          origDim: img.width ? `${img.width}×${img.height}` : '-',
          newDim: '-',
        });
        continue;
      }
      const opt = bestResult.optimizedMediaMap.get(img.path);
      const newSize = opt ? opt.buffer.length : img.originalSize;
      afterBreakdown.images.count += 1;
      afterBreakdown.images.bytes += newSize;

      imageDetails.push({
        name: basenamePosix(img.path),
        status: !opt?.changed
          ? img.isAnimated
            ? '애니메이션 유지'
            : '원본 유지'
          : opt.convertedFormat
          ? '포맷 최적화'
          : '화질 최적화',
        origFormat: img.ext.toUpperCase(),
        newFormat: (opt ? opt.ext : img.ext).toUpperCase(),
        origSize: img.originalSize,
        newSize,
        origDim: img.width ? `${img.width}×${img.height}` : '-',
        newDim: opt?.width ? `${opt.width}×${opt.height}` : '-',
      });
    }
    imageDetails.sort((a, b) => (b.origSize - b.newSize) - (a.origSize - a.newSize));

    const warnings = [];
    if (!targetAchieved) {
      if (analysis.breakdown.avMedia.bytes > 1024 * 1024) {
        warnings.push(
          `슬라이드 내 동영상/오디오 파일(${(analysis.breakdown.avMedia.bytes / 1024 / 1024).toFixed(2)} MB)이 포함되어 있어 이미지 압축만으로는 ${targetMB}MB 이하로 줄이기 어렵습니다.`
        );
      }
      if (options.preserveFonts && analysis.breakdown.fonts.bytes > 2 * 1024 * 1024) {
        warnings.push(
          `글자 깨짐 방지를 위해 보존된 임베디드 폰트(${(analysis.breakdown.fonts.bytes / 1024 / 1024).toFixed(2)} MB)가 큰 용량을 차지하고 있습니다. 아래 버튼으로 임베디드 폰트를 제외하고 다시 변환하면 용량을 크게 줄일 수 있습니다.`
        );
      }
      if (analysis.breakdown.vectors.bytes > 3 * 1024 * 1024) {
        warnings.push(
          `수식·차트 등 벡터 파일(${(analysis.breakdown.vectors.bytes / 1024 / 1024).toFixed(2)} MB)은 글자/도형 깨짐 방지를 위해 원본 보존되었습니다.`
        );
      }
      if (warnings.length === 0) {
        warnings.push(`이미지 수가 매우 많아 최대 압축을 적용했으나 ${targetMB}MB를 소폭 초과했습니다.`);
      }
    }

    const elapsedMs = Math.round(performance.now() - startTime);
    onProgress({ stage: 'done', message: '최적화 완료!', percent: 100 });

    const baseName = file.name.replace(/\.pptx$/i, '');
    const outputFileName = `${baseName}_${targetMB}MB최적화.pptx`;

    return {
      blob: finalBlob,
      report: {
        originalName: file.name,
        outputFileName,
        originalSize: file.size,
        finalSize: finalBlob.size,
        savedBytes: Math.max(0, file.size - finalBlob.size),
        savedPercent:
          file.size > 0 ? Number((((file.size - finalBlob.size) / file.size) * 100).toFixed(1)) : 0,
        targetMB,
        targetBytes: options.targetBytes,
        targetAchieved,
        slideCount: analysis.slideCount,
        appliedProfile: {
          level: appliedProfile.level,
          label: appliedProfile.label,
          jpegQ: Math.round(appliedProfile.jpegQ * 100),
          dpi: appliedProfile.dpi,
          maxDim: appliedProfile.maxDim,
        },
        stats: {
          totalImages: inspectedImages.length,
          fontsPreserved: options.preserveFonts,
          fontCount: analysis.breakdown.fonts.count,
          fontBytes: analysis.breakdown.fonts.bytes,
          vectorCount: analysis.breakdown.vectors.count,
        },
        breakdown: {
          before: analysis.breakdown,
          after: afterBreakdown,
        },
        searchHistory,
        imageDetails,
        warnings,
        elapsedMs,
      },
    };
  }

  global.PPTXCompressor = {
    compressPptxFile,
    QUALITY_PROFILES,
  };
})(window);
