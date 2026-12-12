/* Allega File Grandi - compressione e divisione file, tutto nel browser (nessun upload). */
(function (global) {
  'use strict';
  const { PDFDocument, PDFName, PDFNumber, PDFRawStream, PDFArray, PDFDict, PDFRef } = global.PDFLib;

  // cartella di questo script: le librerie sono in ./lib accanto a compress.js
  const LIB_BASE = new URL('lib/', document.currentScript ? document.currentScript.src : location.href).href;

  const PRESETS = {
    alta:      { label: 'Alta qualità',        maxPx: 2560, q: 0.85, pdfMaxPx: 2200, pdfQ: 0.80, dpi: 150 },
    bilanciata:{ label: 'Bilanciata',          maxPx: 1920, q: 0.75, pdfMaxPx: 1600, pdfQ: 0.70, dpi: 120 },
    massima:   { label: 'Massima compressione', maxPx: 1280, q: 0.60, pdfMaxPx: 1100, pdfQ: 0.55, dpi: 96 },
  };

  // --------------------------------------------------------------- tipi di file
  const ext = name => (/\.([^.]+)$/.exec(name) || [, ''])[1].toLowerCase();
  const IMG = ['jpg', 'jpeg', 'png', 'webp', 'bmp'];
  const OFFICE = ['docx', 'docm', 'xlsx', 'xlsm', 'pptx', 'pptm', 'odt', 'ods', 'odp'];
  // formati già compressi: ricomprimerli con ZIP non serve
  const ALREADY = ['zip', 'rar', '7z', 'gz', 'tgz', 'bz2', 'xz', 'mp4', 'mov', 'm4v', 'avi', 'mkv', 'webm', 'wmv', 'mp3', 'm4a', 'aac', 'ogg', 'opus', 'flac', 'heic', 'heif', 'gif', 'jfif', 'avif', 'msi', 'apk', 'jar', 'epub'];
  function classify(name) {
    const e = ext(name);
    if (e === 'pdf') return 'pdf';
    if (IMG.includes(e)) return 'image';
    if (OFFICE.includes(e)) return 'office';
    if (ALREADY.includes(e)) return 'compressed';
    return 'zippable';
  }

  // --------------------------------------------------------------- utilità canvas
  function canvasToBlob(canvas, type, q) {
    return new Promise((res, rej) => canvas.toBlob(b => b ? res(b) : rej(new Error('Conversione immagine non riuscita')), type, q));
  }
  function scaleDims(w, h, maxPx) {
    const s = Math.min(1, maxPx / Math.max(w, h));
    return [Math.max(1, Math.round(w * s)), Math.max(1, Math.round(h * s))];
  }
  function drawScaled(source, w, h, maxPx, whiteBg) {
    const [nw, nh] = scaleDims(w, h, maxPx);
    const c = document.createElement('canvas');
    c.width = nw; c.height = nh;
    const ctx = c.getContext('2d');
    if (whiteBg) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, nw, nh); }
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(source, 0, 0, nw, nh);
    return c;
  }
  function hasAlpha(canvas) {
    const ctx = canvas.getContext('2d');
    const { width: w, height: h } = canvas;
    const step = Math.max(1, Math.floor(Math.sqrt(w * h / 250000))); // campiona ~250k pixel
    for (let y = 0; y < h; y += step) {
      const row = ctx.getImageData(0, y, w, 1).data;
      for (let x = 3; x < row.length; x += 4 * step) if (row[x] < 250) return true;
    }
    return false;
  }

  // --------------------------------------------------------------- immagini
  async function compressImage(blob, name, p) {
    const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' });
    let c = drawScaled(bmp, bmp.width, bmp.height, p.maxPx, false);
    const e = ext(name);
    let outBlob, outName = name;
    if (e !== 'jpg' && e !== 'jpeg' && hasAlpha(c)) {
      outBlob = await canvasToBlob(c, 'image/png'); // trasparenza: resta PNG (solo ridimensionato)
    } else {
      if (e !== 'jpg' && e !== 'jpeg') { c = drawScaled(bmp, bmp.width, bmp.height, p.maxPx, true); outName = name.replace(/\.[^.]+$/, '') + '.jpg'; }
      outBlob = await canvasToBlob(c, 'image/jpeg', p.q);
    }
    bmp.close && bmp.close();
    return { blob: outBlob, name: outName };
  }

  // --------------------------------------------------------------- PDF: ricompressione immagini interne
  async function inflate(bytes) {
    const ds = new DecompressionStream('deflate');
    const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
    return new Uint8Array(await out.arrayBuffer());
  }
  function unPredictPng(data, colors, columns) {
    const bpp = colors, rowLen = colors * columns;
    const rows = Math.floor(data.length / (rowLen + 1));
    const out = new Uint8Array(rows * rowLen);
    for (let r = 0; r < rows; r++) {
      const ft = data[r * (rowLen + 1)];
      const src = r * (rowLen + 1) + 1, dst = r * rowLen, prev = dst - rowLen;
      for (let i = 0; i < rowLen; i++) {
        const raw = data[src + i];
        const a = i >= bpp ? out[dst + i - bpp] : 0;
        const b = r > 0 ? out[prev + i] : 0;
        const c = r > 0 && i >= bpp ? out[prev + i - bpp] : 0;
        let v;
        switch (ft) {
          case 0: v = raw; break;
          case 1: v = raw + a; break;
          case 2: v = raw + b; break;
          case 3: v = raw + ((a + b) >> 1); break;
          case 4: { const pp = a + b - c, pa = Math.abs(pp - a), pb = Math.abs(pp - b), pc = Math.abs(pp - c); v = raw + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c); break; }
          default: throw new Error('predictor');
        }
        out[dst + i] = v & 255;
      }
    }
    return out;
  }
  function colorComponents(ctx, cs) {
    cs = cs instanceof PDFRef ? ctx.lookup(cs) : cs;
    if (cs === PDFName.of('DeviceRGB') || cs === PDFName.of('CalRGB')) return 3;
    if (cs === PDFName.of('DeviceGray') || cs === PDFName.of('CalGray')) return 1;
    if (cs instanceof PDFArray && cs.size() >= 2) {
      const kind = cs.lookup(0);
      if (kind === PDFName.of('CalRGB')) return 3;
      if (kind === PDFName.of('CalGray')) return 1;
      if (kind === PDFName.of('ICCBased')) {
        const icc = cs.lookup(1);
        const n = icc && icc.dict ? icc.dict.lookup(PDFName.of('N')) : null;
        const nn = n ? n.asNumber() : 0;
        return nn === 3 || nn === 1 ? nn : 0;
      }
    }
    return 0; // CMYK, Indexed, Lab... non toccati
  }
  function filtersOf(dict) {
    const f = dict.lookup(PDFName.of('Filter'));
    if (!f) return [];
    if (f instanceof PDFArray) return f.asArray().map(x => x.toString());
    return [f.toString()];
  }

  async function recompressPdfImages(doc, p, onStep) {
    const ctx = doc.context;
    const N = n => PDFName.of(n);
    const all = ctx.enumerateIndirectObjects();
    // immagini usate come maschere (SMask/Mask): non vanno convertite
    const masks = new Set();
    for (const [, obj] of all) {
      if (obj instanceof PDFRawStream) {
        for (const k of ['SMask', 'Mask']) { const m = obj.dict.get(N(k)); if (m instanceof PDFRef) masks.add(m.toString()); }
      }
    }
    const imgs = all.filter(([ref, obj]) => obj instanceof PDFRawStream && obj.dict.get(N('Subtype')) === N('Image') && !masks.has(ref.toString()));
    let done = 0, saved = 0;
    for (const [ref, obj] of imgs) {
      done++;
      onStep && onStep(done, imgs.length);
      try {
        const d = obj.dict;
        if (obj.contents.length < 30 * 1024) continue;
        if (d.lookup(N('ImageMask')) || d.get(N('Mask')) instanceof PDFArray || d.lookup(N('Decode'))) continue;
        const w = d.lookup(N('Width')).asNumber(), h = d.lookup(N('Height')).asNumber();
        const bpc = d.lookup(N('BitsPerComponent'));
        const comps = colorComponents(ctx, d.get(N('ColorSpace')));
        if (!comps) continue;
        const filters = filtersOf(d);
        let source;
        if (filters.length === 1 && filters[0] === '/DCTDecode') {
          source = await createImageBitmap(new Blob([obj.contents], { type: 'image/jpeg' }));
        } else if (filters.length === 1 && filters[0] === '/FlateDecode' && bpc && bpc.asNumber() === 8) {
          if (w * h < 200000) continue; // grafica piccola: meglio lasciarla nitida
          let px = await inflate(obj.contents);
          const parms = d.lookup(N('DecodeParms'));
          const pred = parms instanceof PDFDict && parms.lookup(N('Predictor')) ? parms.lookup(N('Predictor')).asNumber() : 1;
          if (pred >= 10) px = unPredictPng(px, comps, w);
          else if (pred !== 1) continue;
          if (px.length < w * h * comps) continue;
          const rgba = new ImageData(w, h);
          for (let i = 0, j = 0; i < w * h; i++, j += comps) {
            const o = i * 4;
            if (comps === 3) { rgba.data[o] = px[j]; rgba.data[o + 1] = px[j + 1]; rgba.data[o + 2] = px[j + 2]; }
            else rgba.data[o] = rgba.data[o + 1] = rgba.data[o + 2] = px[j];
            rgba.data[o + 3] = 255;
          }
          source = await createImageBitmap(rgba);
        } else continue;

        const c = drawScaled(source, w, h, p.pdfMaxPx, true);
        source.close && source.close();
        const jpg = new Uint8Array(await (await canvasToBlob(c, 'image/jpeg', p.pdfQ)).arrayBuffer());
        if (jpg.length > obj.contents.length * 0.9) continue;

        const nd = d.clone(ctx);
        nd.set(N('Filter'), N('DCTDecode'));
        nd.delete(N('DecodeParms'));
        nd.set(N('Width'), PDFNumber.of(c.width));
        nd.set(N('Height'), PDFNumber.of(c.height));
        nd.set(N('ColorSpace'), N('DeviceRGB'));
        nd.set(N('BitsPerComponent'), PDFNumber.of(8));
        ctx.assign(ref, PDFRawStream.of(nd, jpg));
        saved += obj.contents.length - jpg.length;
      } catch (e) {
        console.warn('Immagine PDF saltata', e);
      }
    }
    return { images: imgs.length, saved };
  }

  async function compressPdf(blob, name, p, opts, onProgress) {
    const bytes = new Uint8Array(await blob.arrayBuffer());
    if (opts.pdfRaster) return rasterizePdf(bytes, name, p, onProgress);
    const doc = await PDFDocument.load(bytes, { ignoreEncryption: false, updateMetadata: false });
    await recompressPdfImages(doc, p, (i, n) => onProgress && onProgress(`immagine ${i} di ${n}`));
    const out = await doc.save({ useObjectStreams: true });
    return { blob: new Blob([out], { type: 'application/pdf' }), name };
  }

  // compressione forte: ogni pagina diventa un'immagine JPEG
  let pdfjsPromise = null;
  function loadPdfJs() {
    if (!pdfjsPromise) {
      pdfjsPromise = import(LIB_BASE + 'pdf.min.mjs').then(m => {
        m.GlobalWorkerOptions.workerSrc = LIB_BASE + 'pdf.worker.min.mjs';
        return m;
      });
    }
    return pdfjsPromise;
  }
  async function rasterizePdf(bytes, name, p, onProgress) {
    const pdfjs = await loadPdfJs();
    const src = await pdfjs.getDocument({ data: bytes.slice() }).promise;
    const out = await PDFDocument.create();
    for (let i = 1; i <= src.numPages; i++) {
      onProgress && onProgress(`pagina ${i} di ${src.numPages}`);
      const page = await src.getPage(i);
      const vp1 = page.getViewport({ scale: 1 });
      const vp = page.getViewport({ scale: p.dpi / 72 });
      const c = document.createElement('canvas');
      c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
      const cx = c.getContext('2d');
      cx.fillStyle = '#fff'; cx.fillRect(0, 0, c.width, c.height);
      await page.render({ canvasContext: cx, viewport: vp }).promise;
      const jpg = await out.embedJpg(new Uint8Array(await (await canvasToBlob(c, 'image/jpeg', p.pdfQ)).arrayBuffer()));
      const pg = out.addPage([vp1.width, vp1.height]);
      pg.drawImage(jpg, { x: 0, y: 0, width: vp1.width, height: vp1.height });
      page.cleanup();
    }
    await src.destroy();
    return { blob: new Blob([await out.save({ useObjectStreams: true })], { type: 'application/pdf' }), name };
  }

  // --------------------------------------------------------------- Office (docx/pptx/xlsx/odt...)
  async function compressOffice(blob, name, p, onProgress) {
    const zip = await global.JSZip.loadAsync(blob);
    const media = Object.keys(zip.files).filter(f => /^(word|ppt|xl)\/media\/|^Pictures\//.test(f) && /\.(jpe?g|png)$/i.test(f));
    let i = 0;
    for (const path of media) {
      onProgress && onProgress(`immagine ${++i} di ${media.length}`);
      try {
        const data = await zip.file(path).async('blob');
        if (data.size < 50 * 1024) continue;
        const bmp = await createImageBitmap(data);
        const isJpg = /\.jpe?g$/i.test(path);
        if (!isJpg && Math.max(bmp.width, bmp.height) <= p.maxPx) { bmp.close(); continue; } // PNG piccola: lasciala
        const c = drawScaled(bmp, bmp.width, bmp.height, p.maxPx, false);
        bmp.close();
        const nb = isJpg ? await canvasToBlob(c, 'image/jpeg', p.q) : await canvasToBlob(c, 'image/png');
        if (nb.size < data.size * 0.9) zip.file(path, nb);
      } catch (e) { console.warn('Immagine Office saltata', path, e); }
    }
    if (zip.file('mimetype')) zip.file('mimetype', await zip.file('mimetype').async('string'), { compression: 'STORE' }); // ODF
    const out = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 9 }, mimeType: blob.type || 'application/octet-stream' });
    return { blob: out, name };
  }

  // --------------------------------------------------------------- altri file: ZIP
  async function zipFile(blob, name) {
    const zip = new global.JSZip();
    zip.file(name, blob, { date: blob.lastModified ? new Date(blob.lastModified) : new Date() });
    const out = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 9 }, mimeType: 'application/zip' });
    return { blob: out, name: name + '.zip' };
  }

  // --------------------------------------------------------------- funzione principale
  /** Restituisce {blob, name, original, method, note} - usa il file originale se la compressione non conviene. */
  async function optimizeFile(file, presetKey, opts, onProgress) {
    const p = PRESETS[presetKey];
    const kind = classify(file.name);
    const keep = note => ({ blob: file, name: file.name, original: file.size, method: 'nessuna', note });
    if (!p) return keep('Compressione disattivata');
    let r, method;
    try {
      switch (kind) {
        case 'image': method = 'Immagine ridimensionata e ricompressa'; r = await compressImage(file, file.name, p); break;
        case 'pdf': method = opts.pdfRaster ? 'PDF convertito in immagini' : 'Immagini interne del PDF ricompresse'; r = await compressPdf(file, file.name, p, opts, onProgress); break;
        case 'office': method = 'Immagini interne del documento ricompresse'; r = await compressOffice(file, file.name, p, onProgress); break;
        case 'compressed': return keep('Formato già compresso: non si può ridurre ancora qui');
        default: method = 'Compresso in ZIP'; r = await zipFile(file, file.name); break;
      }
    } catch (e) {
      const msg = /encrypt/i.test(e.message) ? 'PDF protetto da password: non modificabile' : 'Non ottimizzabile (' + e.message + ')';
      return keep(msg);
    }
    if (r.blob.size >= file.size * 0.95) return keep('Già ottimizzato: la compressione non riduce il file');
    return { blob: r.blob, name: r.name, original: file.size, method, note: '' };
  }

  // --------------------------------------------------------------- divisione PDF
  async function buildPart(src, from, to) {
    const d = await PDFDocument.create();
    const pages = await d.copyPages(src, Array.from({ length: to - from }, (_, i) => from + i));
    pages.forEach(pg => d.addPage(pg));
    return d.save({ useObjectStreams: true });
  }
  /** mode: 'pages' (ogni n pagine) o 'size' (parti <= maxBytes). Restituisce [{blob, name, pages:[da,a]}] */
  async function splitPdf(blob, name, { mode, pagesPerPart, maxBytes }, onProgress) {
    const src = await PDFDocument.load(new Uint8Array(await blob.arrayBuffer()));
    const n = src.getPageCount();
    const ranges = [];
    if (mode === 'pages') {
      for (let s = 0; s < n; s += pagesPerPart) ranges.push([s, Math.min(n, s + pagesPerPart)]);
    } else {
      let s = 0;
      while (s < n) {
        onProgress && onProgress(`calcolo parti: pagina ${s + 1} di ${n}`);
        // ricerca esponenziale + binaria del numero massimo di pagine che sta nel limite
        let good = 1, bad = null, step = Math.max(1, Math.round(n * maxBytes / blob.size)) || 1;
        let tryN = Math.min(n - s, step);
        const cache = {};
        const fits = async k => { const b = await buildPart(src, s, s + k); cache[k] = b; return b.length <= maxBytes; };
        if (tryN > 1 && await fits(tryN)) {
          good = tryN;
          while (good < n - s) { const t = Math.min(n - s, good * 2); if (await fits(t)) good = t; else { bad = t; break; } }
        } else bad = tryN > 1 ? tryN : null;
        if (bad !== null) {
          while (bad - good > 1) { const mid = (good + bad) >> 1; if (await fits(mid)) good = mid; else bad = mid; }
        }
        ranges.push([s, s + good]);
        s += good;
      }
    }
    const base = name.replace(/\.pdf$/i, '');
    const total = ranges.length;
    const parts = [];
    for (let i = 0; i < total; i++) {
      const [a, b] = ranges[i];
      onProgress && onProgress(`creo parte ${i + 1} di ${total}`);
      const bytes = await buildPart(src, a, b);
      parts.push({ blob: new Blob([bytes], { type: 'application/pdf' }), name: `${base} - parte ${i + 1} di ${total} (pag ${a + 1}-${b}).pdf`, pages: [a + 1, b] });
    }
    return parts;
  }
  async function pdfPageCount(blob) {
    try { return (await PDFDocument.load(new Uint8Array(await blob.arrayBuffer()))).getPageCount(); } catch { return 0; }
  }

  // --------------------------------------------------------------- suddivisione in mail
  /** Raggruppa gli allegati (in ordine) in mail che non superano maxBytes. */
  function planMails(items, maxBytes) {
    const groups = [];
    let cur = null;
    for (const it of items) {
      if (!cur || cur.size + it.blob.size > maxBytes) { cur = { items: [], size: 0 }; groups.push(cur); }
      cur.items.push(it); cur.size += it.blob.size;
    }
    return groups;
  }

  function fmtSize(n) {
    const u = ['B', 'KB', 'MB', 'GB']; let i = 0;
    while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; }
    return (i === 0 ? n : n.toFixed(n < 10 ? 2 : 1)).toString().replace('.', ',') + ' ' + u[i];
  }

  global.AFG = { PRESETS, classify, optimizeFile, splitPdf, pdfPageCount, planMails, fmtSize };
})(window);
