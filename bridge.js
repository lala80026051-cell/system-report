/*
 * Phone / website version only. Loaded before app.js.
 * Starts the on-device engine (core-worker.js) and answers app.js's api() calls through it,
 * so the same screens work without the PC server. Also saves / shares exported files:
 *   - Android app (Capacitor): saved to Documents/System Report, then the share sheet opens
 *   - iPhone / browsers: the system share sheet ("Save to Files", Excel, Telegram…) or a download
 */
'use strict';
(function () {
  const worker = new Worker('core-worker.js');
  const pending = new Map();
  let nextId = 1;

  const nativeApp = () => !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());

  // ---- Text recognition (OCR) for pictures, requested by the engine.
  let ocrPromise = null;
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src; s.onload = resolve;
      s.onerror = () => reject(new Error('The text recognition files are missing from the app.'));
      document.head.appendChild(s);
    });
  }
  function ocrEngine() {
    if (!ocrPromise) {
      ocrPromise = (async () => {
        if (!window.Tesseract) await loadScript('ocr/tesseract.min.js');
        const abs = (p) => new URL(p, location.href).href;
        const w = await window.Tesseract.createWorker('eng', 1, {
          workerPath: abs('ocr/worker.min.js'), corePath: abs('ocr/core/'), langPath: abs('ocr/lang'),
          // The Android packager stores the language file unzipped (eng.traineddata), the website zipped.
          gzip: !nativeApp(), workerBlobURL: false,
        });
        await w.setParameters({ preserve_interword_spaces: '1', tessedit_pageseg_mode: '6' });
        return w;
      })().catch((e) => {
        ocrPromise = null;
        throw new Error(`Text recognition could not start on this device (${(e && e.message) || e || 'unknown error'}).`);
      });
    }
    return ocrPromise;
  }
  async function runOcr({ id, image }) {
    try {
      const w = await ocrEngine();
      const { data } = await w.recognize(new Blob([image]), {}, { blocks: true, text: false });
      // Only what reader.js needs: words with their position and confidence.
      const blocks = (data.blocks || []).map((b) => ({ paragraphs: (b.paragraphs || []).map((p) => ({ lines: (p.lines || []).map((l) => ({
        words: (l.words || []).map((wd) => ({ text: wd.text, confidence: wd.confidence, bbox: { x0: wd.bbox.x0, y0: wd.bbox.y0, x1: wd.bbox.x1, y1: wd.bbox.y1 } })),
      })) })) }));
      worker.postMessage({ ocrReply: { id, data: { blocks } } });
    } catch (e) {
      worker.postMessage({ ocrReply: { id, error: (e && e.message) || String(e) } });
    }
  }

  worker.onmessage = (ev) => {
    if (ev.data && ev.data.ocrRequest) { runOcr(ev.data.ocrRequest); return; }
    const { id, res } = ev.data;
    const p = pending.get(id);
    if (p) { pending.delete(id); p.resolve(res); }
  };
  worker.onerror = (ev) => {
    const msg = `The app engine stopped (${ev.message || 'unknown error'}). Close the app and open it again.`;
    for (const p of pending.values()) p.reject(new Error(msg));
    pending.clear();
  };

  /** Send a request to the worker. File bodies are transferred, not copied (saves memory). */
  async function call(method, url, opts) {
    let raw = null;
    if (opts.raw) raw = await opts.raw.arrayBuffer();
    else if (opts.body) raw = new TextEncoder().encode(JSON.stringify(opts.body)).buffer;
    const id = nextId++;
    return new Promise((resolve, reject) => {
      pending.set(id, { resolve, reject });
      worker.postMessage({ id, req: { method, url, raw } }, raw ? [raw] : []);
    });
  }

  const isNative = () => !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());

  function toBase64(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  }

  /** Give an exported file to the user. Returns a short message for a toast. */
  async function deliver(file) {
    const bytes = file.bytes instanceof Uint8Array ? file.bytes : new Uint8Array(file.bytes);
    if (isNative()) {
      const { Filesystem, Share } = window.Capacitor.Plugins;
      const data = toBase64(bytes);
      let uri, inDocuments = true;
      try {
        uri = (await Filesystem.writeFile({ path: `System Report/${file.name}`, data, directory: 'DOCUMENTS', recursive: true })).uri;
      } catch {
        inDocuments = false;      // some Android versions do not allow it: share from the app's own folder
        uri = (await Filesystem.writeFile({ path: file.name, data, directory: 'CACHE', recursive: true })).uri;
      }
      try { await Share.share({ title: file.name, files: [uri], dialogTitle: 'Open or send the report' }); } catch { /* user closed the share sheet */ }
      return inDocuments ? `Saved: Documents/System Report/${file.name}` : 'Report ready: choose where to save or send it.';
    }
    const blob = new Blob([bytes], { type: file.mime || 'application/octet-stream' });
    const f = new File([blob], file.name, { type: blob.type });
    const touch = matchMedia('(pointer: coarse)').matches;
    if (touch && navigator.canShare && navigator.canShare({ files: [f] })) {
      try { await navigator.share({ files: [f], title: file.name }); return ''; } catch (e) { if (e && e.name === 'AbortError') return ''; }
    }
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = file.name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
    return `Downloaded ${file.name}`;
  }

  window.SRLocal = {
    async api(path, opts = {}) {
      const res = await call(opts.method || 'GET', path, opts);
      if (res.status >= 400) {
        const err = new Error((res.body && res.body.error) || `Request failed (${res.status}).`);
        err.fields = res.body && res.body.fields;
        err.status = res.status;
        throw err;
      }
      if (res.file) {
        const msg = await deliver(res.file);
        if (msg && typeof toast === 'function') toast(msg, 'success', 6000);
      }
      return res.body;
    },
  };

  // Website version (e.g. iPhone "Add to Home Screen"): keep working offline.
  if (!isNative() && 'serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
}());
