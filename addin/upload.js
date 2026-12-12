/* Allega File Grandi - pannello Outlook */
(function () {
  'use strict';
  const SERVER = window.location.origin;
  const PARALLEL = 3;
  const MAX_RETRIES = 8;

  const $ = id => document.getElementById(id);
  let files = [];
  let inOutlook = false;
  let cancelled = false;
  let activeXhrs = new Set();

  // ------------------------------------------------------------ impostazioni
  function getSetting(k) {
    try { if (inOutlook) { const v = Office.context.roamingSettings.get(k); if (v != null) return v; } } catch (e) {}
    return localStorage.getItem('afg_' + k) || '';
  }
  function setSetting(k, v) {
    localStorage.setItem('afg_' + k, v);
    try { if (inOutlook) Office.context.roamingSettings.set(k, v); } catch (e) {}
  }
  function saveSettingsAsync() {
    return new Promise(res => {
      try { if (inOutlook) return Office.context.roamingSettings.saveAsync(() => res()); } catch (e) {}
      res();
    });
  }

  // ------------------------------------------------------------ utilità
  function fmtSize(n) {
    const u = ['B', 'KB', 'MB', 'GB', 'TB']; let i = 0;
    while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; }
    return (i === 0 ? n : n.toFixed(n < 10 ? 2 : 1)).toString().replace('.', ',') + ' ' + u[i];
  }
  function fmtTime(s) {
    if (!isFinite(s) || s < 0) return '…';
    s = Math.round(s);
    if (s < 60) return s + ' s';
    if (s < 3600) return Math.floor(s / 60) + ' min ' + (s % 60) + ' s';
    return Math.floor(s / 3600) + ' h ' + Math.floor((s % 3600) / 60) + ' min';
  }
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  function showError(msg) { const e = $('error'); e.textContent = msg; e.classList.toggle('hidden', !msg); }

  async function api(method, path, body) {
    const res = await fetch(SERVER + path, {
      method,
      headers: { 'Content-Type': 'application/json', 'X-Api-Key': getSetting('apiKey') },
      body: body ? JSON.stringify(body) : undefined,
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) { const e = new Error(data.error || ('Errore HTTP ' + res.status)); e.status = res.status; throw e; }
    return data;
  }

  function putChunk(url, blob, onProgress) {
    return new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest();
      activeXhrs.add(xhr);
      xhr.open('PUT', SERVER + url);
      xhr.setRequestHeader('X-Api-Key', getSetting('apiKey'));
      xhr.setRequestHeader('Content-Type', 'application/octet-stream');
      xhr.upload.onprogress = e => onProgress(e.loaded);
      xhr.onload = () => {
        activeXhrs.delete(xhr);
        if (xhr.status >= 200 && xhr.status < 300) resolve();
        else { let m = 'Errore ' + xhr.status; try { m = JSON.parse(xhr.responseText).error || m; } catch (e) {} const err = new Error(m); err.status = xhr.status; reject(err); }
      };
      xhr.onerror = () => { activeXhrs.delete(xhr); reject(new Error('Errore di rete')); };
      xhr.onabort = () => { activeXhrs.delete(xhr); reject(new Error('Annullato')); };
      xhr.send(blob);
    });
  }

  // ------------------------------------------------------------ lista file
  function renderFiles() {
    const ul = $('fileList');
    ul.innerHTML = files.map((f, i) => `<li><span class="n">${esc(f.name)}</span><span class="s">${fmtSize(f.size)}</span>
      <button class="link rm" data-i="${i}" title="Rimuovi">✕</button></li>`).join('');
    if (files.length > 1) ul.innerHTML += `<li class="tot"><span class="n">Totale</span><span class="s">${fmtSize(files.reduce((a, f) => a + f.size, 0))}</span></li>`;
    $('btnUpload').disabled = files.length === 0;
  }
  function addFiles(list) {
    for (const f of list) if (!files.some(x => x.name === f.name && x.size === f.size && x.lastModified === f.lastModified)) files.push(f);
    $('result').classList.add('hidden');
    showError('');
    renderFiles();
  }
  const resumeKey = () => 'afg_resume_' + files.map(f => f.name + '|' + f.size + '|' + f.lastModified).join('//');

  // ------------------------------------------------------------ upload
  async function upload() {
    showError('');
    if (!getSetting('apiKey')) { $('settings').classList.remove('hidden'); showError('Inserisci prima la chiave di accesso nelle impostazioni.'); return; }
    cancelled = false;
    setBusy(true);
    try {
      // 1. crea (o riprende) il trasferimento
      let transfer = null;
      const savedId = localStorage.getItem(resumeKey());
      if (savedId) {
        try {
          const st = await api('GET', '/api/transfers/' + savedId);
          if (!st.completed) transfer = st;
        } catch (e) { /* scaduto o inesistente: ne creo uno nuovo */ }
      }
      if (!transfer) {
        const created = await api('POST', '/api/transfers', {
          files: files.map(f => ({ name: f.name, size: f.size, type: f.type })),
          expiresDays: parseInt($('expiry').value, 10),
          password: $('password').value || undefined,
          message: $('message').value || undefined,
          sender: getSetting('senderName') || senderFromOutlook() || undefined,
        });
        transfer = { id: created.id, chunkSize: created.chunkSize, files: created.files.map(f => ({ ...f, received: [] })) };
        localStorage.setItem(resumeKey(), created.id);
      }

      // 2. elenco blocchi mancanti
      const cs = transfer.chunkSize;
      const total = files.reduce((a, f) => a + f.size, 0);
      let done = 0;
      const jobs = [];
      transfer.files.forEach((tf, i) => {
        const file = files[i];
        const n = Math.max(1, Math.ceil(tf.size / cs));
        const got = new Set(tf.received || []);
        if (tf.size === 0) return;
        for (let c = 0; c < n; c++) {
          const len = Math.min(cs, tf.size - c * cs);
          if (got.has(c)) done += len; else jobs.push({ file, fid: tf.fid, idx: c, start: c * cs, len });
        }
      });
      if (done > 0) progressText(`Riprendo il caricamento interrotto (${fmtSize(done)} già sul server)…`);

      // 3. caricamento parallelo con tentativi
      const inflight = new Map();
      const t0 = Date.now(); const done0 = done;
      const tick = () => {
        const cur = done + [...inflight.values()].reduce((a, b) => a + b, 0);
        const pct = total ? cur / total * 100 : 100;
        $('bar').style.width = pct.toFixed(1) + '%';
        const speed = (cur - done0) / Math.max(0.5, (Date.now() - t0) / 1000);
        progressText(`${pct.toFixed(1).replace('.', ',')}% · ${fmtSize(cur)} di ${fmtSize(total)} · ${fmtSize(speed)}/s · mancano ${fmtTime((total - cur) / speed)}`);
      };
      let next = 0;
      async function worker() {
        while (next < jobs.length) {
          if (cancelled) throw new Error('Annullato');
          const j = jobs[next++];
          for (let attempt = 0; ; attempt++) {
            try {
              await putChunk(`/api/transfers/${transfer.id}/files/${j.fid}/chunks/${j.idx}`, j.file.slice(j.start, j.start + j.len), loaded => { inflight.set(j, loaded); tick(); });
              inflight.delete(j); done += j.len; tick();
              break;
            } catch (e) {
              inflight.delete(j);
              if (cancelled) throw new Error('Annullato');
              if ((e.status && e.status < 500 && e.status !== 408 && e.status !== 429) || attempt >= MAX_RETRIES) throw e;
              progressText(`Connessione instabile, nuovo tentativo (${attempt + 1}/${MAX_RETRIES})…`);
              await sleep(Math.min(30000, 1000 * 2 ** attempt));
            }
          }
        }
      }
      await Promise.all(Array.from({ length: PARALLEL }, worker));

      // 4. conclusione
      const fin = await api('POST', `/api/transfers/${transfer.id}/complete`);
      localStorage.removeItem(resumeKey());
      $('bar').style.width = '100%';
      await insertLink(fin);
    } catch (e) {
      if (e.message === 'Annullato') { showError('Caricamento annullato. Riselezionando gli stessi file riprenderà da dove si era fermato.'); }
      else showError('Errore: ' + e.message + (e.status === 401 ? ' (controlla la chiave nelle impostazioni)' : '. Puoi riprovare: il caricamento riprenderà da dove si era fermato.'));
    } finally {
      setBusy(false);
    }
  }

  function senderFromOutlook() {
    try { return Office.context.mailbox.userProfile.displayName; } catch (e) { return ''; }
  }
  function setBusy(b) {
    $('btnUpload').disabled = b || files.length === 0;
    $('drop').classList.toggle('disabled', b);
    $('progressBox').classList.toggle('hidden', !b);
    if (b) { $('bar').style.width = '0%'; progressText('Preparazione…'); }
  }
  const progressText = t => { $('progressText').textContent = t; };

  // ------------------------------------------------------------ inserimento link
  function linkHtml(fin) {
    const exp = new Date(fin.expiresAt).toLocaleDateString('it-IT', { day: 'numeric', month: 'long', year: 'numeric' });
    const list = fin.files.slice(0, 10).map(f => `<li style="margin:2px 0">${esc(f.name)} <span style="color:#777">(${fmtSize(f.size)})</span></li>`).join('')
      + (fin.files.length > 10 ? `<li>… e altri ${fin.files.length - 10} file</li>` : '');
    const pw = $('password').value ? '<div style="color:#555;font-size:12px;margin-top:6px">🔒 Protetto da password (te la comunico a parte).</div>' : '';
    return `<table cellpadding="0" cellspacing="0" style="border:1px solid #d6e2f0;border-radius:8px;background:#f5f9fe;margin:8px 0;font-family:Segoe UI,Arial,sans-serif;font-size:14px">
<tr><td style="padding:14px 18px">
<div style="font-weight:bold;color:#1f4e79;margin-bottom:6px">📎 ${fin.files.length === 1 ? 'File allegato tramite link' : fin.files.length + ' file allegati tramite link'} · ${fmtSize(fin.totalSize)}</div>
<ul style="margin:4px 0 10px 18px;padding:0">${list}</ul>
<a href="${esc(fin.url)}" style="display:inline-block;background:#1f6fd1;color:#ffffff;text-decoration:none;padding:8px 16px;border-radius:6px;font-weight:bold">Scarica</a>
<div style="color:#555;font-size:12px;margin-top:8px">Disponibile fino al ${exp} · <a href="${esc(fin.url)}">${esc(fin.url)}</a></div>${pw}
</td></tr></table><br>`;
  }
  function linkText(fin) {
    const exp = new Date(fin.expiresAt).toLocaleDateString('it-IT');
    return `\n📎 ${fin.files.map(f => f.name).join(', ')} (${fmtSize(fin.totalSize)})\nScarica: ${fin.url}\nDisponibile fino al ${exp}\n`;
  }
  function officeCall(fn) { return new Promise((res, rej) => fn(r => r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(r.error))); }

  async function insertLink(fin) {
    const box = $('result');
    box.classList.remove('hidden');
    if (inOutlook && Office.context.mailbox && Office.context.mailbox.item) {
      const body = Office.context.mailbox.item.body;
      try {
        const type = await officeCall(cb => body.getTypeAsync(cb));
        const html = type === Office.CoercionType.Html;
        const data = html ? linkHtml(fin) : linkText(fin);
        const opts = { coercionType: html ? Office.CoercionType.Html : Office.CoercionType.Text };
        try { await officeCall(cb => body.setSelectedDataAsync(data, opts, cb)); }
        catch (e) { await officeCall(cb => body.prependAsync(data, opts, cb)); }
        box.innerHTML = `✅ Fatto! Il link è stato inserito nel messaggio.<br><a href="${esc(fin.url)}" target="_blank">${esc(fin.url)}</a>`;
        files = []; renderFiles();
        return;
      } catch (e) {
        box.innerHTML = `Caricato, ma non riesco a inserire il link nel messaggio (${esc(e.message || e)}). Copialo da qui:`;
      }
    } else {
      box.innerHTML = '✅ Caricato! Ecco il link da condividere:';
    }
    box.innerHTML += `<div class="copy"><input id="linkOut" readonly value="${esc(fin.url)}"><button id="btnCopy">Copia</button></div>`;
    $('btnCopy').onclick = () => { $('linkOut').select(); navigator.clipboard ? navigator.clipboard.writeText(fin.url) : document.execCommand('copy'); $('btnCopy').textContent = 'Copiato'; };
    files = []; renderFiles();
  }

  // ------------------------------------------------------------ avvio
  function init() {
    $('serverUrl').textContent = SERVER;
    $('apiKey').value = getSetting('apiKey');
    $('senderName').value = getSetting('senderName') || senderFromOutlook();
    if (!getSetting('apiKey')) $('settings').classList.remove('hidden');

    $('btnSettings').onclick = () => $('settings').classList.toggle('hidden');
    $('btnSaveSettings').onclick = async () => {
      setSetting('apiKey', $('apiKey').value.trim());
      setSetting('senderName', $('senderName').value.trim());
      await saveSettingsAsync();
      $('settings').classList.add('hidden');
      showError('');
    };
    const drop = $('drop');
    drop.onclick = () => { if (!drop.classList.contains('disabled')) $('fileInput').click(); };
    drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') drop.click(); };
    $('fileInput').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
    ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => { if (!drop.classList.contains('disabled')) addFiles(e.dataTransfer.files); });
    $('fileList').onclick = e => { const b = e.target.closest('.rm'); if (b) { files.splice(+b.dataset.i, 1); renderFiles(); } };
    $('btnUpload').onclick = upload;
    $('btnCancel').onclick = () => { cancelled = true; activeXhrs.forEach(x => x.abort()); };
    window.addEventListener('beforeunload', e => { if (activeXhrs.size) { e.preventDefault(); e.returnValue = ''; } });
  }

  if (window.Office && Office.onReady) {
    Office.onReady(info => { inOutlook = info && info.host === Office.HostType.Outlook; init(); });
  } else {
    document.addEventListener('DOMContentLoaded', init);
  }
})();
