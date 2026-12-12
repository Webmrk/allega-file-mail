/* Allega File Grandi - pannello Outlook: ottimizza, dividi, allega su una o più mail */
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  const { fmtSize } = AFG;
  let files = [];
  let inOutlook = false;
  let lastPlan = null;

  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const showError = msg => { $('error').textContent = msg || ''; $('error').classList.toggle('hidden', !msg); };
  const progress = (pct, text) => { $('progressBox').classList.remove('hidden'); if (pct != null) $('bar').style.width = pct + '%'; $('progressText').textContent = text; };
  const canAttach = () => inOutlook && Office.context.requirements.isSetSupported('Mailbox', '1.8') && Office.context.mailbox.item && Office.context.mailbox.item.addFileAttachmentFromBase64Async;

  // ------------------------------------------------------------ IndexedDB (coda delle parti da inviare)
  function db() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('allega-file-grandi', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('jobs');
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  }
  async function idb(mode, fn) {
    const d = await db();
    return new Promise((res, rej) => {
      const tx = d.transaction('jobs', mode);
      const req = fn(tx.objectStore('jobs'));
      tx.oncomplete = () => res(req && req.result);
      tx.onerror = () => rej(tx.error);
    });
  }
  const getJob = () => idb('readonly', s => s.get('current'));
  const putJob = job => idb('readwrite', s => s.put(job, 'current'));
  const delJob = () => idb('readwrite', s => s.delete('current'));

  // ------------------------------------------------------------ Office helper
  const call = fn => new Promise((res, rej) => fn(r => r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error && r.error.message || 'Errore Outlook'))));
  function blobToBase64(blob) {
    return new Promise((res, rej) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result).split(',')[1]); fr.onerror = () => rej(fr.error); fr.readAsDataURL(blob); });
  }
  async function attachItems(items) {
    const item = Office.context.mailbox.item;
    for (let i = 0; i < items.length; i++) {
      progress(Math.round(i / items.length * 100), `Allego ${items[i].name}…`);
      const b64 = await blobToBase64(items[i].blob);
      await call(cb => item.addFileAttachmentFromBase64Async(b64, items[i].name, { isInline: false }, cb));
    }
    progress(100, 'Allegati inseriti.');
  }
  const stripPart = s => (s || '').replace(/\s*\(parte \d+\/\d+\)\s*$/i, '');
  async function readRecipients(field) {
    try { return (await call(cb => Office.context.mailbox.item[field].getAsync(cb))).map(r => ({ displayName: r.displayName, emailAddress: r.emailAddress })); } catch { return []; }
  }
  function partNoteHtml(k, n, group) {
    return `<p style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1f4e79;background:#f5f9fe;border:1px solid #d6e2f0;border-radius:6px;padding:8px 12px">📎 <b>Parte ${k} di ${n}</b>: in questa mail ${group.items.length === 1 ? 'trovi' : 'trovi i file'} ${group.items.map(i => esc(i.name)).join(', ')}. Gli altri allegati arrivano in mail separate.</p>`;
  }
  async function prepareMailPart(job, k) {
    const item = Office.context.mailbox.item;
    const group = job.groups[k - 1];
    const n = job.groups.length;
    await call(cb => item.subject.setAsync(`${job.subject} (parte ${k}/${n})`, cb));
    if (k > 1) {
      const to = await readRecipients('to');
      if (!to.length && job.to.length) await call(cb => item.to.setAsync(job.to, cb));
      const cc = await readRecipients('cc');
      if (!cc.length && job.cc.length) await call(cb => item.cc.setAsync(job.cc, cb));
    }
    try {
      const type = await call(cb => item.body.getTypeAsync(cb));
      if (type === Office.CoercionType.Html) await call(cb => item.body.prependAsync(partNoteHtml(k, n, group), { coercionType: Office.CoercionType.Html }, cb));
      else await call(cb => item.body.prependAsync(`[Parte ${k} di ${n}: ${group.items.map(i => i.name).join(', ')}]\n\n`, { coercionType: Office.CoercionType.Text }, cb));
    } catch (e) { /* la nota nel testo è facoltativa */ }
    await attachItems(group.items);
  }
  function openNextMail(job) {
    const k = job.next + 1, n = job.groups.length;
    const params = {
      toRecipients: job.to.map(r => r.emailAddress),
      ccRecipients: job.cc.map(r => r.emailAddress),
      subject: `${job.subject} (parte ${k}/${n})`,
      htmlBody: '<p>Apri <b>Allega File Grandi</b> dalla barra per allegare la parte ' + k + ' di ' + n + '.</p>',
    };
    try { Office.context.mailbox.displayNewMessageForm(params); return true; } catch (e) { return false; }
  }

  // ------------------------------------------------------------ coda: pannello aperto in una nuova mail
  async function renderQueue() {
    const box = $('queue');
    let job = null;
    try { job = await getJob(); } catch (e) {}
    if (!job || job.next >= job.groups.length) { box.classList.add('hidden'); return; }
    const k = job.next + 1, n = job.groups.length;
    const g = job.groups[job.next];
    box.classList.remove('hidden');
    box.innerHTML = `<div class="qtitle">Invio in più mail in corso</div>
      <div>«${esc(job.subject || '(senza oggetto)')}»: pronta la <b>parte ${k} di ${n}</b> (${g.items.length} file, ${fmtSize(g.size)}).</div>
      ${canAttach() ? `<button id="btnQueueAttach" class="primary">Allega qui la parte ${k} di ${n}</button>` : '<p class="hint">Apri questo pannello in una nuova mail per allegarla.</p>'}
      <div class="qlinks">${g.items.map((it, i) => `<a href="#" data-dl="${i}">Scarica ${esc(it.name)}</a>`).join(' · ')}</div>
      <button id="btnQueueCancel" class="link">Annulla l'invio a parti</button>`;
    box.querySelectorAll('[data-dl]').forEach(a => a.onclick = e => { e.preventDefault(); download(g.items[+a.dataset.dl]); });
    $('btnQueueCancel').onclick = async () => { await delJob(); renderQueue(); };
    const btn = $('btnQueueAttach');
    if (btn) btn.onclick = async () => {
      btn.disabled = true; showError('');
      try {
        await prepareMailPart(job, k);
        job.next = k;
        if (job.next >= n) await delJob(); else await putJob(job);
        box.innerHTML = `<div class="qtitle">✅ Parte ${k} di ${n} allegata</div>` + (k < n
          ? `<p>Invia questa mail, poi prepara la parte ${k + 1}.</p><button id="btnNext" class="primary">Apri la mail per la parte ${k + 1}</button><p id="nextHint" class="hint"></p>`
          : '<p>Era l\'ultima parte: invia questa mail e hai finito.</p>');
        if (k < n) $('btnNext').onclick = () => nextMailClick(job);
      } catch (e) { btn.disabled = false; showError('Non riesco ad allegare: ' + e.message); }
    };
  }
  function nextMailClick(job) {
    if (!openNextMail(job)) {
      $('nextHint').textContent = 'Crea tu una nuova mail (anche vuota) e riapri “Allega File Grandi” dalla barra: la parte successiva sarà pronta da allegare.';
    } else {
      $('nextHint').textContent = 'Nella nuova mail apri “Allega File Grandi” dalla barra per allegare la parte successiva.';
    }
  }

  // ------------------------------------------------------------ lista file
  function renderFiles() {
    $('fileList').innerHTML = files.map((f, i) => `<li><span class="n">${esc(f.name)}</span><span class="s">${fmtSize(f.size)}</span><button class="link rm" data-i="${i}" title="Rimuovi">✕</button></li>`).join('')
      + (files.length > 1 ? `<li class="tot"><span class="n">Totale</span><span class="s">${fmtSize(files.reduce((a, f) => a + f.size, 0))}</span></li>` : '');
    $('btnRun').disabled = files.length === 0;
  }
  function addFiles(list) {
    for (const f of list) if (!files.some(x => x.name === f.name && x.size === f.size && x.lastModified === f.lastModified)) files.push(f);
    $('results').classList.add('hidden'); showError(''); renderFiles();
  }
  function download(it) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(it.blob); a.download = it.name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }

  // ------------------------------------------------------------ ottimizza + piano mail
  async function run() {
    showError('');
    $('results').classList.add('hidden');
    $('btnRun').disabled = true;
    const preset = $('preset').value;
    const maxBytes = Math.max(1, parseFloat($('maxMb').value) || 18) * 1024 * 1024;
    const splitMode = $('splitMode').value;
    const pagesPer = Math.max(1, parseInt($('pagesPer').value, 10) || 20);
    const opts = { pdfRaster: $('pdfRaster').checked };
    try {
      const results = [];
      for (let i = 0; i < files.length; i++) {
        const f = files[i];
        const base = i / files.length * 100;
        progress(base, `Ottimizzo ${f.name}…`);
        const r = await AFG.optimizeFile(f, preset, opts, t => progress(null, `Ottimizzo ${f.name}: ${t}`));
        r.source = f.name;
        results.push(r);
      }
      // divisione dei PDF troppo grandi
      const items = []; const warnings = [];
      for (const r of results) {
        const isPdf = /\.pdf$/i.test(r.name);
        if (r.blob.size <= maxBytes) { items.push({ blob: r.blob, name: r.name }); continue; }
        if (isPdf) {
          progress(null, `Divido ${r.name}…`);
          try {
            const parts = await AFG.splitPdf(r.blob, r.name, { mode: splitMode, pagesPerPart: pagesPer, maxBytes }, t => progress(null, `Divido ${r.name}: ${t}`));
            r.split = parts.length;
            for (const p of parts) {
              items.push({ blob: p.blob, name: p.name, ownMail: splitMode === 'pages' });
              if (p.blob.size > maxBytes) warnings.push(`${p.name} (${fmtSize(p.blob.size)}) supera comunque il limite: ${splitMode === 'pages' ? 'riduci le pagine per parte o ' : 'una singola pagina è troppo pesante: '}prova la compressione forte.`);
            }
          } catch (e) {
            warnings.push(`${r.name}: non riesco a dividerlo (${e.message}).`);
            items.push({ blob: r.blob, name: r.name, tooBig: true });
          }
        } else {
          warnings.push(`${r.name} (${fmtSize(r.blob.size)}) è troppo grande per una mail e non si può dividere in parti apribili singolarmente. Puoi scaricarlo qui sotto; per inviarlo servirà il link tramite server, oggi disattivato.`);
          items.push({ blob: r.blob, name: r.name, tooBig: true });
        }
      }
      // gruppi = mail
      const sendable = items.filter(i => !i.tooBig);
      const groups = [];
      let cur = null;
      for (const it of sendable) {
        if (it.ownMail || !cur || cur.own || cur.size + it.blob.size > maxBytes) { cur = { items: [], size: 0, own: !!it.ownMail }; groups.push(cur); }
        cur.items.push(it); cur.size += it.blob.size;
      }
      lastPlan = { results, items, groups, warnings };
      progress(100, 'Fatto.');
      renderResults();
    } catch (e) {
      showError('Errore: ' + e.message);
    } finally {
      $('btnRun').disabled = files.length === 0;
    }
  }

  function renderResults() {
    const { results, items, groups, warnings } = lastPlan;
    const before = results.reduce((a, r) => a + r.original, 0);
    const after = results.reduce((a, r) => a + r.blob.size, 0);
    const pct = before ? Math.round((1 - after / before) * 100) : 0;
    let html = `<div class="rtitle">Risultato: ${fmtSize(before)} → <b>${fmtSize(after)}</b>${pct > 0 ? ` <span class="good">(−${pct}%)</span>` : ''}</div><ul class="rlist">`;
    for (const r of results) {
      const p = r.original ? Math.round((1 - r.blob.size / r.original) * 100) : 0;
      html += `<li><div class="n">${esc(r.name)}</div><div class="s">${fmtSize(r.original)} → ${fmtSize(r.blob.size)}${p > 0 ? ` <span class="good">−${p}%</span>` : ''}</div>
        <div class="hint">${esc(r.method !== 'nessuna' ? r.method : r.note)}${r.split ? ` · diviso in ${r.split} parti` : ''}</div></li>`;
    }
    html += '</ul>';
    if (warnings.length) html += `<div class="warn">${warnings.map(esc).join('<br>')}</div>`;

    if (groups.length === 0) html += '<p>Nessun file inviabile per mail.</p>';
    else if (groups.length === 1) html += `<p>Tutto sta in <b>una sola mail</b> (${fmtSize(groups[0].size)}).</p>`;
    else {
      html += `<p>Servono <b>${groups.length} mail</b>:</p><ol class="mails">` + groups.map(g => `<li>${g.items.map(i => esc(i.name)).join(', ')} <span class="hint">(${fmtSize(g.size)})</span></li>`).join('') + '</ol>';
    }
    if (groups.length && canAttach()) {
      html += `<button id="btnAttach" class="primary">${groups.length === 1 ? 'Allega a questa mail' : 'Allega la parte 1 qui e prepara le altre'}</button>`;
    } else if (groups.length && !inOutlook) {
      html += `<p class="hint">Scarica i file di ogni mail e allegali a mano nel tuo programma di posta${groups.length > 1 ? ', una mail per gruppo' : ''}.</p>`
        + groups.map((g, k) => `<button class="primary dlgroup" data-g="${k}">⬇ Scarica ${groups.length > 1 ? `i file della mail ${k + 1} di ${groups.length}` : 'i file ottimizzati'} (${fmtSize(g.size)})</button>`).join('');
      if (groups.length > 1) html += '<p class="hint">Consiglio: nell\'oggetto scrivi “(parte 1/' + groups.length + ')”, “(parte 2/' + groups.length + ')”… così chi riceve sa quante mail aspettarsi.</p>';
    } else if (groups.length && inOutlook) {
      html += '<p class="hint">Questa versione di Outlook non permette di allegare file da un componente aggiuntivo: scarica i file e allegali a mano.</p>';
    }
    html += `<details class="dl"><summary>Scarica i file ottimizzati</summary>${items.map((it, i) => `<a href="#" data-dl="${i}">${esc(it.name)}</a> <span class="hint">${fmtSize(it.blob.size)}</span>`).join('<br>')}</details>`;
    const box = $('results');
    box.innerHTML = html;
    box.classList.remove('hidden');
    box.querySelectorAll('[data-dl]').forEach(a => a.onclick = e => { e.preventDefault(); download(items[+a.dataset.dl]); });
    box.querySelectorAll('.dlgroup').forEach(b => b.onclick = async () => {
      for (const it of groups[+b.dataset.g].items) { download(it); await new Promise(r => setTimeout(r, 400)); }
      b.textContent = '✅ ' + b.textContent.replace(/^⬇ /, '');
    });
    const btn = $('btnAttach');
    if (btn) btn.onclick = () => attachPlan(btn);
  }

  async function attachPlan(btn) {
    const { groups } = lastPlan;
    btn.disabled = true; showError('');
    try {
      if (groups.length === 1) {
        await attachItems(groups[0].items);
        $('results').insertAdjacentHTML('beforeend', '<p class="ok">✅ Allegati inseriti nella mail.</p>');
        files = []; renderFiles();
        return;
      }
      const subject = stripPart(await call(cb => Office.context.mailbox.item.subject.getAsync(cb)).catch(() => ''));
      const job = {
        createdAt: Date.now(), subject: subject || 'Invio file',
        to: await readRecipients('to'), cc: await readRecipients('cc'),
        groups: groups.map(g => ({ size: g.size, items: g.items.map(i => ({ name: i.name, blob: i.blob })) })),
        next: 0,
      };
      await prepareMailPart(job, 1);
      job.next = 1;
      await putJob(job);
      files = []; renderFiles();
      $('results').innerHTML = `<div class="rtitle">✅ Parte 1 di ${groups.length} allegata a questa mail</div>
        <p>Controlla destinatari e testo, poi <b>invia questa mail</b>. Dopo premi:</p>
        <button id="btnNext" class="primary">Apri la mail per la parte 2</button><p id="nextHint" class="hint"></p>
        <p class="hint">Le parti restanti restano pronte: in qualunque nuova mail apri “Allega File Grandi” e potrai allegare la successiva.</p>`;
      $('btnNext').onclick = () => nextMailClick(job);
    } catch (e) {
      btn.disabled = false;
      showError('Non riesco ad allegare: ' + e.message);
    }
  }

  // ------------------------------------------------------------ avvio
  function init() {
    const drop = $('drop');
    drop.onclick = () => $('fileInput').click();
    drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') drop.click(); };
    $('fileInput').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
    ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', e => addFiles(e.dataTransfer.files));
    $('fileList').onclick = e => { const b = e.target.closest('.rm'); if (b) { files.splice(+b.dataset.i, 1); renderFiles(); } };
    $('splitMode').onchange = () => $('pagesBox').classList.toggle('hidden', $('splitMode').value !== 'pages');
    $('btnRun').onclick = run;
    // ricorda le opzioni
    ['preset', 'maxMb', 'splitMode', 'pagesPer'].forEach(id => {
      const v = localStorage.getItem('afg_opt_' + id); if (v) $(id).value = v;
      $(id).addEventListener('change', () => localStorage.setItem('afg_opt_' + id, $(id).value));
    });
    $('pagesBox').classList.toggle('hidden', $('splitMode').value !== 'pages');
    renderQueue();
  }

  if (window.Office && Office.onReady) Office.onReady(info => { inOutlook = !!info && info.host === Office.HostType.Outlook; init(); });
  else document.addEventListener('DOMContentLoaded', init);
})();
