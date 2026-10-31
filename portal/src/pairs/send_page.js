(() => {
  'use strict';
  const root = document.getElementById('uploader');
  if (!root) return;
  const picker = document.getElementById('file-picker');
  const zone = document.getElementById('drop-zone');
  const list = document.getElementById('pending');
  const form = document.getElementById('send-form');
  const send = document.getElementById('send');
  const message = document.getElementById('queue-status');
  const drawings = root.dataset.drawings === 'true';
  const demo = location.hash === '#demo';
  const blockedExtensions = new Set('exe dll msi com scr bat cmd ps1 vbs js jse wsf hta lnk app dmg pkg command sh run appimage deb rpm apk jar py pyw reg msp msix appx cpl pif scpt so dylib'.split(' '));
  const blockMessage = name => "Programs and scripts can't be sent (" + name + '). Send the CAD file itself.';
  function blocked(entry) {
    const name = entry.file.name.toLowerCase();
    const ext = name.split('.').pop();
    const head = entry.head || [];
    const starts = bytes => bytes.every((b, i) => head[i] === b);
    return blockedExtensions.has(ext) || (ext === 'bin' && !dropped.some(e => e.file.name.toLowerCase() === name.slice(0, -4) + '.gltf' && !blocked(e))) ||
      [[77, 90], [127, 69, 76, 70], [35, 33], [254, 237, 250, 206], [254, 237, 250, 207], [206, 250, 237, 254], [207, 250, 237, 254], [202, 254, 186, 190], [190, 186, 254, 202], [202, 254, 186, 191], [191, 186, 254, 202]].some(starts);
  }
  const UNKNOWN = "New format, we'll still take it";
  const roles = {native: 'design file', step: 'STEP export', model: 'part file', dxf: 'DXF sheet', pdf: 'PDF', bundle: '.zip bundle'};
  const MB = 1024 * 1024;
  const formats = JSON.parse(root.dataset.formats);
  const native = new Set(formats.flatMap(f => [...f.extensions, ...(f.aliases || [])]).map(e => e.toLowerCase()));
  const mesh = new Set((formats.find(f => f.program === 'Mesh')?.extensions || []).map(e => e.toLowerCase()));
  const designKind = ext => mesh.has(ext) ? 'Mesh' : native.has(ext) ? 'Design' : UNKNOWN;
  const model = new Set('ipt iam f3d f3z sldprt sldasm prt asm catpart catproduct'.split(' '));
  const drawing = new Set('idw dwg slddrw drw catdrawing'.split(' '));
  let items = [], dropped = [], nextId = 0, active = null, refreshNeeded = false;
  root.hidden = false;
  const el = (tag, text, cls) => {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    if (cls) node.className = cls;
    return node;
  };
  // Sizes people can read: KB under a tenth of a megabyte, MB with one decimal above.
  const mb = n => n < MB / 10 ? Math.max(1, Math.round(n / 1024)) + ' KB' : (n / MB).toFixed(1) + ' MB';
  function info(entry) {
    const name = entry.file.name.toLowerCase().replace(/\.(prt|asm|drw)\.\d+$/, '.$1');
    const dot = name.lastIndexOf('.');
    const ext = dot < 0 ? '' : name.slice(dot + 1);
    let stem = dot < 0 ? name : name.slice(0, dot);
    // Exporters sometimes retain the source extension (Part.idw.dxf).
    while (stem.includes('.')) {
      const suffix = stem.slice(stem.lastIndexOf('.') + 1);
      if (!native.has(suffix) && !drawing.has(suffix) && !['step', 'stp', 'dxf', 'pdf', 'zip'].includes(suffix)) break;
      stem = stem.slice(0, stem.lastIndexOf('.'));
    }
    if (['dxf', 'pdf', 'zip'].includes(ext)) stem = stem.replace(/(?:[-_ ]sheet\s*\d+|[-_]\d+)$/i, '');
    return {...entry, ext, stem};
  }
  // Sharing is chosen per design or bundle. A choice is remembered by the dropped files' ids, so
  // regrouping (adding a STEP later, removing a file) keeps it; new files start from the default.
  const sharing = new Map();
  const sourcePrograms = new Map();
  const defaultSharing = () => form.elements.consent.value;
  const consentOf = parts => sharing.get(parts[0][1].id) ?? defaultSharing();
  function item(parts, kind, error) {
    return {id: ++nextId, parts, kind, error, state: error ? 'rejected' : 'pending', loaded: 0, total: 0};
  }
  function setSharing(i, value) {
    for (const [, entry] of i.parts) sharing.set(entry.id, value);
    render();
  }
  function regroup() {
    const kept = items.filter(i => !['pending', 'rejected'].includes(i.state));
    const groups = new Map(), extras = [];
    for (const entry of dropped.map(info)) {
      if (blocked(entry)) {
        extras.push(item([['native', entry]], 'Not accepted', blockMessage(entry.file.name)));
      } else if (entry.ext === 'zip' && !(drawings && /\.dxf\.zip$/i.test(entry.file.name))) {
        extras.push(item([['bundle', entry]], 'Bundle'));
      } else {
        if (!groups.has(entry.stem)) groups.set(entry.stem, []);
        groups.get(entry.stem).push(entry);
      }
    }
    for (const entries of groups.values()) {
      if (entries.length === 2 && entries.some(e => e.ext === 'gltf') && entries.some(e => e.ext === 'bin')) {
        extras.push(item(entries.map(e => [e.ext === 'gltf' ? 'native' : 'model', e]), 'Mesh'));
        continue;
      }
      const sheets = entries.filter(e => ['dxf', 'zip'].includes(e.ext));
      const explicit = entries.filter(e => drawing.has(e.ext));
      const fusions = entries.filter(e => e.ext === 'f3z');
      const isDrawing = drawings && (explicit.length > 0 || (fusions.length > 0 && sheets.length > 0));
      const cad = isDrawing ? (explicit.length ? explicit : fusions) : entries.filter(e => !['step', 'stp', 'dxf', 'pdf', 'zip'].includes(e.ext));
      let error = cad.length === 0 ? 'No CAD file with the same name. Add its CAD file before sending.' : cad.length > 1 ? 'More than one CAD file has this name. Use a .zip with separate folders for each design.' : '';
      const parts = entries.map(e => [e === cad[0] ? 'native' : ['step', 'stp'].includes(e.ext) ? 'step' : ['dxf', 'zip'].includes(e.ext) ? 'dxf' : e.ext === 'pdf' ? 'pdf' : 'model', e]);
      const steps = parts.filter(p => p[0] === 'step');
      const models = parts.filter(p => p[0] === 'model');
      const pdfs = parts.filter(p => p[0] === 'pdf');
      if (!error && steps.length > 1) error = 'More than one STEP export has this name. Keep just one.';
      if (!error && isDrawing && (steps.length || !sheets.length || (!models.length && cad[0].ext !== 'f3z'))) error = 'A drawing needs its model and DXF sheets, with matching names, and takes no STEP export.';
      if (!error && isDrawing && models.some(p => !model.has(p[1].ext))) error = 'The drawing model must be a native part or assembly.';
      if (!error && isDrawing && (models.length > 20 || sheets.length > 50 || pdfs.length > 1 || (sheets.some(e => e.ext === 'zip') && sheets.length > 1))) error = 'Use up to 20 models, 50 DXF sheets (or one sheet .zip), and one PDF per drawing.';
      if (!error && !isDrawing && parts.some(p => !['native', 'step'].includes(p[0]))) error = 'DXF and PDF exports need a drawing with the same name.';
      if (error && !isDrawing) {
        // Incomplete or ambiguous sets can still be sent as individual designs; a drawing keeps its error.
        for (const entry of entries) extras.push(item([['native', entry]], designKind(entry.ext)));
      } else {
        extras.push(item(parts, isDrawing ? 'Drawing' : designKind(cad[0].ext) !== 'Design' ? designKind(cad[0].ext) : steps.length ? 'Design + STEP' : 'Design', error));
      }
    }
    for (const i of extras) {
      const empty = i.parts.find(([, e]) => e.file.size === 0);
      if (empty) { i.error = empty[1].file.name + ' is empty.'; i.state = 'rejected'; }
      const oversized = i.parts.find(([role, e]) => e.file.size > (role === 'bundle' ? 1536 : 300) * MB);
      if (oversized) { i.error = oversized[1].file.name + ' exceeds the ' + (oversized[0] === 'bundle' ? '1.5 GB bundle' : '300 MB file') + ' limit.'; i.state = 'rejected'; }
    }
    items = [...kept, ...extras];
    render();
  }
  async function add(files) {
    if (demo) return;
    const entries = await Promise.all(Array.from(files, async file => {
      let head = [];
      try { head = Array.from(new Uint8Array(await file.slice(0, 8).arrayBuffer())); } catch (_) { /* The server checks the bytes too. */ }
      return {id: ++nextId, file, head};
    }));
    dropped.push(...entries);
    regroup();
  }
  function remove(entry) {
    dropped = dropped.filter(e => e.id !== entry.id);
    regroup();
  }
  function render() {
    list.replaceChildren();
    for (const i of items) {
      const row = el('li');
      row.append(el('span', i.kind, 'kind-tag'));
      for (const [role, entry] of i.parts) {
        const head = el('div', undefined, 'item-head');
        const text = el('div');
        text.append(el('strong', entry.file.name), el('small', mb(entry.file.size) + (i.state === 'rejected' || !roles[role] ? '' : ' · ' + roles[role])));
        const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        icon.setAttribute('viewBox', '0 0 32 32'); icon.setAttribute('class', 'file-icon'); icon.setAttribute('aria-hidden', 'true');
        const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
        path.setAttribute('d', role === 'bundle' ? 'M8 3h11l6 6v20H8z M19 3v7h6 M15 5v3m0 3v3m0 3v3m-2 2h4v4h-4z' : role === 'step' ? 'M6 4h14l6 6v18H6z M20 4v7h6 M10 18h12m-4-4 4 4-4 4' : 'M16 3 29 10v13l-13 7L3 23V10z M3 10l13 7 13-7 M16 17v13 M9 7l13 7');
        icon.append(path); head.append(icon, text);
        if (['pending', 'rejected'].includes(i.state)) {
          const button = el('button', '×', 'remove');
          button.type = 'button'; button.setAttribute('aria-label', 'Remove ' + entry.file.name);
          button.onclick = () => remove(entry); head.append(button);
        }
        row.append(head);
      }
      if (i.kind === UNKNOWN) {
        const label = el('label', 'Which program made it, and which version?', 'source-program');
        const input = el('input'); input.type = 'text'; input.maxLength = 120;
        const key = i.parts[0][1].id;
        input.value = sourcePrograms.get(key) || '';
        input.disabled = !['pending', 'failed'].includes(i.state);
        input.oninput = () => sourcePrograms.set(key, input.value);
        label.append(input); row.append(label);
      }
      if (i.total) {
        const progress = el('progress'); progress.max = i.total; progress.value = i.loaded;
        progress.setAttribute('aria-label', 'Upload progress');
        row.append(progress, el('small', (i.total < MB / 10 ? mb(i.loaded) : (i.loaded / MB).toFixed(1)) + ' of ' + mb(i.total) + ' · ' + (i.total ? Math.floor(100 * i.loaded / i.total) : 100) + '%'));
      }
      if (root.dataset.privateOnly !== 'true' && (i.state === 'pending' || i.state === 'failed')) {
        const current = i.state === 'failed' ? i.consent : consentOf(i.parts);
        const toggle = el('div', undefined, 'item-sharing');
        toggle.setAttribute('role', 'group'); toggle.setAttribute('aria-label', 'Sharing for ' + i.parts[0][1].file.name);
        for (const [value, label] of [['private', 'Private'], ['cc0', 'Public (CC0)']]) {
          const b = el('button', label); b.type = 'button';
          b.setAttribute('aria-pressed', String(current === value));
          b.onclick = () => { if (i.state === 'failed') { i.consent = value; render(); } else setSharing(i, value); };
          toggle.append(b);
        }
        row.append(toggle);
      } else if (i.consent) {
        row.append(el('small', i.consent === 'cc0' ? 'Public (CC0)' : 'Private', 'item-sharing-done'));
      }
      const actions = el('div', undefined, 'actions');
      const failed = ['failed', 'rejected'].includes(i.state);
      const state = i.state === 'failed' ? 'Failed' : i.state === 'rejected' ? 'Not accepted' : i.state === 'done' ? (i.notice ? '✓ Saved' : '✓ Done') : i.state === 'uploading' ? 'Sending' : i.state === 'queued' ? 'Queued' : 'Ready';
      const tone = failed ? 'danger' : i.state === 'done' ? (i.notice ? 'warning' : 'success') : i.state === 'uploading' ? 'accent' : 'neutral';
      actions.append(el('span', state, 'pill ' + tone));
      if (failed) actions.append(el('small', i.error, 'error'));
      else if (i.state === 'done' && i.notice) actions.append(el('small', i.notice, 'notice'));
      if (i.state === 'uploading' || i.state === 'failed') {
        const button = el('button', i.state === 'uploading' ? 'Cancel' : 'Retry'); button.type = 'button';
        button.onclick = () => {
          if (demo) return;
          if (i.state === 'uploading') i.xhr.abort();
          else { i.state = 'queued'; i.error = ''; pump(); }
        };
        actions.append(button);
      }
      row.append(actions); list.append(row);
    }
    send.disabled = demo || !items.some(i => i.state === 'pending');
  }
  function refresh() {
    if (demo || !refreshNeeded) return;
    refreshNeeded = false;
    // Fetch only our current page, keeping pending files and retry controls intact.
    const xhr = new XMLHttpRequest();
    xhr.open('GET', location.pathname + location.search);
    xhr.onload = () => {
      if (xhr.status !== 200) { message.textContent = 'Sent. Reload to refresh Received.'; return; }
      const doc = new DOMParser().parseFromString(xhr.responseText, 'text/html');
      const received = doc.getElementById('received');
      if (received) { document.getElementById('received').replaceWith(received); document.dispatchEvent(new Event('received-updated')); }
    };
    xhr.onerror = () => { message.textContent = 'Sent. Reload to refresh Received.'; };
    xhr.send();
  }
  function pump() {
    if (demo || active) return;
    const i = items.find(i => i.state === 'queued');
    if (!i) { message.textContent = 'Uploads finished. You can retry any failed item.'; render(); refresh(); return; }
    active = i; i.state = 'uploading'; i.loaded = 0; i.total = 0;
    const data = new FormData();
    for (const [role, entry] of i.parts) data.append(role, entry.file, entry.file.name);
    if (i.kind !== 'Bundle') data.append('source_program', sourcePrograms.get(i.parts[0][1].id) || '');
    data.append('consent', i.consent); data.append('note', i.note);
    const xhr = new XMLHttpRequest(); i.xhr = xhr;
    xhr.open('POST', i.kind === 'Bundle' ? root.dataset.bundle : root.dataset.files);
    xhr.setRequestHeader('Accept', 'application/json');
    xhr.upload.onprogress = event => {
      if (event.lengthComputable) { i.loaded = event.loaded; i.total = event.total; render(); }
    };
    const finish = (error, notice) => {
      i.state = error ? 'failed' : 'done'; i.error = error || ''; i.notice = notice || '';
      if (!error) { i.loaded = i.total; refreshNeeded = true; }
      active = null; i.xhr = null;
      if (!error && root.dataset.privateOnly === 'true') {
        root.replaceChildren(el('p', 'Thank you. Your file has been received. This link has now closed.'));
        return;
      }
      render(); pump();
    };
    xhr.onload = () => {
      let result;
      try { result = JSON.parse(xhr.responseText); } catch (_) { /* Report non-JSON proxy errors too. */ }
      if (xhr.status === 200 && result && result.ok) finish('', result.note);
      else finish((result && result.error) || xhr.responseText || 'Upload failed (HTTP ' + xhr.status + ').');
    };
    xhr.onerror = () => finish('Network error. Check your connection and retry.');
    xhr.onabort = () => finish('Cancelled. Retry to send this item again.');
    message.textContent = 'Sending one item at a time…'; render(); xhr.send(data);
  }
  // Cards that have no choice of their own follow the default, so show the change at once.
  for (const radio of form.querySelectorAll('input[name=consent]')) radio.onchange = () => render();
  zone.onclick = () => { if (!demo) picker.click(); };
  picker.onchange = () => { add(picker.files); picker.value = ''; };
  zone.ondragover = event => { event.preventDefault(); zone.classList.add('over'); };
  zone.ondragleave = () => zone.classList.remove('over');
  zone.ondrop = event => { event.preventDefault(); zone.classList.remove('over'); add(event.dataTransfer.files); };
  // Prevent a missed drop from navigating away from the upload queue.
  document.addEventListener('dragover', event => event.preventDefault());
  document.addEventListener('drop', event => event.preventDefault());
  form.onsubmit = event => {
    event.preventDefault(); if (demo) return;
    const note = form.elements.note.value;
    for (const i of items.filter(i => i.state === 'pending')) {
      i.state = 'queued'; i.consent = consentOf(i.parts); i.note = note;
      const ids = new Set(i.parts.map(p => p[1].id));
      dropped = dropped.filter(e => !ids.has(e.id));
    }
    pump();
  };
  if (demo) {
    items = [item([['native', {file: {name: 'Bracket.FCStd', size: 8.4 * MB}}], ['step', {file: {name: 'Bracket.step', size: 2.1 * MB}}]], 'Design + STEP'), item([['native', {file: {name: 'Housing.sldprt', size: 24.8 * MB}}]], 'Design'), item([['bundle', {file: {name: 'Workshop designs.zip', size: 146.2 * MB}}]], 'Bundle')];
    items.push(item([['native', {id: ++nextId, file: {name: 'Future.design2027', size: 1.2 * MB}}]], UNKNOWN));
    items[0].state = 'done'; items[1].state = 'uploading'; items[1].total = 26004685; items[1].loaded = Math.ceil(items[1].total * 0.42);
    message.textContent = 'Screenshot demo · no files will be sent';
  }
  render();
})();
