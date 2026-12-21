// Start-up diagnostics, read by the self-test and handy in the web inspector.
window.__diag = { errors: [], started: false, bootstrapped: false, via: '' };
window.addEventListener('error', (e) => window.__diag.errors.push(String(e.message || e)));
window.addEventListener('unhandledrejection', (e) => window.__diag.errors.push('promise: ' + String((e.reason && e.reason.message) || e.reason)));
{
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  let api = null;
  let B = null;          // bootstrap data
  let S = null;          // settings being edited
  let saved = null;      // settings as saved
  let staged = [];       // files waiting to be sent: {name, size, b64?|path?}
  let noFileOk = false;  // the user confirmed sending instructions without a file
  let notSheetOk = false; // the user chose "send anyway" for a request that isn't spreadsheet work
  let QA = [];            // quick-action catalogue from the app
  let qaSel = null;       // selected quick action id, or null for "Ask the AI"
  let qaColumns = [];     // column names of the staged files
  let lastLog = 0, lastEvent = 0, polling = null, currentJob = null;

  // ---------- helpers ----------
  const clone = (o) => JSON.parse(JSON.stringify(o));
  const getK = (o, k) => k.split('.').reduce((a, p) => (a == null ? a : a[p]), o);
  const setK = (o, k, v) => { const ps = k.split('.'); let a = o; ps.slice(0, -1).forEach((p) => (a = a[p])); a[ps.at(-1)] = v; };
  const fmtTime = (t) => new Date(t * 1000).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const fmtSize = (n) => (n > 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB');
  const dmy = (iso) => { const [y, m, d] = String(iso).split('-'); return d ? `${d}-${m}-${y}` : iso; };
  function money(v) {
    const p = (saved || S || {}).preferences || {};
    const loc = p.number_grouping === 'indian' ? 'en-IN' : 'en-US';
    return (p.currency_symbol || '') + new Intl.NumberFormat(loc, { maximumFractionDigits: 0 }).format(v);
  }
  const pct = (v) => (v * 100).toFixed(1) + '%';

  function toast(text, kind = '', folder = '') {
    const el = document.createElement('div');
    el.className = 'toast ' + (kind === 'failed' || kind === 'error' ? 'bad' : '');
    const p = document.createElement('p'); p.textContent = text; el.appendChild(p);
    if (folder) {
      const b = document.createElement('button'); b.className = 'btn'; b.textContent = 'Open';
      b.onclick = () => api.open_path(folder); el.appendChild(b);
    }
    const x = document.createElement('button'); x.className = 'btn'; x.textContent = '×'; x.setAttribute('aria-label', 'Dismiss');
    x.onclick = () => el.remove(); el.appendChild(x);
    $('#toasts').appendChild(el);
    setTimeout(() => el.remove(), kind === 'failed' || kind === 'error' ? 15000 : 8000);
  }
  async function call(name, ...args) {
    const r = await api[name](...args);
    if (r && r.ok === false) { const err = new Error(r.error || 'Something went wrong'); err.data = r; throw err; }
    return r;
  }

  // ---------- navigation ----------
  function go(view, sec) {
    $$('.nav').forEach((b) => b.classList.toggle('on', b.dataset.view === view));
    $$('.view').forEach((v) => v.classList.toggle('on', v.id === 'v-' + view));
    if (view === 'jobs') loadJobs();
    if (view === 'dash') loadDash();
    if (view === 'settings' && sec) $('#s-' + sec)?.scrollIntoView({ block: 'start' });
  }
  $$('.nav').forEach((b) => (b.onclick = () => go(b.dataset.view)));
  document.addEventListener('click', (e) => {
    const g = e.target.closest('[data-goto]');
    if (g) go(g.dataset.goto, g.dataset.sec);
    const o = e.target.closest('[data-open]');
    if (o) call('open_folder', o.dataset.open).catch((err) => toast(err.message, 'error'));
  });
  $$('.subnav a').forEach((a) => (a.onclick = (e) => { e.preventDefault(); $('#s-' + a.dataset.sec).scrollIntoView({ block: 'start', behavior: 'smooth' }); }));

  // ---------- theme ----------
  function applyTheme(t) {
    if (t === 'light' || t === 'dark') document.documentElement.dataset.theme = t;
    else delete document.documentElement.dataset.theme;
  }

  // ---------- settings form ----------
  function fillStatic() {
    const hours = [...Array(24).keys()].map((h) => `<option value="${h}">${String(h).padStart(2, '0')}:00</option>`).join('');
    $('#au_start').innerHTML = hours; $('#au_end').innerHTML = hours;
    $('#p_fy').innerHTML = MONTHS.map((m, i) => `<option value="${i + 1}">${m}</option>`).join('');
    $('#preset').innerHTML = '<option value="">Choose a service…</option>' + B.presets.map((p, i) => `<option value="${i}">${esc(p.label)}</option>`).join('');
    $('#provSeg').innerHTML = Object.entries(B.providers).map(([id, p]) =>
      `<button type="button" role="radio" data-p="${id}" aria-checked="false">${esc(p.label)}<small>${esc(id === 'custom' ? 'OpenRouter, Groq, Azure, Ollama…' : p.base_url.replace('https://', ''))}</small></button>`).join('');
    $$('#provSeg button').forEach((b) => (b.onclick = () => chooseProvider(b.dataset.p)));
    $('#loginRow').hidden = !B.autostart_supported;
    $('#about').textContent = `Excel Agent ${B.version} · ${B.os} · settings in ${B.config_dir}`;
  }

  function fillForm() {
    $$('[data-k]').forEach((el) => {
      const v = getK(S, el.dataset.k);
      if (el.type === 'checkbox') el.checked = !!v;
      else if (el.type === 'radio') el.checked = el.value === v;
      else el.value = v ?? '';
    });
    $$('#provSeg button').forEach((b) => b.setAttribute('aria-checked', String(b.dataset.p === S.ai.provider)));
    $('#presetWrap').hidden = S.ai.provider !== 'custom';
    $('#keyHelp').textContent = B.providers[S.ai.provider]?.key_help || '';
    keyMode();
    renderKeyState();
    renderRules();
    applyTheme(S.ui.theme);
    $('#sofficeState').textContent = B.libreoffice ? `Found: ${B.libreoffice}` : 'LibreOffice was not found.';
    const es = $('#engineState');
    es.className = 'small ' + (B.excel || B.libreoffice ? 'ok' : '');
    es.textContent = B.excel && B.libreoffice ? 'Microsoft Excel and LibreOffice are both available.' :
      B.excel ? 'Microsoft Excel is available.' : B.libreoffice ? 'LibreOffice is available (Microsoft Excel was not found).' :
      'Neither Microsoft Excel nor LibreOffice was found, so only formula text is checked. Install either one to check real results.';
  }

  function readField(el) {
    let v = el.type === 'checkbox' ? el.checked : el.value;
    if (el.type === 'number' || /hour|fy_start/.test(el.dataset.k)) v = v === '' ? 0 : Number(v);
    return v;
  }
  $('#sform').addEventListener('input', onField);
  $('#sform').addEventListener('change', onField);
  function onField(e) {
    const el = e.target;
    if (!el.dataset || !el.dataset.k) return;
    if (el.type === 'radio' && !el.checked) return;
    setK(S, el.dataset.k, readField(el));
    if (el.dataset.k === 'ai.key_source' || el.dataset.k === 'ai.auth') keyMode();
    if (el.dataset.k === 'ui.theme') applyTheme(S.ui.theme);
    markDirty();
  }
  function markDirty() { $('#savebar').hidden = JSON.stringify(S) === JSON.stringify(saved); }

  function chooseProvider(id) {
    const p = B.providers[id];
    S.ai.provider = id;
    if (id !== 'custom') {
      S.ai.base_url = p.base_url; S.ai.model = p.model; S.ai.auth = p.auth; S.ai.token_param = 'auto';
      S.ai.key_env_var = id === 'gemini' ? 'GEMINI_API_KEY' : 'OPENAI_API_KEY';
    } else if (Object.values(B.providers).some((q) => q.base_url && q.base_url === S.ai.base_url)) {
      S.ai.base_url = ''; S.ai.model = '';
    }
    $('#modelList').innerHTML = '';
    $('#testMsg').textContent = '';
    fillForm(); markDirty();
  }
  $('#preset').onchange = (e) => {
    const p = B.presets[e.target.value]; if (!p) return;
    S.ai.base_url = p.base_url; S.ai.auth = p.auth; fillForm(); markDirty();
  };
  function keyMode() {
    const none = S.ai.auth === 'none';
    $('#keyKeychain').hidden = none || S.ai.key_source === 'env';
    $('#keyEnv').hidden = none || S.ai.key_source !== 'env';
    $('.keybox .seg').hidden = none;
  }
  function renderKeyState() {
    const k = B.keys[S.ai.provider] || {};
    $('#keyState').textContent = k.set ? `Key saved for ${B.providers[S.ai.provider].label}: ${k.masked}` : 'No key saved yet.';
    $('#delKey').hidden = !k.set;
  }
  $('#showKey').onclick = () => {
    const i = $('#apiKey'); const show = i.type === 'password';
    i.type = show ? 'text' : 'password'; $('#showKey').textContent = show ? 'Hide' : 'Show'; $('#showKey').setAttribute('aria-pressed', String(show));
  };
  $('#saveKey').onclick = async () => {
    const key = $('#apiKey').value.trim();
    if (!key) { $('#apiKey').focus(); return; }
    try {
      const r = await call('set_api_key', S.ai.provider, key);
      B.keys[S.ai.provider] = { set: r.set, masked: r.masked };
      $('#apiKey').value = '';
      renderKeyState(); updateBanners();
      toast(r.where === 'keychain' ? 'Key saved in this computer\'s keychain.' : 'Key saved in the settings folder (no keychain found).');
    } catch (e) { toast(e.message, 'error'); }
  };
  $('#delKey').onclick = async () => {
    try {
      const r = await call('set_api_key', S.ai.provider, '');
      B.keys[S.ai.provider] = { set: r.set, masked: r.masked }; renderKeyState(); updateBanners();
    } catch (e) { toast(e.message, 'error'); }
  };
  $('#testConn').onclick = async () => {
    const m = $('#testMsg'); m.className = 'small'; m.textContent = 'Testing…';
    $('#testConn').disabled = true;
    try {
      const r = await call('test_connection', S.ai, $('#apiKey').value.trim());
      m.className = 'small ok'; m.textContent = `Connected to ${r.model} in ${r.seconds} s. It replied “${r.reply}”.`;
    } catch (e) { m.className = 'small bad'; m.textContent = e.message; }
    $('#testConn').disabled = false;
  };
  $('#loadModels').onclick = async () => {
    const b = $('#loadModels'); b.disabled = true; b.textContent = 'Loading…';
    try {
      const r = await call('list_models', S.ai, $('#apiKey').value.trim());
      $('#modelList').innerHTML = r.models.map((m) => `<option value="${esc(m)}">`).join('');
      toast(`${r.models.length} models found. Click the Model box to pick one.`);
      $('#ai_model').focus();
    } catch (e) { toast(e.message, 'error'); }
    b.disabled = false; b.textContent = 'Load models';
  };
  $('#testRecalc').onclick = async () => {
    const m = $('#recalcMsg'); m.className = 'small'; m.textContent = 'Testing… (Excel may open briefly)';
    $('#testRecalc').disabled = true;
    try {
      const r = await api.test_recalc(S.checks.recalc_engine, S.checks.libreoffice_path);
      m.className = 'small ' + (r.ok ? 'ok' : 'bad'); m.textContent = r.message || r.error || '';
    } catch (e) { m.className = 'small bad'; m.textContent = e.message; }
    $('#testRecalc').disabled = false;
  };
  $('#pickRoot').onclick = async () => {
    const r = await call('choose_folder', S.workspace.root).catch((e) => toast(e.message, 'error'));
    if (r?.path) { S.workspace.root = r.path; fillForm(); markDirty(); }
  };
  $('#pickSoffice').onclick = async () => {
    const r = await call('choose_file').catch((e) => toast(e.message, 'error'));
    if (r?.path) { S.checks.libreoffice_path = r.path; fillForm(); markDirty(); }
  };

  // standing rules
  function renderRules() {
    const box = $('#rules');
    box.innerHTML = S.recurring.length ? '' : '<p class="muted small">No rules yet.</p>';
    S.recurring.forEach((r, i) => {
      const row = document.createElement('div'); row.className = 'rule';
      row.innerHTML = `<input type="text" id="rule_p_${i}" placeholder="sales*" aria-label="File name pattern">
        <textarea id="rule_t_${i}" rows="2" placeholder="Total by region and month, chart of monthly sales, top 10 customers." aria-label="Instructions"></textarea>
        <button type="button" class="btn ghost" aria-label="Remove rule">Remove</button>`;
      row.children[0].value = r.pattern || ''; row.children[1].value = r.instructions || '';
      row.children[0].oninput = (e) => { r.pattern = e.target.value; markDirty(); };
      row.children[1].oninput = (e) => { r.instructions = e.target.value; markDirty(); };
      row.children[2].onclick = () => { S.recurring.splice(i, 1); renderRules(); markDirty(); };
      box.appendChild(row);
    });
  }
  $('#addRule').onclick = () => { S.recurring.push({ pattern: '', instructions: '' }); renderRules(); markDirty(); $(`#rule_p_${S.recurring.length - 1}`).focus(); };

  $('#save').onclick = async () => {
    try {
      const r = await call('save_settings', S);
      saved = clone(r.settings); S = clone(r.settings); fillForm(); markDirty(); updateBanners(); showModel();
      toast(r.note || 'Settings saved.');
    } catch (e) { toast(e.message, 'error'); }
  };
  $('#discard').onclick = () => { S = clone(saved); fillForm(); markDirty(); };
  let resetArmed = false;
  $('#sReset').onclick = async () => {
    if (!resetArmed) { resetArmed = true; $('#sReset').textContent = 'Press again to restore defaults'; setTimeout(() => { resetArmed = false; $('#sReset').textContent = 'Restore defaults'; }, 4000); return; }
    resetArmed = false; $('#sReset').textContent = 'Restore defaults';
    const r = await call('reset_settings').catch((e) => toast(e.message, 'error'));
    if (r) { saved = clone(r.settings); S = clone(r.settings); fillForm(); markDirty(); toast('Defaults restored. Your saved API keys were kept.'); }
  };

  function updateBanners() {
    const ai = (saved || S).ai;
    const needsKey = ai.auth !== 'none' && ai.key_source !== 'env' && !(B.keys[ai.provider] || {}).set;
    $('#setupBanner').hidden = !needsKey;
  }

  // ---------- home: drop + compose ----------
  const drop = $('#drop');
  ['dragenter', 'dragover'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  document.addEventListener('dragover', (e) => e.preventDefault());
  document.addEventListener('drop', (e) => e.preventDefault());
  drop.addEventListener('drop', (e) => stageFiles([...e.dataTransfer.files]));
  const browse = async () => {
    const r = await call('pick_spreadsheets').catch((e) => toast(e.message, 'error'));
    (r?.files || []).forEach((f) => staged.push(f));
    renderStaged();
  };
  drop.onclick = browse;
  drop.onkeydown = (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); browse(); } };

  function stageFiles(files) {
    const ok = /\.(xlsx|xlsm|xls|csv|tsv|ods)$/i;
    files.forEach((f) => {
      if (!ok.test(f.name)) { toast(`${f.name} is not a spreadsheet.`, 'error'); return; }
      const item = { name: f.name, size: f.size, b64: null };
      staged.push(item);
      const rd = new FileReader();
      rd.onload = () => { item.b64 = String(rd.result).split(',')[1]; renderStaged(); };
      rd.onerror = () => toast(`Could not read ${f.name}.`, 'error');
      rd.readAsDataURL(f);
    });
    renderStaged();
  }
  // ---------- quick actions ----------
  const QA_ICONS = {
    merge: '<path d="M4 6h10M4 12h10M4 18h10M17 9l3 3-3 3"/>',
    clean: '<path d="M14 4l6 6M4 20l5-1 10-10-4-4L5 15z"/>',
    dedupe: '<rect x="8" y="8" width="11" height="11" rx="2"/><path d="M5 15V6a1 1 0 0 1 1-1h9"/>',
    split: '<path d="M12 4v6M12 10l-6 7M12 10l6 7M4 20h4M16 20h4"/>',
    totals: '<path d="M17 5H7l6 7-6 7h10"/>',
    compare: '<path d="M8 4v16M16 4v16M4 9h4M16 15h4"/>',
    convert: '<path d="M7 7h11l-3-3M17 17H6l3 3"/>',
  };
  function setTask(task) {
    $$('#taskSeg button').forEach((b) => b.setAttribute('aria-checked', String(b.dataset.task === task)));
    if (task === 'ai') qaSel = null;
    else if (!qaSel && QA.length) qaSel = QA[0].id;
    renderQAChips(); renderQAPanel(); refreshColumns();
  }
  $$('#taskSeg button').forEach((b) => (b.onclick = () => setTask(b.dataset.task)));
  function renderQAChips() {
    const box = $('#qaChips');
    box.innerHTML = '';
    QA.forEach((a) => {
      const b = document.createElement('button');
      b.type = 'button'; b.className = 'qa-card'; b.setAttribute('role', 'radio');
      b.setAttribute('aria-checked', String(qaSel === a.id));
      b.innerHTML = `<span class="ic"><svg viewBox="0 0 24 24" aria-hidden="true">${QA_ICONS[a.id] || ''}</svg></span><b></b><small></small>`;
      b.querySelector('b').textContent = a.label;
      b.querySelector('small').textContent = a.short || '';
      b.onclick = () => { qaSel = a.id; renderQAChips(); renderQAPanel(); refreshColumns(); };
      box.appendChild(b);
    });
  }
  function renderQAPanel() {
    const a = QA.find((x) => x.id === qaSel);
    $('#qaPanel').hidden = !a;
    $('#aiPanel').hidden = !!a;
    if (!a) return;
    const n = staged.length;
    const need = a.max_files === a.min_files ? `${a.min_files}` : a.max_files ? `${a.min_files}–${a.max_files}` : `${a.min_files} or more`;
    $('#qaHelp').textContent = `${a.help} Needs ${need} file${need === '1' ? '' : 's'} · you have ${n}.`;
    const box = $('#qaParams');
    const prev = qaParams();
    box.innerHTML = '';
    a.params.forEach((p) => {
      const id = `qa_${p.id}`;
      if (p.show_if) {
        const on = prev[p.show_if] !== undefined ? !!prev[p.show_if] : !!(a.params.find((q) => q.id === p.show_if) || {}).default;
        if (!on) return;
      }
      if (p.type === 'bool') {
        const l = document.createElement('label'); l.className = 'check';
        const i = document.createElement('input'); i.type = 'checkbox'; i.id = id;
        i.checked = prev[p.id] !== undefined ? !!prev[p.id] : !!p.default;
        if (a.params.some((q) => q.show_if === p.id)) i.onchange = () => renderQAPanel();
        l.append(i, ' ' + p.label); box.appendChild(l);
        return;
      }
      const l = document.createElement('label'); l.htmlFor = id; l.textContent = p.label + (p.required || p.type === 'columns' ? '' : ' (optional)');
      box.appendChild(l);
      if (p.type === 'columns') {
        const d = document.createElement('div'); d.className = 'colpick'; d.id = id;
        const chosen = prev[p.id] || p.default || [];
        if (!qaColumns.length) { d.textContent = 'Add a file to choose columns.'; d.className = 'muted small'; }
        qaColumns.forEach((c) => {
          const cl = document.createElement('label');
          const i = document.createElement('input'); i.type = 'checkbox'; i.value = c; i.checked = chosen.includes(c);
          cl.append(i, ' ' + c); d.appendChild(cl);
        });
        box.appendChild(d);
        return;
      }
      const sel = document.createElement('select'); sel.id = id;
      const opts = p.type === 'choice' ? p.choices : [['', p.required ? (qaColumns.length ? 'Choose a column' : 'Add a file first') : '(none)'], ...qaColumns.map((c) => [c, c])];
      opts.forEach(([v, t]) => sel.appendChild(new Option(t, v)));
      sel.value = prev[p.id] !== undefined ? prev[p.id] : (p.default || '');
      box.appendChild(sel);
    });
  }
  function qaParams() {
    const a = QA.find((x) => x.id === qaSel);
    const out = {};
    if (!a) return out;
    a.params.forEach((p) => {
      const el = $(`#qa_${p.id}`);
      if (!el) return;
      if (p.type === 'bool') out[p.id] = el.checked;
      else if (p.type === 'columns') out[p.id] = $$('input:checked', el).map((i) => i.value);
      else out[p.id] = el.value;
    });
    return out;
  }
  let colsReq = 0;
  async function refreshColumns() {
    if (!qaSel) return;
    const ready = staged.filter((f) => f.path || f.b64);
    if (!ready.length) { qaColumns = []; $('#qaCols').textContent = ''; renderQAPanel(); return; }
    const mine = ++colsReq;
    $('#qaCols').textContent = 'Reading columns…';
    try {
      const r = await call('inspect_columns', ready.map((f) => (f.path ? { path: f.path } : { name: f.name, b64: f.b64 })));
      if (mine !== colsReq) return;
      qaColumns = r.columns || [];
      const bad = Object.entries(r.files || {}).filter(([, v]) => v.error).map(([k, v]) => `${k}: ${v.error}`);
      $('#qaCols').textContent = bad.length ? `Could not read ${bad.join('; ')}` : '';
    } catch (e) { qaColumns = []; $('#qaCols').textContent = e.message; }
    renderQAPanel();
  }

  function renderStaged() {
    const box = $('#staged'); box.innerHTML = '';
    staged.forEach((f, i) => {
      const d = document.createElement('div'); d.className = 'file';
      d.innerHTML = `<b></b><span class="muted small"></span><button type="button" aria-label="Remove file">×</button>`;
      d.children[0].textContent = f.name;
      d.children[1].textContent = f.path || f.b64 ? fmtSize(f.size) : 'reading…';
      d.children[2].onclick = () => { staged.splice(i, 1); renderStaged(); };
      box.appendChild(d);
    });
    clearTimeout(renderStaged.t);
    renderStaged.t = setTimeout(() => { if (qaSel) { renderQAPanel(); refreshColumns(); } }, 150);
  }
  const MODE_HINTS = {
    auto: 'Small changes to one workbook are made in place; anything else builds new workbooks.',
    edit: 'Changes your one workbook step by step (a copy, saved as “… - edited”), leaving everything else as it is.',
    build: 'Writes a Python script that creates new workbooks: cleaning, merging, summaries, reports.',
  };
  const jobMode = () => ($('input[name=jobmode]:checked') || {}).value || 'auto';
  $$('input[name=jobmode]').forEach((r) => (r.onchange = () => ($('#modeHint').textContent = MODE_HINTS[jobMode()])));
  $('#modeHint').textContent = MODE_HINTS.auto;
  $$('#examples .chip').forEach((c) => (c.onclick = () => { $('#instr').value = c.dataset.t; $('#instr').focus(); }));
  $('#instr').addEventListener('input', () => { noFileOk = false; notSheetOk = false; dupOk = false; $('#composeMsg').classList.remove('warn'); });
  $('#clearStage').onclick = () => { staged = []; renderStaged(); $('#instr').value = ''; $('#jobName').value = ''; $('#composeMsg').textContent = ''; };
  let sending = false;   // one send at a time: double-clicks are ignored
  let dupOk = false;     // the user chose to add an exact duplicate anyway
  $('#compose').onsubmit = async (e) => {
    e.preventDefault();
    if (sending) return;
    sending = true;
    const btn = $('#send'); const label = btn.textContent;
    btn.disabled = true; btn.textContent = 'Sending…';
    try { await submitJob(); } finally { sending = false; btn.disabled = false; btn.textContent = label; sendLabel(); }
  };
  function dupMessage(err) {
    if (err.data && err.data.duplicate) {
      dupOk = true;
      $('#composeMsg').classList.add('warn');
      $('#composeMsg').textContent = err.message;
      return true;
    }
    return false;
  }
  function sentMessage(r, what) {
    const m = $('#composeMsg'); m.classList.remove('warn');
    m.textContent = r.queued ? `Added ${what} to the queue. It starts as soon as the current job finishes.`
      : $('#runNow').checked ? `Added ${what} and started the agent.` : `Added ${what} to the inbox. It runs at the next check.`;
  }
  let busyJob = '';
  function sendLabel() {
    if (sending) return;
    $('#send').textContent = busyJob ? 'Add to queue' : 'Send to agent';
    $('#send').title = busyJob ? `The agent is busy with “${busyJob}”. New jobs start right after it.` : '';
  }
  async function submitJob() {
    if (staged.some((f) => !f.path && !f.b64)) { $('#composeMsg').textContent = 'Still reading a file, try again in a moment.'; return; }
    const files = staged.map((f) => (f.path ? { path: f.path } : { name: f.name, b64: f.b64 }));
    if (qaSel) {
      const a = QA.find((x) => x.id === qaSel);
      try {
        const r = await call('add_quick_job', qaSel, qaParams(), files, $('#jobName').value.trim(), $('#runNow').checked, dupOk);
        dupOk = false;
        sentMessage(r, `“${a.label}” on ${r.name}`);
        if (!r.queued) $('#composeMsg').textContent += ' Quick actions usually finish in a few seconds.';
        staged = []; renderStaged(); $('#jobName').value = ''; qaColumns = []; renderQAPanel();
        poll();
      } catch (err) { if (!dupMessage(err)) { $('#composeMsg').classList.add('warn'); $('#composeMsg').textContent = err.message; } }
      return;
    }
    const instr = $('#instr').value.trim();
    if (!files.length && !instr) { $('#composeMsg').textContent = 'Drop a file or write what you want built.'; return; }
    if (!files.length && !notSheetOk) {
      let v = null;
      try { v = await call('check_request', instr); } catch (e) { v = null; }
      if (v && v.spreadsheet === false) {
        notSheetOk = true;
        const m = $('#composeMsg');
        m.classList.add('warn');
        m.textContent = `${v.reason} Nothing was sent and no AI credit was used. Try: “${v.examples[0]}” — or press Send again to send it anyway.`;
        return;
      }
    }
    const needsData = /\b(files?|sheets?|spreadsheets?|workbooks?|data|rows?|columns?|records?|sales|customers?|combine|merge|consolidat\w*|clean|analy[sz]\w*|compare|my|this|these|inbox)\b/i;
    if (!files.length && needsData.test(instr) && !noFileOk) {
      noFileOk = true;
      $('#composeMsg').textContent = 'No spreadsheet is attached. Without a file the agent can only build a new workbook from your words (it will not see any of your files). Drop your file(s) above, or press Send again to continue without one.';
      $('#composeMsg').classList.add('warn');
      return;
    }
    noFileOk = false; $('#composeMsg').classList.remove('warn');
    try {
      const mode = notSheetOk && !files.length && jobMode() === 'auto' ? 'build' : jobMode();  // "send anyway"
      const r = await call('add_job', files, instr, $('#jobName').value.trim(), $('#runNow').checked, mode, dupOk);
      notSheetOk = false; dupOk = false;
      sentMessage(r, `“${r.name}”`);
      staged = []; renderStaged(); $('#instr').value = ''; $('#jobName').value = '';
      poll();
    } catch (err) { if (!dupMessage(err)) $('#composeMsg').textContent = err.message; }
  }
  $('#runNowBtn').onclick = runNow; $('#aRun').onclick = runNow;
  $('#aStop').onclick = () => call('stop').then(() => toast('Stopping after the current step…'));
  function runNow() { call('run_now').then((r) => r.message && toast(r.message)).catch((e) => toast(e.message, 'error')); }
  window.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.metaKey || e.ctrlKey) && document.activeElement?.id === 'instr') $('#compose').requestSubmit(); });

  // ---------- status polling ----------
  async function poll() {
    let st;
    try { st = await call('status', lastLog, lastEvent); } catch (e) { return; }
    const waited = st.running && st.current?.step_started ? Math.max(0, Math.round(st.now - st.current.step_started)) : 0;
    const waitTxt = waited >= 10 ? ` · ${waited >= 60 ? Math.floor(waited / 60) + 'm ' : ''}${waited % 60}s` : '';
    const a = (saved || S).automation;
    const el = $('#agentState');
    let cls = 'idle', txt = 'Idle';
    if (st.running) { cls = 'busy'; txt = st.current?.job ? `Working: ${st.current.job}` : 'Checking inbox'; }
    else if (st.last_error) { cls = 'err'; txt = 'Needs attention'; }
    else if (!a.auto_run) { cls = 'off'; txt = 'Automatic checks off'; }
    el.className = 'state ' + cls; el.querySelector('span').textContent = txt;
    $('#nextRun').textContent = st.running ? `${st.current?.step || ''}${waitTxt}` :
      st.next_run ? `· next ${fmtTime(st.next_run)}${st.in_hours ? '' : ' (outside hours)'}` : '';
    const ready = st.queue.filter((j) => j.state === 'ready').length, waiting = st.queue.filter((j) => j.state !== 'ignored').length;
    $('#sQueue').textContent = waiting; $('#sQueueB').textContent = ready ? `${ready} ready` : '';
    const rq = $('#rQueue'); rq.hidden = !waiting; rq.textContent = waiting;
    renderError(st.last_error, st.last_error_fix);
    busyJob = st.running ? (st.current?.job || 'the inbox') : '';
    sendLabel();

    const q = $('#queue');
    q.innerHTML = st.queue.length ? '' : '<li class="empty-li">Nothing waiting. Drop a file above.</li>';
    st.queue.forEach((j) => {
      const li = document.createElement('li');
      li.innerHTML = '<div class="grow"><b></b><span></span></div><span class="pill"></span>';
      li.querySelector('b').textContent = j.name; li.querySelector('.grow span').textContent = j.kind;
      const p = li.querySelector('.pill'); p.textContent = j.state === 'copying' ? 'waiting' : j.state; p.classList.add(j.state);
      q.appendChild(li);
    });

    const now = $('#nowCard');
    now.innerHTML = '';
    const b = document.createElement('b');
    b.textContent = st.running ? `${st.current?.job || 'Checking the inbox'} — ${st.current?.step || ''}${st.current?.attempt ? ` (attempt ${st.current.attempt})` : ''}${waitTxt}` :
      st.last_run ? `Idle. Last run ${fmtTime(st.last_run)}.` : 'Idle.';
    now.appendChild(b);

    if (st.logs.length) {
      const box = $('#log');
      const stick = box.scrollTop + box.clientHeight >= box.scrollHeight - 30;
      st.logs.forEach((l) => {
        const d = document.createElement('div'); d.className = l.level;
        const t = document.createElement('time'); t.textContent = new Date(l.t * 1000).toLocaleTimeString();
        d.append(t, l.msg); box.appendChild(d);
        lastLog = Math.max(lastLog, l.t);
      });
      while (box.childElementCount > 800) box.firstElementChild.remove();
      if (stick) box.scrollTop = box.scrollHeight;
    }
    st.events.forEach((ev) => {
      lastEvent = Math.max(lastEvent, ev.id);
      if ((saved || S).automation.notify_when_done || ev.kind === 'error') toast(ev.text, ev.kind, ev.folder);
      if (ev.kind === 'done' || ev.kind === 'failed' || ev.kind === 'skipped') { loadRecent(); if ($('#v-jobs').classList.contains('on')) loadJobs(); }
    });
  }

  let errShown = null;
  function renderError(msg, fix) {
    const key = JSON.stringify([msg, fix]);
    if (key === errShown) return;  // don't rebuild while the user may be clicking
    errShown = key;
    const box = $('#errBanner');
    box.hidden = !msg;
    box.replaceChildren();
    if (!msg) return;
    const p = document.createElement('span'); p.textContent = `Last run stopped: ${msg}`; box.appendChild(p);
    if (fix && fix.kind === 'model') {
      if (fix.model) {
        const b = document.createElement('button'); b.className = 'btn small primary'; b.type = 'button';
        b.textContent = `Switch to ${fix.model} and retry`;
        b.onclick = async () => {
          b.disabled = true;
          try {
            const r = await call('switch_model', fix.model);
            saved = clone(r.settings); S = clone(r.settings); fillForm(); markDirty(); showModel();
            toast(`Now using ${fix.model}. Running the inbox again…`);
          } catch (e) { toast(e.message, 'error'); b.disabled = false; }
        };
        box.appendChild(b);
      }
      const c = document.createElement('button'); c.className = 'btn small'; c.type = 'button';
      c.textContent = 'Choose a model';
      c.onclick = () => { go('settings', 'ai'); setTimeout(() => $('#loadModels').click(), 300); };
      box.appendChild(c);
    }
  }

  // ---------- jobs ----------
  async function loadRecent() {
    const r = await call('jobs').catch(() => null); if (!r) return;
    const ul = $('#recent'); ul.innerHTML = r.jobs.length ? '' : '<li class="empty-li">No results yet.</li>';
    r.jobs.slice(0, 5).forEach((j) => ul.appendChild(jobLi(j, () => { go('jobs'); openJob(j.id); })));
    const today = new Date(); const iso = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
    const done = r.jobs.filter((j) => j.status === 'done'), failed = r.jobs.filter((j) => j.status === 'failed');
    $('#sDone').textContent = done.length; $('#sDoneB').textContent = done.filter((j) => j.date === iso).length ? `${done.filter((j) => j.date === iso).length} today` : '';
    $('#sFailed').textContent = failed.length; $('#sFailedB').textContent = failed.filter((j) => j.date === iso).length ? `${failed.filter((j) => j.date === iso).length} today` : '';
  }
  function jobLi(j, onclick) {
    const li = document.createElement('li');
    li.innerHTML = '<div class="grow"><b></b><span></span></div><span class="pill"></span>';
    li.querySelector('b').textContent = j.name;
    li.querySelector('.grow span').textContent = `${dmy(j.date)} ${j.time || ''} · ${j.summary || j.files.join(', ')}`;
    const p = li.querySelector('.pill'); p.textContent = j.status; p.classList.add(j.status);
    li.tabIndex = 0; li.style.cursor = 'pointer'; li.dataset.id = j.id;
    li.onclick = onclick; li.onkeydown = (e) => e.key === 'Enter' && onclick();
    return li;
  }
  async function loadJobs() {
    const r = await call('jobs').catch((e) => toast(e.message, 'error')); if (!r) return;
    const ul = $('#jobList'); ul.innerHTML = r.jobs.length ? '' : '<li class="empty-li">No jobs yet.</li>';
    r.jobs.forEach((j) => { const li = jobLi(j, () => openJob(j.id)); if (j.id === currentJob) li.classList.add('on'); ul.appendChild(li); });
    $('#runLog').innerHTML = r.log.map((l) => `<tr><td>${esc(dmy(l.date))}</td><td>${esc(l.time)}</td><td>${esc(l.job)}</td><td><span class="pill ${esc(l.status)}">${esc(l.status)}</span></td><td>${esc(l.summary)}</td></tr>`).join('') ||
      '<tr><td colspan="5" class="muted">No runs yet.</td></tr>';
    if (!currentJob && r.jobs[0]) openJob(r.jobs[0].id);
  }
  async function openJob(id) {
    currentJob = id;
    $$('#jobList li').forEach((li) => li.classList.toggle('on', li.dataset.id === id));
    const box = $('#jobDetail'); box.innerHTML = '<p class="muted">Loading…</p>';
    let d; try { d = await call('job_detail', id); } catch (e) { box.textContent = e.message; return; }
    box.innerHTML = `<div class="card-h"><h2></h2><div class="row gap"><button class="btn small" data-act="folder">Open folder</button></div></div><div class="files"></div><div class="doc"></div><div class="scripts"></div>`;
    box.querySelector('h2').textContent = id.split('/')[1];
    box.querySelector('[data-act=folder]').onclick = () => call('open_path', d.folder).catch((e) => toast(e.message, 'error'));
    const files = box.querySelector('.files');
    d.files.forEach((f) => {
      const row = document.createElement('div'); row.className = 'file';
      row.innerHTML = '<b></b><span class="muted small"></span><button type="button" class="btn small">Open</button><button type="button" class="btn small ghost">Show</button>';
      row.children[0].textContent = f.name; row.children[1].textContent = fmtSize(f.size);
      row.children[2].onclick = () => call('open_path', f.path).catch((e) => toast(e.message, 'error'));
      row.children[3].onclick = () => call('reveal', f.path).catch((e) => toast(e.message, 'error'));
      files.appendChild(row);
    });
    box.querySelector('.doc').innerHTML = md(d.doc || '_No report._');
    const sc = box.querySelector('.scripts');
    if (d.steps && d.steps.length) {
      const det = document.createElement('details');
      det.innerHTML = '<summary></summary><ol class="steps"></ol>';
      det.querySelector('summary').textContent = `Edit steps the AI took (${d.steps.length})`;
      const ol = det.querySelector('ol');
      d.steps.forEach((st) => {
        const li = document.createElement('li');
        const b = document.createElement('b'); b.textContent = st.tool + ' ';
        const c = document.createElement('code'); c.textContent = st.args.length > 300 ? st.args.slice(0, 300) + '…' : st.args;
        const r = document.createElement('div'); r.textContent = '→ ' + st.result.split('\n')[0];
        if (st.result.startsWith('ERROR')) r.className = 'err';
        li.append(b, c, r); ol.appendChild(li);
      });
      sc.appendChild(det);
    }
    d.scripts.forEach((s) => {
      const det = document.createElement('details');
      det.innerHTML = '<summary></summary><pre class="code"></pre>';
      det.querySelector('summary').textContent = `AI script: ${s.name}`;
      det.querySelector('pre').textContent = s.text;
      sc.appendChild(det);
    });
  }
  $('#jRefresh').onclick = loadJobs;

  function md(src) {
    const lines = esc(src).split('\n'); let out = '', inCode = false, inList = false;
    const inline = (t) => t.replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/(^|\W)_([^_]+)_(?=\W|$)/g, '$1<i>$2</i>');
    for (const l of lines) {
      if (l.startsWith('```')) { if (inList) { out += '</ul>'; inList = false; } out += inCode ? '</pre>' : '<pre>'; inCode = !inCode; continue; }
      if (inCode) { out += l + '\n'; continue; }
      const li = l.match(/^\s*[-*] (.*)/);
      if (li) { if (!inList) { out += '<ul>'; inList = true; } out += `<li>${inline(li[1])}</li>`; continue; }
      if (inList) { out += '</ul>'; inList = false; }
      const h = l.match(/^(#{1,3}) (.*)/);
      if (h) out += `<h${h[1].length}>${inline(h[2])}</h${h[1].length}>`;
      else if (l.trim()) out += `<p>${inline(l)}</p>`;
    }
    if (inList) out += '</ul>'; if (inCode) out += '</pre>';
    return out;
  }

  // ---------- dashboard ----------
  async function loadDash() {
    const d = await call('dashboard').catch((e) => toast(e.message, 'error')); if (!d) return;
    $('#dEmpty').hidden = d.available; $('#dBody').hidden = !d.available;
    if (!d.available) { $('#dTitle').textContent = 'Dashboard'; $('#dLede').textContent = 'The newest sales-style job appears here.'; return; }
    const top = d.regions[0], tc = d.customers[0];
    $('#dTitle').textContent = `${top.name} led with ${pct(top.share)} of sales`;
    $('#dLede').textContent = `Job “${d.job}”: ${dmy(d.first_date)} to ${dmy(d.last_date)}, ${d.orders} orders, ${money(d.total)} in total.`;
    $('#kTotal').textContent = money(d.total); $('#kPeriod').textContent = `${dmy(d.first_date)} – ${dmy(d.last_date)}`;
    $('#kOrders').textContent = d.orders.toLocaleString(); $('#kUnits').textContent = d.units != null ? `${Math.round(d.units).toLocaleString()} units` : '';
    $('#kRegion').textContent = top.name; $('#kRegionS').textContent = `${money(top.sales)} · ${pct(top.share)}`;
    $('#kCust').textContent = tc.name; $('#kCustS').textContent = `${money(tc.sales)} · ${tc.orders} orders`;
    const mx = Math.max(...d.months.map((m) => m.sales), 1);
    $('#dMonths').innerHTML = d.months.map((m) => {
      const lbl = new Date(m.month + '-01T00:00:00Z').toLocaleString('en', { month: 'short', timeZone: 'UTC' });
      return `<div class="col${m.sales === mx ? ' top' : ''}" title="${esc(money(m.sales))} · ${m.orders} orders"><em>${esc(money(m.sales))}</em><i style="height:${(m.sales / mx) * 76}%"></i><span>${esc(lbl)}</span></div>`;
    }).join('');
    const rx = Math.max(...d.regions.map((r) => r.sales), 1);
    $('#dRegions').innerHTML = d.regions.map((r) => `<div class="bar" title="${r.orders} orders"><span>${esc(r.name)}</span><div class="track"><i style="width:${(r.sales / rx) * 50}%"></i><em>${esc(money(r.sales))} · ${pct(r.share)}</em></div></div>`).join('');
    $('#dCust').innerHTML = d.customers.map((c, i) => `<tr><td>${i + 1}</td><td>${esc(c.name)}</td><td class="num">${c.orders}</td><td class="num">${esc(money(c.sales))}</td><td class="num">${pct(c.share)}</td></tr>`).join('');
    $('#dSource').textContent = `From ${d.workbook}, Data sheet.`;
  }
  $('#dRefresh').onclick = loadDash;

  // ---------- help ----------
  const helpSecs = $$('.hsec');
  $$('#helpToc a').forEach((a) => (a.onclick = (e) => { e.preventDefault(); $('#h-' + a.dataset.h).scrollIntoView({ block: 'start', behavior: 'smooth' }); }));
  $('#helpSearch').addEventListener('input', (e) => {
    const q = e.target.value.trim().toLowerCase();
    let shown = 0;
    helpSecs.forEach((sec) => {
      const hit = !q || sec.textContent.toLowerCase().includes(q);
      sec.hidden = !hit;
      shown += hit;
      const link = $(`#helpToc a[data-h="${sec.id.slice(2)}"]`);
      if (link) link.hidden = !hit;
    });
    $('#helpNone').hidden = shown > 0;
  });

  // ---------- top bar ----------
  function tick() {
    const d = new Date();
    const day = d.toLocaleDateString('en-GB', { weekday: 'long', day: 'numeric', month: 'short', year: 'numeric' });
    const t = d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
    $('#clock').innerHTML = `${esc(day)} · <b>${esc(t)}</b>`;
  }
  tick(); setInterval(tick, 15000);
  $('#rRun').onclick = runNow;
  $('#rStop').onclick = () => call('stop').then(() => toast('Stopping after the current step…'));
  function showModel() {
    const ai = (saved || S).ai;
    $('#sModel').textContent = ai.model || '—'; $('#sModel').title = ai.model || '';
    $('#sModelB').textContent = (B.providers[ai.provider] || {}).label?.replace(' (custom)', '') || '';
  }

  // ---------- start ----------
  async function start(a, via) {
    if (api) return;  // already started (ready event and polling can both fire)
    api = a;
    window.__diag.started = true; window.__diag.via = via || '';
    try { B = await call('bootstrap'); } catch (e) { document.body.textContent = 'Could not start: ' + e.message; return; }
    window.__diag.bootstrapped = true;
    saved = clone(B.settings); S = clone(B.settings);
    fillStatic(); fillForm(); updateBanners(); showModel();
    try { QA = (await call('quick_actions')).actions || []; } catch (e) { QA = []; }
    renderQAChips(); renderQAPanel();
    loadRecent();
    poll(); polling = setInterval(poll, 1500);
  }
  // The app's functions appear on window.pywebview.api. Start on the ready event, and also
  // poll for them: on Windows the event can fire before this script is listening.
  const ready = () => window.pywebview && window.pywebview.api && typeof window.pywebview.api.bootstrap === 'function';
  if (ready()) start(window.pywebview.api, 'immediate');
  else {
    window.addEventListener('pywebviewready', () => { if (ready()) start(window.pywebview.api, 'event'); });
    const t0 = Date.now();
    const poll = setInterval(() => {
      if (api) { clearInterval(poll); return; }
      if (ready()) { clearInterval(poll); start(window.pywebview.api, 'poll'); }
      else if (Date.now() - t0 > 60000) { clearInterval(poll); }
    }, 250);
  }
  setTimeout(() => { if (!api && window.ExcelAgentDemo) start(window.ExcelAgentDemo()); }, 800);
}
