"""The single page served by `python -m docx_html serve`."""

PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>docx-html converter</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{--ink:#18181b;--muted:#5b5b66;--line:#dcdce2;--bg:#f3f3f6;--card:#fff;
  --brand:#1d4ed8;--brand-ink:#fff;--ok:#166534;--ok-bg:#dcfce7;--bad:#991b1b;--bad-bg:#fee2e2}
*{box-sizing:border-box}
body{font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;margin:0;background:var(--bg);color:var(--ink)}
header.top{background:var(--card);border-bottom:1px solid var(--line);padding:14px 24px;
  display:flex;align-items:center;gap:24px;flex-wrap:wrap}
header.top h1{font-size:18px;margin:0}
header.top p{margin:0;color:var(--muted);font-size:13px}
.tabs{display:inline-flex;background:var(--bg);border:1px solid var(--line);border-radius:10px;padding:4px;margin-left:auto}
.tabs button{font:inherit;font-weight:600;border:0;background:none;color:var(--muted);
  padding:8px 18px;border-radius:7px;cursor:pointer}
.tabs button[aria-selected=true]{background:var(--brand);color:var(--brand-ink)}
.tabs button:focus-visible,.btn:focus-visible,.drop:focus-within{outline:3px solid #93c5fd;outline-offset:2px}
.work{display:grid;grid-template-columns:380px 1fr;gap:20px;padding:20px 24px;max-width:1500px;margin:0 auto}
@media(max-width:900px){.work{grid-template-columns:1fr}}
.panel{background:var(--card);border:1px solid var(--line);border-radius:12px}
.step{padding:18px 20px}
.step+.step{border-top:1px solid var(--line)}
.step h2{font-size:15px;margin:0 0 4px;display:flex;align-items:center;gap:10px}
.num{flex:none;width:24px;height:24px;border-radius:50%;background:var(--ink);color:#fff;
  font-size:13px;display:inline-flex;align-items:center;justify-content:center}
.step p{margin:0 0 12px;color:var(--muted);font-size:14px}
.drop{display:flex;flex-direction:column;align-items:center;gap:10px;border:2px dashed #9a9aa6;
  border-radius:10px;padding:22px 14px;text-align:center;color:var(--muted);font-size:14px}
.drop.over{border-color:var(--brand);background:#eff6ff}
.drop input{position:absolute;opacity:0;width:1px;height:1px}
.btn{display:inline-flex;align-items:center;justify-content:center;font:inherit;font-weight:600;
  border-radius:8px;padding:9px 16px;cursor:pointer;text-decoration:none;border:1px solid var(--brand);
  background:var(--brand);color:var(--brand-ink)}
.btn.secondary{background:var(--card);color:var(--brand)}
.btn.block{display:flex;width:100%;margin-top:8px}
.empty{color:var(--muted);font-size:14px;margin:0}
.file{font-weight:600;word-break:break-all;margin:0 0 8px}
.badge{display:inline-block;border-radius:999px;padding:3px 10px;font-size:13px;font-weight:600;margin-bottom:10px}
.badge.ok{background:var(--ok-bg);color:var(--ok)} .badge.bad{background:var(--bad-bg);color:var(--bad)}
.error{background:var(--bad-bg);color:var(--bad);border-radius:8px;padding:10px 12px;font-size:14px;margin:0}
details{margin-top:14px;font-size:13px} summary{cursor:pointer;color:var(--muted)}
pre{background:#fafafb;border:1px solid var(--line);border-radius:8px;padding:10px;font-size:12px;
  overflow:auto;margin:8px 0 0;white-space:pre-wrap}
.preview{display:flex;flex-direction:column;min-height:78vh;overflow:hidden}
.preview header{padding:12px 18px;border-bottom:1px solid var(--line)}
.preview .eyebrow{font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:var(--muted);margin:0}
.preview h2{font-size:16px;margin:2px 0 0;word-break:break-all}
.preview .what{margin:2px 0 0;color:var(--muted);font-size:13px}
.preview iframe{flex:1;width:100%;border:0;background:#e8e8e8}
.preview .placeholder{flex:1;display:flex;align-items:center;justify-content:center;text-align:center;
  color:var(--muted);padding:40px;font-size:14px}
.choice{border:0;margin:0;padding:0;display:grid;gap:8px}
.choice legend{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0)}
.choice label{display:flex;gap:10px;align-items:flex-start;border:1px solid var(--line);border-radius:10px;
  padding:10px 12px;cursor:pointer;font-size:14px;color:var(--muted)}
.choice label:has(input:checked){border-color:var(--brand);background:#eff6ff}
.choice input{margin-top:3px;accent-color:var(--brand)}
.choice strong{display:block;color:var(--ink)}
.chosen{margin:10px 0 0;font-size:14px;font-weight:600;word-break:break-all;color:var(--ink)}
.btn:disabled{opacity:.45;cursor:not-allowed}
.field{width:100%;font:inherit;font-size:14px;border:1px solid #9a9aa6;border-radius:8px;padding:8px 10px;background:#fff;color:var(--ink)}
textarea.field{resize:vertical;min-height:70px} textarea.code{font:12px/1.5 ui-monospace,Consolas,monospace;min-height:130px}
.field:focus-visible,.hits button:focus-visible{outline:3px solid #93c5fd;outline-offset:1px}
.label{display:block;font-size:13px;font-weight:600;margin:12px 0 4px}
.row{display:flex;gap:8px;margin-top:8px} .row .btn{flex:1;padding:8px 10px} .row .field{flex:1;min-width:0}
.hits{max-height:180px;overflow:auto;margin-top:8px}
.hits button{display:block;width:100%;text-align:left;font:inherit;font-size:13px;border:0;border-bottom:1px solid var(--line);
  background:none;color:var(--ink);padding:6px 4px;cursor:pointer}
.hits button:hover{background:#eff6ff}
.hits b,.change b{font-family:ui-monospace,Consolas,monospace;color:var(--brand)}
@media(min-width:901px){#work-ids .preview{position:sticky;top:16px;height:calc(100vh - 32px);min-height:0}}
.box{border:1px solid var(--brand);background:#eff6ff;border-radius:10px;padding:12px;margin-top:10px}
.step .note{font-size:13px;margin:8px 0 0}
.change{border:1px solid var(--line);border-radius:8px;padding:8px 10px;margin-top:8px;font-size:13px;overflow-wrap:anywhere}
.change .old{color:var(--bad)} .change .new{color:var(--ok)} .change div{white-space:pre-wrap;margin-top:4px}
[hidden]{display:none!important}
</style></head><body>
<header class="top">
  <div><h1>docx-html converter</h1><p>Runs on this computer only. Files on this page are not stored or sent anywhere.</p></div>
  <div class="tabs" role="tablist" aria-label="Conversion direction">
    <button role="tab" id="tab-docx" aria-controls="work-docx" aria-selected="true">Word &rarr; HTML</button>
    <button role="tab" id="tab-html" aria-controls="work-html" aria-selected="false">HTML &rarr; Word</button>
    <button role="tab" id="tab-ids" aria-controls="work-ids" aria-selected="false">Edit by IDs</button>
  </div>
  <a class="btn secondary" href="/chat">AI chat</a>
</header>

<div class="work" id="work-docx" role="tabpanel" aria-labelledby="tab-docx">
  <div class="panel">
    <section class="step"><h2><span class="num">1</span>Choose the kind of HTML</h2>
      <fieldset class="choice"><legend>Kind of HTML</legend>
        <label><input type="radio" name="mode" value="plain" checked>
          <span><strong>Plain HTML</strong>Only HTML and CSS, nothing else. Best for editing or for giving to an AI model. Turning it back into Word needs a Word file to copy the look from.</span></label>
        <label><input type="radio" name="mode" value="exact">
          <span><strong>Exact copy</strong>Carries the whole Word file inside the HTML. Turns back into an identical document on its own.</span></label>
      </fieldset>
    </section>
    <section class="step"><h2><span class="num">2</span>Choose a Word document</h2>
      <p>It is converted to one HTML file.</p>
      <label class="drop"><span>Drop a .docx file here, or</span>
        <span class="btn secondary">Choose Word file</span>
        <input type="file" accept=".docx,.docm,.doc,.rtf,.odt" aria-label="Word document to convert"></label>
    </section>
    <section class="step"><h2><span class="num">3</span>Your HTML file</h2>
      <div class="result" aria-live="polite"><p class="empty">Nothing converted yet.</p></div>
    </section>
  </div>
  <div class="panel preview">
    <header><p class="eyebrow">Preview of the HTML result</p>
      <h2>No file yet</h2><p class="what">After you choose a Word document, the converted HTML is shown here as a browser displays it.</p></header>
    <div class="placeholder">The converted document will appear here.</div>
    <iframe title="Preview of the converted HTML" hidden></iframe>
  </div>
</div>

<div class="work" id="work-html" role="tabpanel" aria-labelledby="tab-html" hidden>
  <div class="panel">
    <section class="step"><h2><span class="num">1</span>Choose an HTML file</h2>
      <p>Plain HTML from this tool, HTML written by hand or by an AI model, or an exact-copy file.</p>
      <label class="drop" id="drop-html"><span>Drop an .html file here, or</span>
        <span class="btn secondary">Choose HTML file</span>
        <input type="file" accept=".html,.htm" aria-label="HTML file to convert"></label>
      <p class="chosen" id="chosen-html" hidden></p>
    </section>
    <section class="step"><h2><span class="num">2</span>Choose the Word file to copy the look from</h2>
      <p>Its header, footer, page setup, styles and numbering are used as they are. Only the text comes from the HTML. Not needed for an exact-copy file.</p>
      <label class="drop" id="drop-template"><span>Drop a .docx file here, or</span>
        <span class="btn secondary">Choose Word file</span>
        <input type="file" accept=".docx,.docm,.dotx" aria-label="Word file to copy the look from"></label>
      <p class="chosen" id="chosen-template" hidden></p>
    </section>
    <section class="step"><h2><span class="num">3</span>Your Word document</h2>
      <button class="btn block" id="make-docx" disabled>Create Word document</button>
      <div class="result" aria-live="polite" style="margin-top:12px"><p class="empty">Choose an HTML file first.</p></div>
    </section>
  </div>
  <div class="panel preview">
    <header><p class="eyebrow">Preview of the HTML you uploaded</p>
      <h2>No file yet</h2><p class="what">After you choose an HTML file, it is shown here so you can see what goes into the Word document.</p></header>
    <div class="placeholder">The HTML you upload will appear here.</div>
    <iframe title="Preview of the uploaded HTML" hidden></iframe>
  </div>
</div>

<div class="work" id="work-ids" role="tabpanel" aria-labelledby="tab-ids" hidden>
  <div class="panel">
    <section class="step"><h2><span class="num">1</span>Choose a Word document</h2>
      <p>Only the blocks you edit are changed. Everything else stays exactly as it is.</p>
      <label class="drop"><span>Drop a .docx file here, or</span>
        <span class="btn secondary">Choose Word file</span>
        <input type="file" accept=".docx,.docm" aria-label="Word document to edit"></label>
      <p class="chosen" id="ids-file" hidden></p>
      <div id="ids-problem" aria-live="polite" style="margin-top:10px"></div>
    </section>
    <div id="ids-steps" hidden>
    <section class="step"><h2><span class="num">2</span>Choose the part to work on</h2>
      <label class="label" for="ids-section">Section</label>
      <select class="field" id="ids-section"></select>
      <label class="label" for="ids-find">Find text</label>
      <form class="row" id="ids-find-form" style="margin:0"><input class="field" id="ids-find" placeholder="30 days">
        <button class="btn secondary" style="flex:none">Find</button></form>
      <div class="hits" id="ids-hits" aria-live="polite"></div>
    </section>
    <section class="step"><h2><span class="num">3</span>Make the edits</h2>
      <p><strong>By hand:</strong> click a block in the preview.</p>
      <div class="box" id="ids-block" hidden>
        <strong id="ids-block-name"></strong>
        <p class="note" id="ids-block-note" hidden></p>
        <textarea class="field code" id="ids-block-html" aria-label="HTML of the block"></textarea>
        <div class="row"><button class="btn" id="ids-replace">Replace</button>
          <button class="btn secondary" id="ids-insert">Add as new below</button>
          <button class="btn secondary" id="ids-delete">Delete</button></div>
      </div>
      <p style="margin-top:14px"><strong>With an AI model:</strong> say what to change, copy the prompt into the model, and paste its answer below.</p>
      <textarea class="field" id="ids-request" aria-label="What should change" placeholder="Change the payment period from 30 to 45 days."></textarea>
      <button class="btn secondary block" id="ids-copy">Copy prompt</button>
      <p class="note" id="ids-size" aria-live="polite"></p>
      <label class="label" for="ids-edits">Edits (JSON)</label>
      <textarea class="field code" id="ids-edits" spellcheck="false" placeholder="The model's answer, or edits made by hand"></textarea>
    </section>
    <section class="step"><h2><span class="num">4</span>Check and apply</h2>
      <button class="btn block" id="ids-apply" disabled>Apply edits</button>
      <div class="result" aria-live="polite" style="margin-top:12px"><p class="empty">No edits yet.</p></div>
    </section>
    </div>
  </div>
  <div class="panel preview">
    <header><p class="eyebrow">Document with block IDs</p>
      <h2>No file yet</h2><p class="what">After you choose a Word document, its blocks are shown here with their IDs.</p></header>
    <div class="placeholder">The document will appear here.</div>
    <iframe title="Document with block IDs" sandbox="allow-same-origin" hidden></iframe>
  </div>
</div>

<script>
const $ = (root, sel) => root.querySelector(sel);
const stem = name => name.replace(/\.[^.]+$/, '');
function el(tag, props, ...kids){
  const node = Object.assign(document.createElement(tag), props || {});
  node.append(...kids); return node;
}
function download(blob, name, label){
  return el('a', {href: URL.createObjectURL(blob), download: name, className: 'btn block', textContent: label});
}

// tabs
const tabs = [...document.querySelectorAll('[role=tab]')];
function select(tab){
  tabs.forEach(t => {
    const on = t === tab;
    t.setAttribute('aria-selected', on);
    document.getElementById(t.getAttribute('aria-controls')).hidden = !on;
  });
}
tabs.forEach(t => t.addEventListener('click', () => select(t)));

function showPreview(work, title, what, html){
  const pane = $(work, '.preview');
  $(pane, 'h2').textContent = title;
  $(pane, '.what').textContent = what;
  $(pane, '.placeholder').hidden = true;
  const frame = $(pane, 'iframe'); frame.hidden = false; frame.srcdoc = html;
}

function dropzone(drop, onFile){
  const input = $(drop, 'input');
  input.addEventListener('change', () => { if (input.files[0]) onFile(input.files[0]); input.value = ''; });
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('over');
    if (e.dataTransfer.files[0]) onFile(e.dataTransfer.files[0]); });
}
function framed(head, ...rest){        // 8-byte length of the first piece, then all pieces
  const first = new Blob([head]), size = new DataView(new ArrayBuffer(8));
  size.setBigUint64(0, BigInt(first.size));
  return new Blob([size, first, ...rest]);
}
async function post(path, body){
  const r = await fetch(path, {method: 'POST', body});
  if (!r.ok) throw new Error(await r.text());
  return r;
}
function fail(result, name, e){
  result.replaceChildren(el('p', {className: 'error', textContent: 'Could not convert ' + name + '. ' + e.message}));
}

// Word -> HTML
(() => {
  const work = document.getElementById('work-docx'), result = $(work, '.result');
  let last = null;
  async function run(file){
    last = file;
    const plain = $(work, 'input[name=mode]:checked').value === 'plain';
    result.replaceChildren(el('p', {className: 'empty', textContent: 'Converting ' + file.name + '…'}));
    try {
      const r = await post('/api/to-html?name=' + encodeURIComponent(file.name) + (plain ? '&mode=plain' : ''), file);
      const data = await r.json();
      const outName = stem(file.name) + (plain ? '.plain.html' : '.html');
      const blob = new Blob([data.html], {type: 'text/html'});
      const kids = [el('p', {className: 'file', textContent: outName})];
      if (plain) {
        kids.push(el('span', {className: 'badge ok', textContent: 'Plain HTML: no document data inside'}));
      } else {
        kids.push(data.lossless
          ? el('span', {className: 'badge ok', textContent: 'Exact copy: converts back to an identical document'})
          : el('span', {className: 'badge bad', textContent: data.differences.length + ' difference(s) when converted back'}));
      }
      kids.push(download(blob, outName, 'Download HTML file'),
        el('a', {href: URL.createObjectURL(blob), target: '_blank', rel: 'noopener',
                 className: 'btn secondary block', textContent: 'Open preview in a new tab'}));
      if (plain && data.notes.length) kids.push(el('details', {open: true},
        el('summary', {textContent: data.notes.length + ' kind(s) of content could not be shown as plain HTML'}),
        el('pre', {textContent: data.notes.join('\n')})));
      if (plain) kids.push(el('p', {className: 'empty', style: 'margin-top:12px',
        textContent: 'To turn it back into Word, use the HTML → Word tab with this HTML and ' + file.name + '.'}));
      if (!plain) kids.push(el('details', null, el('summary', {textContent: 'Technical details'}),
        el('pre', {textContent: data.coverage + (data.differences.length ? '\n\n' + data.differences.join('\n') : '')})));
      result.replaceChildren(...kids);
      showPreview(work, outName, 'Converted from ' + file.name + '. This is how the HTML looks in a browser.'
        + (plain ? ' The header and footer stay in the Word file and are not shown.' : ''), data.html);
    } catch (e) { fail(result, file.name, e); }
  }
  dropzone($(work, '.drop'), run);
  work.querySelectorAll('input[name=mode]').forEach(r => r.addEventListener('change', () => { if (last) run(last); }));
})();

// HTML -> Word
(() => {
  const work = document.getElementById('work-html'), result = $(work, '.result');
  const button = document.getElementById('make-docx');
  let html = null, template = null;
  function chosen(id, label, file){
    const p = document.getElementById(id); p.hidden = false; p.textContent = label + file.name;
  }
  dropzone(document.getElementById('drop-html'), async file => {
    html = file; chosen('chosen-html', 'HTML: ', file); button.disabled = false;
    result.replaceChildren(el('p', {className: 'empty', textContent: 'Ready. Press “Create Word document”.'}));
    showPreview(work, file.name, 'This is the HTML that will be written into the Word document.', await file.text());
  });
  dropzone(document.getElementById('drop-template'), file => {
    template = file; chosen('chosen-template', 'Look copied from: ', file);
  });
  button.addEventListener('click', async () => {
    result.replaceChildren(el('p', {className: 'empty', textContent: 'Creating the Word document…'}));
    try {
      let path = '/api/to-docx?name=' + encodeURIComponent(html.name), body = html;
      if (template) {
        body = framed(html, template);
        path += '&template=' + encodeURIComponent(template.name);
      }
      const r = await post(path, body);
      const warnings = JSON.parse(decodeURIComponent(r.headers.get('X-Warnings') || '%5B%5D'));
      const outName = stem(html.name).replace(/\.plain$/, '') + '.docx';
      const kids = [el('p', {className: 'file', textContent: outName}),
        el('span', {className: 'badge ok', textContent: 'Word document ready'}),
        download(await r.blob(), outName, 'Download Word document')];
      if (warnings.length) kids.push(el('details', {open: true},
        el('summary', {textContent: warnings.length + ' item(s) in the HTML were not understood and were left out'}),
        el('pre', {textContent: warnings.join('\n')})));
      result.replaceChildren(...kids);
    } catch (e) { fail(result, html.name, e); }
  });
})();

// Edit by IDs
(() => {
  const work = document.getElementById('work-ids'), result = $(work, '.result');
  const id = name => document.getElementById('ids-' + name);
  const frame = $(work, 'iframe'), edits = id('edits');
  let file = null, data = null, block = null, wanted = null, turn = 0;
  const LOOK = `<style>body{font:15px/1.5 system-ui,sans-serif;background:#fff;margin:0;padding:20px 24px 60vh 74px}
    p{white-space:pre-wrap} table{border-collapse:collapse;margin:8px 0} td{border:1px solid #c9c9d1;padding:4px 8px;vertical-align:top}
    p[id],h1[id],h2[id],h3[id],h4[id],h5[id],h6[id]{position:relative;cursor:pointer;border-radius:4px;min-height:1.5em}
    [id]:not(img):not(table)::before{content:attr(id);position:absolute;right:100%;margin-right:10px;font:11px/2 ui-monospace,Consolas,monospace;color:#1d4ed8;white-space:nowrap}
    td [id]:not(img)::before{position:static;margin:0 6px 0 0}
    [data-num]::after{content:attr(data-num);position:absolute;left:0;top:0} [data-num]{padding-left:3.2em}
    td [data-num]{padding-left:0} td [data-num]::after{position:static;content:" (" attr(data-num) ")"}
    p[id]:hover,h1[id]:hover,h2[id]:hover,h3[id]:hover,h4[id]:hover,h5[id]:hover,h6[id]:hover{background:#eff6ff}
    [data-locked]{color:#5b5b66;cursor:not-allowed!important}
    img{border:1px dashed #9a9aa6;border-radius:4px;padding:0 4px;font-size:12px;color:#5b5b66}
    .picked{outline:2px solid #1d4ed8;background:#eff6ff}</style>`;

  const say = (where, text) => where.replaceChildren(el('p', {className: 'error', textContent: text.replace(/^\w+: /, '')}));
  const ask = (path, request, doc) =>
    post(path + '?name=' + encodeURIComponent(doc.name), framed(JSON.stringify(request), doc)).then(r => r.json());

  async function load(section, find){
    const mine = ++turn;
    const got = await ask('/api/ids/view', {section, find}, file);
    if (mine !== turn) return null;                    // a later request took over
    data = got; block = null; id('block').hidden = true;
    showPreview(work, file.name, data.blocks + ' blocks. Click one to edit it.', '<!DOCTYPE html>' + LOOK + data.html);
    id('size').textContent = 'About ' + Math.round((data.instructions.length + data.html.length) / 4).toLocaleString()
      + ' tokens. Pasting it into an online model sends this part of the document to that service.';
    return data;
  }
  async function open(doc){
    id('problem').replaceChildren(); id('steps').hidden = true;
    const before = file; file = doc;
    try {
      if (!await load(null, null)) return;
    } catch (e) { file = before; say(id('problem'), 'Could not open ' + doc.name + '. ' + e.message.replace(/^\w+: /, '')); return; }
    id('file').hidden = false; id('file').textContent = 'Editing: ' + doc.name;
    id('section').replaceChildren(el('option', {value: '', textContent: 'Whole document'}),
      ...data.outline.map(e => el('option', {value: e.id, textContent:
        '\u2003'.repeat((e.level || 1) - 1) + [e.num, e.text || '(empty)'].filter(Boolean).join(' ') + '  [' + e.id + '\u2013' + e.last + ']'})));
    id('steps').hidden = false; id('find').value = ''; id('hits').replaceChildren();
    edits.value = ''; changed();
    result.replaceChildren(el('p', {className: 'empty', textContent: 'No edits yet.'}));
  }
  dropzone($(work, '.drop'), open);

  function pick(node){
    const page = frame.contentDocument;
    page.querySelectorAll('.picked').forEach(n => n.classList.remove('picked'));
    const locked = node.dataset.locked, table = node.tagName === 'TABLE';
    block = {id: node.id, node};
    id('block').hidden = false;
    id('block-name').textContent = 'Block ' + node.id;
    id('block-note').hidden = !(locked || table);
    id('block-note').textContent = locked ? 'Locked: ' + locked + '.'
      : table ? 'To change a table, click a paragraph inside a cell.' : '';
    id('block-html').value = table ? '' : node.innerHTML.replace(/&nbsp;/g, '\u00a0');
    id('replace').disabled = !!(locked || table); id('delete').disabled = !!locked;
    node.classList.add('picked');
  }
  frame.addEventListener('load', () => {
    const page = frame.contentDocument;
    page.addEventListener('click', e => {
      e.preventDefault();
      const node = e.target.closest('[id]:not(img)');
      if (node) { pick(node); id('block').scrollIntoView({block: 'nearest'}); }
    });
    if (wanted) { const node = page.getElementById(wanted); wanted = null;
      if (node) { node.scrollIntoView({block: 'center'}); pick(node); } }
  });

  const run = async (section, find) => {
    id('problem').replaceChildren();
    try { return await load(section, find); } catch (e) { say(id('problem'), e.message); return null; }
  };
  id('section').addEventListener('change', () => run(id('section').value, null));
  id('find-form').addEventListener('submit', async e => {
    e.preventDefault();
    const text = id('find').value.trim();
    if (!text) return id('hits').replaceChildren();
    id('section').value = '';
    const got = await run(null, text);
    if (!got) return;
    id('hits').replaceChildren(...(got.found.length ? got.found.map(hit => {
      const b = el('button', {type: 'button'}, el('b', {textContent: hit.id}), ' ' + hit.text.slice(0, 120));
      b.addEventListener('click', () => {
        const node = frame.contentDocument.getElementById(hit.id);
        if (node) { node.scrollIntoView({block: 'center'}); pick(node); }
        else { wanted = hit.id; id('section').value = ''; run(null, null); }
      });
      return b;
    }) : [el('p', {className: 'empty', textContent: 'Not found.'})]));
  });

  // edits made by hand are added to the same JSON a model would return
  function changed(){ id('apply').disabled = !edits.value.trim(); }
  edits.addEventListener('input', changed);
  function add(edit){
    let list;
    try {
      const now = edits.value.trim() ? JSON.parse(edits.value) : [];
      list = Array.isArray(now) ? now : now.edits;
      if (!Array.isArray(list)) throw new Error();
    } catch (e) { return say(result, 'The edits box does not hold valid JSON. Fix or clear it first.'); }
    if (edit.action !== 'insert_after')
      list = list.filter(e => !(e.id === edit.id && (e.action === 'replace' || e.action === 'delete')));
    list.push(edit);
    edits.value = JSON.stringify({doc: data.doc, edits: list}, null, 1); changed();
    result.replaceChildren(el('p', {className: 'empty', textContent: list.length + ' edit(s) ready. Press \u201cApply edits\u201d.'}));
  }
  id('replace').addEventListener('click', () => add({action: 'replace', id: block.id, html: id('block-html').value}));
  id('insert').addEventListener('click', () => add({action: 'insert_after', id: block.id,
    html: '<p>' + id('block-html').value.replace(/<img id="[^"]*"[^>]*>/g, '') + '</p>'}));
  id('delete').addEventListener('click', () => add({action: 'delete', id: block.id}));

  id('copy').addEventListener('click', async () => {
    const wish = id('request').value.trim();
    const text = data.instructions + '\nWhat to change: ' + (wish || '(describe the change here)') + '\n\n' + data.html;
    try { await navigator.clipboard.writeText(text); id('copy').textContent = 'Copied'; }
    catch (e) { id('copy').textContent = 'Could not copy: allow clipboard access'; }
    setTimeout(() => { id('copy').textContent = 'Copy prompt'; }, 2000);
  });

  async function apply(partial){
    const source = file;
    result.replaceChildren(el('p', {className: 'empty', textContent: 'Checking the edits\u2026'}));
    try {
      const got = await ask('/api/ids/edit', {edits: edits.value, partial}, source);
      const bad = got.results.filter(r => !r.ok).length, kids = [];
      if (got.docx) {
        const bytes = Uint8Array.from(atob(got.docx), c => c.charCodeAt(0));
        const outName = stem(source.name).replace(/ \(edited\)$/, '') + ' (edited).docx';
        const made = new File([bytes], outName, {type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
        const more = el('button', {className: 'btn secondary block', textContent: 'Continue editing this version'});
        more.addEventListener('click', () => open(made));
        kids.push(el('span', {className: 'badge ' + (bad ? 'bad' : 'ok'), textContent:
          (got.results.length - bad) + ' edit(s) applied' + (bad ? ', ' + bad + ' rejected' : '')}),
          download(made, outName, 'Download Word document'), more);
      } else if (!got.results.length) {
        kids.push(el('p', {className: 'empty', textContent: 'The list holds no edits.'}));
      } else {
        kids.push(el('span', {className: 'badge bad', textContent: bad + ' edit(s) rejected, nothing was written'}));
        if (bad < got.results.length) {
          const b = el('button', {className: 'btn secondary block', textContent: 'Apply only the valid edits'});
          b.addEventListener('click', () => apply(true)); kids.push(b);
        }
      }
      for (const r of got.results) kids.push(el('div', {className: 'change'},
        el('b', {textContent: r.id || (r.places ? r.places + ' place(s)' : '?')}), ' ' + (r.action || '') + (r.ok ? '' : ': rejected'),
        ...(r.error ? [el('div', {className: 'old', textContent: r.error})] : []),
        ...(r.before ? [el('div', {className: 'old', textContent: '\u2212 ' + r.before})] : []),
        ...(r.after ? [el('div', {className: 'new', textContent: '+ ' + r.after})] : []),
        ...(r.warnings || []).map(m => el('div', {textContent: 'Warning: ' + m}))));
      result.replaceChildren(...kids);
    } catch (e) { say(result, e.message); }
  }
  id('apply').addEventListener('click', () => apply(false));
})();
</script></body></html>
"""
