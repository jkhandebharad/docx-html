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
[hidden]{display:none!important}
</style></head><body>
<header class="top">
  <div><h1>docx-html converter</h1><p>Runs on this computer only. Files are not stored or sent anywhere.</p></div>
  <div class="tabs" role="tablist" aria-label="Conversion direction">
    <button role="tab" id="tab-docx" aria-controls="work-docx" aria-selected="true">Word &rarr; HTML</button>
    <button role="tab" id="tab-html" aria-controls="work-html" aria-selected="false">HTML &rarr; Word</button>
  </div>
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
        const size = new DataView(new ArrayBuffer(8)); size.setBigUint64(0, BigInt(html.size));
        body = new Blob([size, html, template]);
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
</script></body></html>
"""
