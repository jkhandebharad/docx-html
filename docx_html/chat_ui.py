"""The chat page (/chat): one request, two approaches, and what each of them did."""

PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Document chat</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{--ink:#18181b;--muted:#5b5b66;--line:#dcdce2;--bg:#f3f3f6;--card:#fff;--brand:#1d4ed8;--soft:#eff6ff;
  --ok:#166534;--ok-bg:#dcfce7;--bad:#991b1b;--bad-bg:#fee2e2;--warn:#854d0e;--mono:12px/1.5 ui-monospace,Consolas,monospace}
*{box-sizing:border-box} [hidden]{display:none!important}
body{font:14px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;margin:0;background:var(--bg);color:var(--ink)}
header.top{background:var(--card);border-bottom:1px solid var(--line);padding:10px 20px;display:flex;gap:20px;align-items:center}
header.top h1{font-size:17px;margin:0} header.top p{margin:0;color:var(--muted);font-size:13px;flex:1}
main{display:grid;grid-template-columns:270px minmax(320px,5fr) minmax(480px,8fr);height:calc(100vh - 53px)}
main>*{min-width:0;min-height:0}
.side{background:var(--card);border-right:1px solid var(--line);overflow:auto}
.side section{padding:14px 16px;border-bottom:1px solid var(--line)}
h2{font-size:14px;margin:0 0 6px} .hint{margin:0 0 8px;color:var(--muted);font-size:13px}
label.f{display:block;font-weight:600;font-size:13px;margin:8px 0 3px}
input[type=password],select,textarea{width:100%;font:inherit;border:1px solid #9a9aa6;border-radius:8px;padding:7px 9px;background:#fff;color:var(--ink)}
.btn{display:inline-block;font:inherit;font-weight:600;border-radius:8px;padding:7px 13px;cursor:pointer;text-decoration:none;
  border:1px solid var(--brand);background:var(--brand);color:#fff}
.btn.two{background:var(--card);color:var(--brand)} .btn.small{padding:3px 9px;font-size:13px}
.btn:disabled{opacity:.45;cursor:not-allowed}
:is(.btn,input,select,textarea,[role=tab],.card,.x):focus-visible{outline:3px solid #93c5fd;outline-offset:1px}
.check{display:flex;gap:8px;align-items:flex-start;margin-top:6px} .check input{margin-top:4px;accent-color:var(--brand)}
.drop{display:block;border:2px dashed #9a9aa6;border-radius:10px;padding:14px;text-align:center;color:var(--muted);cursor:pointer}
.drop.over,.drop:focus-within{border-color:var(--brand);background:var(--soft)}
.drop input{position:absolute;opacity:0;width:1px;height:1px} .drop b{color:var(--brand)}
.doc{border:1px solid var(--line);border-radius:8px;padding:8px 10px;margin-top:8px;overflow-wrap:anywhere}
.doc.on{border-color:var(--brand);background:var(--soft)} .doc .kind{font-size:12px;color:var(--muted)}
.x{font:inherit;font-size:13px;border:0;background:none;color:var(--brand);cursor:pointer;padding:0;margin-right:10px;text-decoration:underline}
.chat{display:flex;flex-direction:column;border-right:1px solid var(--line)}
.talk{flex:1;overflow:auto;padding:16px} .talk .start{color:var(--muted);max-width:46ch;margin:12vh auto 0}
.me{background:var(--brand);color:#fff;border-radius:12px 12px 2px 12px;padding:9px 13px;margin:14px 0 8px 40px;white-space:pre-wrap;overflow-wrap:anywhere}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin-top:8px;cursor:pointer}
.card.on{border-color:var(--brand)}
.card h3{font-size:13px;margin:0;display:flex;justify-content:space-between;gap:8px} .card h3 span{font-weight:400;color:var(--muted)}
.card p{margin:6px 0;white-space:pre-wrap;overflow-wrap:anywhere} .card .nums{font-size:13px;color:var(--muted);margin:6px 0}
.bad{color:var(--bad)} .ok{color:var(--ok)} .warn{color:var(--warn)}
.write{border-top:1px solid var(--line);background:var(--card);padding:12px 16px} .write textarea{min-height:74px;resize:vertical}
.write .row{display:flex;gap:8px;margin-top:8px;align-items:center} .write .row span{flex:1;font-size:13px}
.panel{display:flex;flex-direction:column;background:var(--card)}
.tabs{display:flex;flex-wrap:wrap;border-bottom:1px solid var(--line);padding:0 12px}
.tabs button{font:inherit;font-weight:600;border:0;border-bottom:3px solid transparent;background:none;color:var(--muted);padding:11px 10px 8px;cursor:pointer}
.tabs button[aria-selected=true]{color:var(--brand);border-color:var(--brand)}
.view{flex:1;overflow:auto;padding:14px 16px} .view h2{margin-top:4px}
.cols{display:grid;grid-auto-flow:column;grid-auto-columns:1fr;gap:14px} .cols>*{min-width:0} .cols.full{height:100%}
.cols.full>div{display:flex;flex-direction:column} .cols iframe{flex:1;width:100%;min-height:300px;border:1px solid var(--line);background:#e8e8e8}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums} th,td{text-align:left;padding:5px 8px;border-bottom:1px solid var(--line);vertical-align:top;overflow-wrap:anywhere}
td.n,th.n{text-align:right;width:21%} tr.g th{background:var(--bg);font-size:12px;color:var(--muted);padding-top:9px} td.win{font-weight:700;color:var(--ok)}
td small{display:block;color:var(--muted);font-weight:400}
pre{font:var(--mono);background:#fafafb;border:1px solid var(--line);border-radius:8px;padding:10px;margin:6px 0 14px;white-space:pre-wrap;overflow-wrap:anywhere;max-height:60vh;overflow:auto}
.log{font:var(--mono);margin:0;padding:0;list-style:none} .log li{padding:2px 0;border-bottom:1px solid #f0f0f3;overflow-wrap:anywhere} .log time{color:var(--muted);margin-right:8px}
.lost{border:1px solid var(--line);border-radius:8px;padding:7px 10px;margin-top:6px;font-size:13px;overflow-wrap:anywhere}
@media(max-width:1080px){main{display:block;height:auto}.talk{max-height:none}.panel{min-height:80vh}.side,.chat{border-right:0}}
</style></head><body>
<header class="top"><h1>Document chat</h1>
  <p>Every request runs through every approach you choose, so you can compare them. The documents you add are sent to the Claude API.</p>
  <a class="btn two small" href="/">Converter</a></header>
<main>
<div class="side">
  <section><h2>Documents</h2>
    <label class="drop" id="drop"><b>Choose files</b> or drop them here
      <input type="file" id="files" multiple accept=".docx,.docm,.dotx,.txt,.md,.csv" aria-label="Documents"></label>
    <p class="hint" id="docnote" style="margin:8px 0 0">The new document copies one Word file. All others are read for their content. Word, .txt, .md or .csv.</p>
    <div id="docs"></div>
  </section>
  <section><h2>API key</h2>
    <p class="hint" id="keystate"></p>
    <form id="keyform"><input type="password" id="key" autocomplete="off" placeholder="Claude API key" aria-label="Claude API key">
      <button class="btn two small" style="margin-top:8px">Use this key</button></form>
    <p class="hint" style="margin:8px 0 0">Kept in memory until the program ends. Never saved.</p>
  </section>
  <section><h2>Settings</h2>
    <label class="f" for="model">Model</label><select id="model"></select>
    <label class="f" for="effort">Effort</label><select id="effort"></select>
    <label class="f">Approaches</label><div id="lanes"></div>
    <label class="check"><input type="checkbox" id="fix" checked><span>When an edit is rejected, ask the AI once more</span></label>
  </section>
</div>
<div class="chat">
  <div class="talk" id="talk" aria-live="polite"><p class="start">Add the Word document to copy, then write what the new one should say. For example: &ldquo;Make the same agreement for Acme Ltd, starting 1 March 2027, at $120 per hour, and add a table with the payment dates.&rdquo;</p></div>
  <form class="write" id="write"><textarea id="message" aria-label="Your request" placeholder="What should the new document say, or what should change?"></textarea>
    <div class="row"><span id="state" role="status"></span>
      <button type="button" class="btn two" id="undo" disabled>Undo last request</button>
      <button type="button" class="btn two" id="stop" hidden>Stop</button><button class="btn" id="send">Send</button></div></form>
</div>
<div class="panel">
  <div class="tabs" role="tablist" aria-label="Details"></div>
  <div class="view" id="view" role="tabpanel"></div>
</div>
</main>
<script>
const id = n => document.getElementById(n);
function el(tag, props, ...kids){ const n = Object.assign(document.createElement(tag), props || {}); n.append(...kids.filter(k => k != null)); return n; }
const LANES = {plain: 'Plain HTML', replace: 'Plain HTML + replace', ids: 'Edit by IDs'}, KEYS = Object.keys(LANES);
const TABS = {compare: 'Comparison', format: 'Formatting', sent: 'Sent to the AI', answer: 'AI answer', log: 'Edits and log', doc: 'Document'};
let session = null, info = {files: [], base: null, versions: {}}, turns = [], shown = null, tab = 'compare', busy = false, hasKey = false;

const num = n => n == null ? '–' : Math.round(n).toLocaleString('en-US');
const time = ms => ms == null ? '–' : ms < 1000 ? Math.round(ms) + ' ms' : (ms / 1000).toFixed(1) + ' s';
const money = c => c == null ? '–' : '$' + c.toFixed(c < 0.1 ? 4 : 3);

async function call(action, body, query){
  const q = new URLSearchParams({session: session || '', ...query});
  const r = await fetch('/api/chat/' + action + '?' + q, {method: 'POST', body: body ?? '{}'});
  if (!r.ok) throw new Error((await r.text()).replace(/^\w+: /, ''));
  return r;
}
const ask = async (action, body, query) => (await call(action, body, query)).json();
function say(text, bad){ id('state').textContent = text || ''; id('state').className = bad ? 'bad' : ''; }

// ---- left side
function drawKey(s){
  hasKey = !!s.key;
  id('keystate').textContent = s.key === 'typed' ? 'A key is in use.' : s.key ? 'Using ANTHROPIC_API_KEY from your environment.'
    : 'Needed to send requests. Create one in the Claude Console.';
}
id('keyform').onsubmit = async e => { e.preventDefault();
  try { drawKey(await ask('key', JSON.stringify({key: id('key').value}))); id('key').value = ''; say(''); }
  catch (error) { say(error.message, true); } };

function drawDocs(){
  id('docs').replaceChildren(...info.files.map((f, n) => {
    const on = n === info.base;
    const change = async (action) => { try { const now = await ask(action, JSON.stringify({file: n}));
      if (action === 'base') restart(); info = now; draw(); } catch (e) { say(e.message, true); } };
    return el('div', {className: 'doc' + (on ? ' on' : '')}, el('b', {textContent: f.name}),
      el('div', {className: 'kind', textContent: (on ? 'The new document copies this one' : 'Read for its content') + ', ' + num(f.characters) + ' characters'}),
      !on && f.kind === 'word' ? el('button', {className: 'x', textContent: 'Copy this one', disabled: busy, title: 'Starts over with this document', onclick: () => change('base')}) : null,
      !on ? el('button', {className: 'x', textContent: 'Remove', disabled: busy, onclick: () => change('remove')}) : null);
  }));
}
function restart(){ turns = []; shown = null; id('talk').replaceChildren(); }
async function upload(files){
  for (const file of files){
    say('Reading ' + file.name + '…');
    try { info = await ask('upload', file, {name: file.name}); say(''); }
    catch (e) { say('Could not read ' + file.name + '. ' + e.message, true); }
    draw();
  }
}
id('files').onchange = e => { upload([...e.target.files]); e.target.value = ''; };
const drop = id('drop');
drop.ondragover = e => { e.preventDefault(); drop.classList.add('over'); };
drop.ondragleave = () => drop.classList.remove('over');
drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); upload([...e.dataTransfer.files]); };

// ---- chat
function drawTurn(turn){
  if (!turn.box){ turn.box = el('div'); id('talk').querySelector('.start')?.remove(); id('talk').append(turn.box); }
  const cards = KEYS.filter(k => turn.lanes[k]).map(k => {
    const l = turn.lanes[k], r = l.result, card = el('div', {className: 'card' + (turn === shown ? ' on' : ''), onclick: () => { shown = turn; draw(); }});
    const stage = {convert: 'Converting', model: l.text.length ? 'Writing, ' + num(l.text.reduce((a, t) => a + t.length, 0)) + ' characters' : 'Waiting for the model', apply: 'Building the Word file', check: 'Checking the formatting'}[l.stage] || 'Starting';
    card.append(el('h3', {}, LANES[k], el('span', {textContent: r ? time(r.times.total) : stage + '…'})));
    if (r && !r.ok) card.append(el('p', {className: 'bad', textContent: r.error[0].toUpperCase() + r.error.slice(1)}));
    if (r && r.ok){
      card.append(el('p', {textContent: r.reply || 'Done.'}));
      const u = r.usage, bits = [num(inputs(u)) + ' tokens in, ' + num(u.output_tokens) + ' out', money(r.cost)];
      if (r.audit) bits.push(r.audit.score + '% of formatting kept');
      if (r.rejected) bits.push(r.rejected + ' edit(s) rejected');
      card.append(el('div', {className: 'nums', textContent: bits.join(' · ')}));
      if (r.missing.length) card.append(el('p', {className: 'bad', textContent: 'Part of the AI answer did not reach the Word file: ' + r.missing.join('; ')}));
      if (r.audit && r.audit.leftovers.length) card.append(el('div', {className: 'nums warn', textContent: 'Replaced in one place but still found in another: ' + r.audit.leftovers.slice(0, 4).map(x => x.text).join('; ')}));
      if (r.changed && !turn.undone) card.append(el('a', {className: 'btn two small', textContent: 'Download Word file', onclick: e => e.stopPropagation(),
        href: '/api/chat/file?' + new URLSearchParams({session, lane: k, version: r.version})}));
      if (!r.changed) card.append(el('div', {className: 'nums', textContent: 'The document was not changed.'}));
    }
    return card;
  });
  turn.box.style.opacity = turn.undone ? .5 : 1;
  turn.box.replaceChildren(el('div', {className: 'me', textContent: turn.message + (turn.undone ? '\n(undone)' : '')}), ...cards);
}
const inputs = u => (u.input_tokens || 0) + (u.cache_creation_input_tokens || 0) + (u.cache_read_input_tokens || 0);

async function send(){
  const message = id('message').value.trim(), lanes = [...document.querySelectorAll('#lanes input:checked')].map(i => i.value);
  if (busy) return;
  if (info.base == null) return say('Add a Word document first.', true);
  if (!message) return say('Write a request first.', true);
  if (!lanes.length) return say('Choose at least one approach.', true);
  if (!hasKey) return say('Enter your API key on the left first.', true);
  const turn = {message, lanes: Object.fromEntries(lanes.map(k => [k, {text: [], log: [], sent: []}]))};
  let response;
  busy = true; say('Working…'); draw();
  try { response = await call('send', JSON.stringify({message, lanes, model: id('model').value, effort: id('effort').value, fix: id('fix').checked})); }
  catch (e) { busy = false; draw(); return say(e.message, true); }
  turns.push(turn); shown = turn; id('message').value = ''; draw(); id('talk').scrollTop = 1e9;
  let failed = null;
  try {
    const reader = response.body.pipeThrough(new TextDecoderStream()).getReader(); let rest = '', due = false;
    for (;;){
      const {value, done} = await reader.read(); if (done) break;
      const lines = (rest + value).split('\n'); rest = lines.pop();
      lines.forEach(line => take(turn, JSON.parse(line)));
      if (!due){ due = true; setTimeout(() => { due = false; if (busy){ drawTurn(turn); if (shown === turn && tab !== 'doc') drawView(); } }, 200); }
    }
    if (!turn.number) failed = 'The connection to the program broke off.';
  } catch (e) { failed = e.message; }
  busy = false; say(failed, true); draw(); id('talk').scrollTop = 1e9;
}
function take(turn, e){
  if (e.type === 'done'){ turn.number = e.turn; info = e; return; }
  const l = turn.lanes[e.lane];
  if (e.type === 'text') l.text[e.round] = (l.text[e.round] || '') + e.text;
  else if (e.type === 'log') l.log.push(e);
  else if (e.type === 'stage') l.stage = e.stage;
  else if (e.type === 'sent') l.sent.push(e);
  else if (e.type === 'result') l.result = e;
}
id('write').onsubmit = e => { e.preventDefault(); send(); };
id('message').onkeydown = e => { if (e.key === 'Enter' && !e.shiftKey && !e.isComposing){ e.preventDefault(); send(); } };
id('stop').onclick = () => { say('Stopping…'); call('stop').catch(() => {}); };
id('undo').onclick = async () => { try { const r = await ask('undo'); info = r;
  const turn = turns.find(t => t.number === r.undone); if (turn) turn.undone = true; draw(); } catch (e) { say(e.message, true); } };

// ---- right side
const base = () => info.base == null ? null : info.files[info.base].baseline;
const lanesOf = turn => KEYS.map(k => turn && turn.lanes[k] || null);
function table(rows){
  const t = el('table', {}, el('tr', {}, el('th'), ...KEYS.map(k => el('th', {className: 'n', textContent: LANES[k]}))));
  for (const r of rows){
    if (typeof r === 'string'){ t.append(el('tr', {className: 'g'}, el('th', {colSpan: KEYS.length + 1, textContent: r}))); continue; }
    const [name, values, show = String, best, note] = r;
    const known = values.filter(v => typeof v === 'number');
    const win = best && new Set(known).size > 1 ? (best === 'low' ? Math.min(...known) : Math.max(...known)) : null;
    t.append(el('tr', {}, el('td', {}, name, note ? el('small', {textContent: note}) : null),
      ...values.map(v => el('td', {className: 'n' + (win != null && v === win ? ' win' : ''), textContent: v == null ? '–' : show(v)}))));
  }
  return t;
}
const pct = v => v + '%';
function compare(){
  const out = [], b = base();
  if (shown){
    const r = lanesOf(shown).map(l => l && l.result), at = f => r.map(x => { try { return x ? f(x) ?? null : null; } catch { return null; } });
    const used = k => at(x => x.rounds.length ? x.usage[k] : null), first = f => at(x => x.rounds.length ? f(x.rounds[x.rounds.length - 1]) : null);
    out.push(el('h2', {textContent: 'This request'}), el('p', {className: 'hint', textContent: 'Green marks the best value.'}), table([
      'Time', ['Convert Word for the AI', at(x => x.times.convert), time, 'low'],
      ['First words of the answer', at(x => x.rounds[0].first_ms), time, 'low', 'includes the thinking before it'],
      ['AI answer in total', at(x => x.rounds.length ? x.rounds.reduce((a, y) => a + y.model_ms, 0) : null), time, 'low'],
      ['Build the Word file', at(x => x.times.apply), time, 'low'], ['Check the formatting', at(x => x.times.check), time],
      ['Everything', at(x => x.times.total), time, 'low'],
      'Tokens, as counted by the API', ['The converted document alone', at(x => x.document_tokens), num, 'low'],
      ['Input, not cached', used('input_tokens'), num, 'low', 'document, instructions and request'], ['Input, written to the cache', used('cache_creation_input_tokens'), num],
      ['Input, read from the cache', used('cache_read_input_tokens'), num], ['Output', used('output_tokens'), num, 'low'],
      ['of which thinking', used('thinking_tokens'), num], ['Cost in US dollars', at(x => x.rounds.length ? x.cost : null), money, 'low', 'calculated from list prices'],
      'Result', ['Formatting kept', at(x => x.audit && x.audit.score), pct, 'high', 'compared with the uploaded document'],
      ['Formatting differences', at(x => x.audit && x.audit.lost_count), num, 'low'],
      ['Paragraphs changed / new / gone', at(x => x.audit && [x.audit.changed, x.audit.added, x.audit.removed].join(' / '))],
      ['Old details left over', at(x => x.audit && x.audit.leftovers.length), num, 'low', 'names, dates, amounts and periods'],
      ['Text of the answer that is missing', at(x => x.ok && x.missing && (x.missing.length ? 'yes' : 'no'))],
      ['Edits rejected', at(x => x.ok && x.rejected), num], ['Warnings', at(x => x.steps.filter(s => !s.ok).length), num, 'low'],
      ['Word file size', at(x => x.size), n => num(n / 1024) + ' KB'],
      'Parameters', ['Model that answered', first(x => x.model)], ['Effort', at(x => x.effort)], ['Requests to the API', at(x => x.rounds.length), num],
      ['Ended with', first(x => x.stop_reason)], ['Request ID', first(x => x.request_id)]]));
    if (turns.length > 1){
      const sum = f => KEYS.map(k => { const v = turns.map(t => t.lanes[k] && t.lanes[k].result).filter(x => x && x.rounds.length).map(f); return v.length && !v.includes(null) ? v.reduce((a, c) => a + c, 0) : null; });
      out.push(el('h2', {textContent: 'Whole chat', style: 'margin-top:18px'}), table([['Time', sum(x => x.times.total), time, 'low'], ['Input tokens', sum(x => inputs(x.usage)), num, 'low'],
        ['Output tokens', sum(x => x.usage.output_tokens), num, 'low'], ['Cost', sum(x => x.cost), money, 'low']]));
    }
    out.push(el('p', {}, el('button', {className: 'btn two small', textContent: 'Download these figures', onclick: figures})));
  }
  if (b) out.push(el('h2', {textContent: 'Without any AI', style: shown ? 'margin-top:18px' : ''}),
    el('p', {className: 'hint', textContent: 'What each approach does to your document on its own: Plain HTML converts it and back, with or without replace; Edit by IDs replaces every paragraph with itself.'}),
    table([['Formatting kept', KEYS.map(k => b[k].score), pct, 'high'], ['Formatting differences', KEYS.map(k => b[k].lost_count), num, 'low'],
      ['Things lost', KEYS.map(k => gone(b[k]).reduce((a, i) => a + i.before - i.after, 0)), num, 'low', 'comments, fields, pictures ...'],
      ['Convert Word for the AI', KEYS.map(k => b[k].convert_ms), time, 'low'], ['Build the Word file', KEYS.map(k => b[k].build_ms), time, 'low']]));
  return out.length ? out : [el('p', {className: 'hint', textContent: 'Add a Word document to see what each approach does to it. After a request, times, tokens and costs appear here.'})];
}
const gone = a => a.inventory.filter(i => i.after < i.before);
function audit(a, title){
  const box = el('div', {}, el('h2', {textContent: title}));
  if (!a) return el('div', {}, el('h2', {textContent: title}), el('p', {className: 'hint', textContent: 'Nothing to show for this request.'}));
  box.append(el('p', {}, el('b', {textContent: a.score + '%'}), ' of ' + num(a.total) + ' formatting details are the same.'));
  const list = (name, items) => { if (items.length) box.append(el('h2', {textContent: name, style: 'margin-top:12px'}), ...items); };
  const things = a.inventory.filter(i => i.before !== i.after);
  list('Counts that differ', things.map(i => el('div', {className: i.after < i.before ? 'bad' : ''}, i.name + ': ' + i.before + ' before, ' + i.after + ' now')));
  if (a.page_setup !== 'same') list('Page setup', [el('div', {className: 'bad', textContent: 'Page size, margins or columns are different.'})]);
  list('Headers, footers and notes', a.frames.map(f => el('div', {textContent: f.kind + ': ' + (f.same ? 'same text' : 'text changed')})));
  list('Old details still there', a.leftovers.map(l => el('div', {className: 'warn', textContent: '“' + l.text + '” in a ' + l.where + ': ' + l.sample})));
  list('Notes', (a.notes || []).slice(0, 20).map(n => el('div', {textContent: n})));
  list('Differences by kind', a.kinds.map(([k, n]) => el('div', {textContent: k + ': ' + n})));
  list('Where', a.lost.map(l => el('div', {className: 'lost'}, el('b', {textContent: l.what}), ' in “' + l.where + '”: ', el('span', {className: 'bad', textContent: l.before}), ' → ', el('span', {textContent: l.after}))));
  if (a.lost_count > a.lost.length) box.append(el('p', {className: 'hint', textContent: 'and ' + num(a.lost_count - a.lost.length) + ' more'}));
  if (!things.length && !a.lost.length) box.append(el('p', {className: 'ok', textContent: 'Nothing was lost.'}));
  return box;
}
const two = (fill, full) => [el('div', {className: 'cols' + (full ? ' full' : '')}, ...(shown ? KEYS.filter(k => shown.lanes[k]) : KEYS).map(fill))];
const none = k => el('div', {}, el('h2', {textContent: LANES[k]}), el('p', {className: 'hint', textContent: shown ? 'Not used for this request.' : 'Send a request first.'}));
const views = {
  compare,
  format(){ const out = [], b = base();
    if (shown) out.push(el('p', {className: 'hint', textContent: 'The new document against the one you uploaded. Formatting you asked to change is listed too.'}), ...two(k => audit(shown.lanes[k]?.result?.audit, LANES[k])));
    if (b) out.push(el('h2', {textContent: 'Without any AI', style: 'margin-top:18px'}), ...two(k => audit(b[k], LANES[k])));
    return out.length ? out : [el('p', {className: 'hint', textContent: 'Add a Word document first.'})]; },
  sent: () => two(k => { const l = shown?.lanes[k]; if (!l) return none(k);
    return el('div', {}, el('h2', {textContent: LANES[k]}), ...l.sent.flatMap(s => [el('b', {textContent: (s.round ? 'Correction: ' : '') + 'Parameters'}), el('pre', {textContent: JSON.stringify(s.parameters, null, 1)}),
      el('b', {textContent: 'Document and request'}), el('pre', {textContent: s.content}), el('b', {textContent: 'Instructions'}), el('pre', {textContent: s.system})])); }),
  answer: () => two(k => { const l = shown?.lanes[k]; if (!l) return none(k); const nice = t => { try { return JSON.stringify(JSON.parse(t), null, 2); } catch { return t; } };
    return el('div', {}, el('h2', {textContent: LANES[k]}), ...(l.text.length ? l.text.map(t => el('pre', {textContent: nice(t)})) : [el('p', {className: 'hint', textContent: 'No answer yet.'})])); }),
  log: () => two(k => { const l = shown?.lanes[k]; if (!l) return none(k);
    const edits = (l.result?.steps || []).filter(s => s.ok);
    return el('div', {}, el('h2', {textContent: LANES[k]}), el('ul', {className: 'log'}, ...l.log.map(e => el('li', {className: {bad: 'bad', warn: 'warn', ok: 'ok'}[e.level] || ''}, el('time', {textContent: time(e.at)}), e.text))),
      ...edits.map(s => el('div', {className: 'lost'}, el('b', {textContent: s.text}), s.before ? el('div', {className: 'bad', textContent: '− ' + s.before}) : null, s.after ? el('div', {className: 'ok', textContent: '+ ' + s.after}) : null))); }),
  doc(){ if (info.base == null) return [el('p', {className: 'hint', textContent: 'Add a Word document first.'})];
    return two(k => { const r = shown?.lanes[k]?.result, v = r?.ok && !shown.undone ? r.version : r ? null : 0;
      if (shown && v == null) return none(k).children.length && el('div', {}, el('h2', {textContent: LANES[k]}), el('p', {className: 'hint', textContent: 'No document from this request.'}));
      const frame = el('iframe', {title: LANES[k] + ' document'}); frame.setAttribute('sandbox', '');
      fetch('/api/chat/preview?' + new URLSearchParams({session, lane: k, version: v})).then(async x => { frame.srcdoc = x.ok ? await x.text() : 'This version is no longer available.'; });
      return el('div', {}, el('h2', {textContent: LANES[k] + (v ? '' : ': the uploaded document')}), el('p', {className: 'hint', textContent: 'Page margins are narrowed to fit here.'}), frame); }, true); },
};
function figures(){
  const data = turns.map(t => ({request: t.message, undone: !!t.undone, approaches: Object.fromEntries(Object.entries(t.lanes).map(([k, l]) => { const {type, lane, ...r} = l.result || {}; return [k, {...r, log: l.log}]; }))}));
  const a = el('a', {href: URL.createObjectURL(new Blob([JSON.stringify({document: info.files[info.base].name, without_ai: base(), requests: data}, null, 1)], {type: 'application/json'})), download: 'comparison.json'}); a.click();
}
function drawView(){
  const view = id('view'), at = view.scrollTop, inner = [...view.querySelectorAll('pre')].map(p => p.scrollTop);
  view.replaceChildren(...views[tab]()); view.scrollTop = at;
  view.querySelectorAll('pre').forEach((p, i) => { p.scrollTop = inner[i] || 0; });
}
function draw(){
  drawDocs(); turns.forEach(drawTurn); drawView();
  document.querySelector('.tabs').replaceChildren(...Object.entries(TABS).map(([k, name]) => { const b = el('button', {textContent: name, onclick: () => { tab = k; id('view').scrollTop = 0; draw(); }}); b.setAttribute('role', 'tab'); b.setAttribute('aria-selected', k === tab); return b; }));
  id('send').hidden = busy; id('stop').hidden = !busy; id('undo').disabled = busy || !turns.some(t => !t.undone && Object.values(t.lanes).some(l => l.result?.ok));
}
(async () => {
  try {
    const s = await (await fetch('/api/chat/state')).json(); drawKey(s);
    id('model').append(...s.models.map(m => el('option', {value: m.id, textContent: m.name})));
    id('effort').append(...s.efforts.map(e => el('option', {value: e, textContent: e, selected: e === 'medium'})));
    id('lanes').append(...KEYS.map(k => el('label', {className: 'check'}, el('input', {type: 'checkbox', value: k, checked: true}), el('span', {textContent: LANES[k]}))));
    session = (await ask('new')).session; draw();
  } catch (e) { say(e.message, true); }
})();
</script></body></html>"""
