"""A small local web UI: upload a .docx to get HTML, or the HTML to get a .docx.

Runs on this machine only (127.0.0.1); files are converted in memory and
never stored or sent anywhere else.
"""
import io
import json
import os
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import compare_packages, coverage_report, docx_to_html, html_to_docx, write_docx
from .package import load

MAX_UPLOAD = 200 * 1024 * 1024

PAGE = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>docx-html</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
body{font:15px/1.5 system-ui,sans-serif;margin:0;background:#f4f4f5;color:#18181b}
main{max-width:1100px;margin:0 auto;padding:24px}
h1{font-size:22px;margin:0 0 4px} p.sub{margin:0 0 20px;color:#52525b}
.cards{display:grid;grid-template-columns:1fr 1fr;gap:16px}
@media(max-width:760px){.cards{grid-template-columns:1fr}}
.card{background:#fff;border:1px solid #e4e4e7;border-radius:10px;padding:18px}
.card h2{font-size:16px;margin:0 0 6px}.card p{margin:0 0 12px;color:#52525b}
.drop{display:block;border:2px dashed #a1a1aa;border-radius:8px;padding:22px;text-align:center;cursor:pointer}
.drop.over{border-color:#2563eb;background:#eff6ff}
.drop input{display:none}
.status{margin-top:12px;min-height:1.5em;white-space:pre-wrap;font-size:13px}
.status.err{color:#b91c1c}
a.btn{display:inline-block;margin:10px 8px 0 0;padding:7px 14px;border-radius:6px;background:#2563eb;color:#fff;text-decoration:none}
a.btn.alt{background:#fff;color:#2563eb;border:1px solid #2563eb}
pre{background:#fafafa;border:1px solid #e4e4e7;border-radius:6px;padding:10px;font-size:12px;overflow:auto;margin:10px 0 0}
iframe{width:100%;height:70vh;border:1px solid #e4e4e7;border-radius:10px;background:#fff;margin-top:16px;display:none}
</style></head><body><main>
<h1>docx-html</h1>
<p class="sub">Lossless DOCX &harr; HTML. Everything runs on this computer.</p>
<div class="cards">
 <section class="card"><h2>DOCX &rarr; HTML</h2>
  <p>Upload a Word document to get one self-contained HTML file.</p>
  <label class="drop" id="drop-docx"><input type="file" accept=".docx,.docm,.doc,.rtf,.odt">
   Choose a .docx or drop it here</label>
  <div class="status" id="status-docx" role="status"></div><div id="out-docx"></div></section>
 <section class="card"><h2>HTML &rarr; DOCX</h2>
  <p>Upload that HTML file, edited or not, to get the Word document back.</p>
  <label class="drop" id="drop-html"><input type="file" accept=".html,.htm">
   Choose an .html or drop it here</label>
  <div class="status" id="status-html" role="status"></div><div id="out-html"></div></section>
</div>
<iframe id="preview" title="HTML preview"></iframe>
</main><script>
function wire(kind, handle){
  const drop=document.getElementById('drop-'+kind), input=drop.querySelector('input');
  const status=document.getElementById('status-'+kind), out=document.getElementById('out-'+kind);
  async function run(file){
    if(!file) return;
    status.className='status'; status.textContent='Converting '+file.name+'…'; out.innerHTML='';
    try{ await handle(file,status,out); }
    catch(e){ status.className='status err'; status.textContent='Could not convert: '+e.message; }
  }
  input.addEventListener('change',()=>{run(input.files[0]); input.value='';});
  drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});
  drop.addEventListener('dragleave',()=>drop.classList.remove('over'));
  drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('over');run(e.dataTransfer.files[0]);});
}
async function post(path,file){
  const r=await fetch(path+'?name='+encodeURIComponent(file.name),{method:'POST',body:file});
  if(!r.ok) throw new Error(await r.text());
  return r;
}
function link(blob,name,label,cls){
  const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=name;
  a.textContent=label; a.className='btn'+(cls?' '+cls:''); return a;
}
const stem=n=>n.replace(/\\.[^.]+$/,'');
wire('docx',async(file,status,out)=>{
  const data=await (await post('/api/to-html',file)).json();
  status.textContent=data.lossless?'Converted. Round trip checked: lossless.'
    :'Converted, but the round-trip check found '+data.differences.length+' difference(s).';
  if(!data.lossless) status.className='status err';
  const blob=new Blob([data.html],{type:'text/html'});
  out.append(link(blob,stem(file.name)+'.html','Download HTML'));
  const pre=document.createElement('pre');
  pre.textContent=data.coverage+(data.differences.length?'\\n\\n'+data.differences.join('\\n'):'');
  out.append(pre);
  const frame=document.getElementById('preview'); frame.style.display='block'; frame.srcdoc=data.html;
});
wire('html',async(file,status,out)=>{
  const r=await post('/api/to-docx',file);
  const warnings=JSON.parse(decodeURIComponent(r.headers.get('X-Warnings')||'%5B%5D'));
  status.textContent='Converted.'+(warnings.length?' '+warnings.length+' thing(s) in the HTML were ignored:':'');
  out.append(link(await r.blob(),stem(file.name)+'.docx','Download DOCX'));
  if(warnings.length){const pre=document.createElement('pre');pre.textContent=warnings.join('\\n');out.append(pre);}
});
</script></body></html>
"""


def convert_to_html(data, name):
    suffix = os.path.splitext(name)[1] or ".docx"
    with tempfile.NamedTemporaryFile(suffix=suffix) as f:
        f.write(data)
        f.flush()
        parts = load(f.name)
    html, stats = docx_to_html(parts)
    differences = compare_packages(parts, html_to_docx(html)[0])
    return {"html": html, "coverage": coverage_report(stats),
            "lossless": not differences, "differences": differences}


def convert_to_docx(data):
    parts, warnings = html_to_docx(data)
    if not parts:
        raise ValueError("this HTML was not produced by docx-html (no embedded document found)")
    buffer = io.BytesIO()
    write_docx(parts, buffer)
    return buffer.getvalue(), warnings


class Handler(BaseHTTPRequestHandler):
    def _send(self, status, body, content_type, headers=()):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        for key, value in headers:
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.split("?")[0] == "/":
            self._send(200, PAGE.encode("utf-8"), "text/html; charset=utf-8")
        else:
            self._send(404, b"not found", "text/plain")

    def do_POST(self):
        from urllib.parse import parse_qs, quote, urlsplit
        url = urlsplit(self.path)
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 < length <= MAX_UPLOAD:
            return self._send(400, b"empty or too large upload", "text/plain")
        data = self.rfile.read(length)
        name = os.path.basename(parse_qs(url.query).get("name", ["file"])[0])
        try:
            if url.path == "/api/to-html":
                body = json.dumps(convert_to_html(data, name)).encode("utf-8")
                self._send(200, body, "application/json")
            elif url.path == "/api/to-docx":
                docx, warnings = convert_to_docx(data)
                self._send(200, docx, "application/vnd.openxmlformats-officedocument"
                           ".wordprocessingml.document",
                           [("X-Warnings", quote(json.dumps(warnings[:50])))])
            else:
                self._send(404, b"not found", "text/plain")
        except Exception as error:                      # report bad input to the page
            self._send(400, ("%s: %s" % (type(error).__name__, error)).encode("utf-8"),
                       "text/plain; charset=utf-8")

    def log_message(self, *args):
        pass


def serve(port=8765):
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print("docx-html UI running at http://127.0.0.1:%d  (Ctrl+C to stop)" % port)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
