# The web page

```bash
python -m docx_html serve
```

This opens http://127.0.0.1:8765. The page runs on your own computer; files are
not stored or sent anywhere. Use `--port` for another port.

The page has two tabs.

## Word → HTML

1. **Choose the kind of HTML.** Plain HTML is selected by default. Exact copy is
   the other choice.
2. **Choose a Word document.** Drop a `.docx` file or pick one.
3. **Your HTML file.** Download it. The right side shows the HTML as a browser
   displays it. Anything left out of plain HTML is listed.

## HTML → Word

1. **Choose an HTML file.**
2. **Choose the Word file to copy the look from.** This is the template. It is
   needed for plain HTML and not for exact-copy HTML.
3. **Your Word document.** Press *Create Word document* and download it.
   Warnings are listed if part of the HTML was not understood.

## The same thing over HTTP

The page uses two endpoints, which a script can call as well:

| Request | Body | Answer |
|---|---|---|
| `POST /api/to-html?name=FILE.docx` | the Word file | exact-copy HTML |
| `POST /api/to-html?name=FILE.docx&mode=plain` | the Word file | plain HTML |
| `POST /api/to-docx?name=FILE.html` | the HTML, with the template when plain | the Word file |

See `docx_html/server.py` for how the template is sent and how notes and
warnings come back.
