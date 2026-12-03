"""Builds "Data Cleaner.html" beside this file: one page that holds its library, fonts and icon.

    python3 build.py

Reads VERSION, src/, vendor/ and icon/. On a Mac it also sets the file's Finder icon, which git
does not carry.
"""
import base64, pathlib, re, subprocess, sys
from urllib.parse import quote

HERE = pathlib.Path(__file__).resolve().parent
rd = lambda p: (HERE / p).read_text(encoding="utf-8")
b64 = lambda p: base64.b64encode((HERE / p).read_bytes()).decode()
version = rd("VERSION").strip()

faces = []
for sub, w, u, rng in re.findall(r"/\* ([\w-]+) \*/\s*@font-face \{.*?font-weight: (\d+);.*?url\((.*?)\).*?unicode-range: (.*?);", rd("vendor/plex.css"), re.S):
    if sub in ("thai", "latin"):
        faces.append(f"@font-face{{font-family:Plex;font-weight:{w};font-display:block;src:url(data:font/woff2;base64,{b64('vendor/' + u.split('/')[-1])}) format('woff2');unicode-range:{rng}}}")
lib = rd("vendor/xlsx.full.min.js").replace("<!--", "<\\!--").replace("</script", "<\\/script")
fav = "data:image/svg+xml," + quote(rd("icon/small.svg").strip(), safe="/:=' ").replace("%22", "'")
app = "\n".join(rd("src/" + f) for f in ("i18n.js", "core.js", "ui.js")).replace("__VERSION__", version)

html = f"""<!DOCTYPE html>
<!-- Data Cleaner {version}. Copyright (c) 2026 Pun Vitit. MIT licence.
     Source, licence and notices: https://github.com/punvitit/data-cleaner -->
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Data Cleaner</title>
<meta name="version" content="{version}">
<link rel="icon" type="image/svg+xml" href="{fav}">
<link rel="apple-touch-icon" href="data:image/png;base64,{b64('icon/256.png')}">
<meta name="apple-mobile-web-app-title" content="Data Cleaner">
<meta name="theme-color" content="#17624a">
<script type="application/json" id="claude-artifacts-manifest">{{"permissions": []}}</script>
<script>
/* The page forbids itself the network, so nothing in a sheet can leave. Opened as a file it does so
   here, before anything else runs. From a web address it does so at the foot of the page, once it
   knows it is not inside Claude, whose frame brings its own rules and a bridge this would cut. */
function ssLock(){{if(document.querySelector('meta[http-equiv=Content-Security-Policy]'))return;const m=document.createElement('meta');m.httpEquiv='Content-Security-Policy';m.content="default-src 'none';script-src 'unsafe-inline';style-src 'unsafe-inline';img-src data: blob:;font-src data:;connect-src 'none';form-action 'none';base-uri 'none'";document.head.append(m)}}
if(location.protocol==='file:')ssLock();
</script>
<style>
{rd('src/app.css')}</style>
</head>
<body>
{rd('src/body.html')}
<!-- SheetJS CE 0.20.3, (C) SheetJS LLC, Apache-2.0, https://www.apache.org/licenses/LICENSE-2.0, sheetjs.com. Inside the file so it works with no internet. -->
<script>{lib}</script>
<script>
{{
{app}
}}
</script>
<script>if(!window.claude?.use)ssLock()</script>
<!-- IBM Plex Sans Thai Looped, (C) 2017 IBM Corp. with Reserved Font Name "Plex", SIL OFL 1.1, https://openfontlicense.org -->
<style>
{chr(10).join(faces)}
</style>
</body>
</html>
"""
out = HERE / "Data Cleaner.html"
out.write_text(html, encoding="utf-8")
if sys.platform == "darwin":
    subprocess.run(["osascript", "-l", "JavaScript", str(HERE / "icon/set-icon.js"), str(HERE / "icon/DataCleaner.icns"), str(out)], check=True, capture_output=True)
print(f"{out.name} {version} {len(html.encode()):,} bytes")
