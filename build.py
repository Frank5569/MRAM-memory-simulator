"""Build MemSim.

MemSim_Demo.html  - page body for the Claude artifact (the artifact host adds <html>/<head>).
index.html        - complete standalone page for GitHub Pages or opening locally.
"""
import pathlib

here = pathlib.Path(__file__).parent
tpl = (here / "app_template.html").read_text(encoding="utf-8")
eng = (here / "engine.js").read_text(encoding="utf-8")
assert "/*ENGINE*/" in tpl
body = tpl.replace("/*ENGINE*/", eng)
(here / "MemSim_Demo.html").write_text(body, encoding="utf-8")

standalone = (
    "<!doctype html>\n<html lang=\"en\">\n<head>\n"
    "<meta charset=\"utf-8\">\n"
    "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n"
    "<meta name=\"description\" content=\"MemSim: browser-based demo simulator for MRAM memory subsystems with an SRAM cache. All parameters are estimates.\">\n"
    "<style>html{color-scheme:light}:root{padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}"
    "body{margin:0;font:14px system-ui,sans-serif}img{max-width:100%}[hidden]{display:none!important}</style>\n"
    "</head>\n<body>\n" + body + "\n</body>\n</html>\n"
)
(here / "index.html").write_text(standalone, encoding="utf-8")
print("built MemSim_Demo.html and index.html")
