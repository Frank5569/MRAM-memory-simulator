"""Inline engine.js into the app template -> MemSim_Demo.html (single-file artifact)."""
import pathlib
here = pathlib.Path(__file__).parent
tpl = (here / "app_template.html").read_text(encoding="utf-8")
eng = (here / "engine.js").read_text(encoding="utf-8")
assert "/*ENGINE*/" in tpl
(here / "MemSim_Demo.html").write_text(tpl.replace("/*ENGINE*/", eng), encoding="utf-8")
print("built MemSim_Demo.html")
