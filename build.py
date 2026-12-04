"""Builds app/index.html from src/shell.html and src/core.js.
Also writes docs/index.html, the same page, which GitHub Pages serves.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
from pathlib import Path
here = Path(__file__).parent
core = (here / "src" / "core.js").read_text(encoding="utf-8")
shell = (here / "src" / "shell.html").read_text(encoding="utf-8")
out = shell.replace("/*CORE*/", core)
assert "/*CORE*/" not in out
(here / "app" / "index.html").write_text(out, encoding="utf-8")
docs = here / "docs"
docs.mkdir(exist_ok=True)
(docs / "index.html").write_text(out, encoding="utf-8")
# .nojekyll stops GitHub Pages from running the files through Jekyll
(docs / ".nojekyll").write_text("", encoding="utf-8")
print("Built app/index.html and docs/index.html,", len(out), "characters")
