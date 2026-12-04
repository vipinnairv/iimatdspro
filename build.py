"""Builds app/index.html from src/shell.html and src/core.js.
Also writes docs/index.html, the same page, which GitHub Pages serves.
GitHub Pages must be set to the docs folder on main, so only the built app
is public and the rest of the repo (source, tools, CLAUDE.md) is not.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
from pathlib import Path
here = Path(__file__).parent
core = (here / "src" / "core.js").read_text(encoding="utf-8")
shell = (here / "src" / "shell.html").read_text(encoding="utf-8")
out = shell.replace("/*CORE*/", core)
assert "/*CORE*/" not in out
(here / "app" / "index.html").write_text(out, encoding="utf-8")
# docs folder is the GitHub Pages source. It holds only the built app, so
# nothing else in the repo is served on the public site.
docs = here / "docs"
docs.mkdir(exist_ok=True)
(docs / "index.html").write_text(out, encoding="utf-8")
(docs / ".nojekyll").write_text("", encoding="utf-8")
print("Built app/index.html and docs/index.html,", len(out), "characters")
