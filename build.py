"""Builds app/index.html from src/shell.html and src/core.js.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
from pathlib import Path
here = Path(__file__).parent
core = (here / "src" / "core.js").read_text(encoding="utf-8")
shell = (here / "src" / "shell.html").read_text(encoding="utf-8")
out = shell.replace("/*CORE*/", core)
assert "/*CORE*/" not in out
(here / "app" / "index.html").write_text(out, encoding="utf-8")
print("Built app/index.html,", len(out), "characters")
