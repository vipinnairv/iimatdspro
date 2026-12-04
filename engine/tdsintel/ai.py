"""Optional language model summary of the findings. Off by default.

Privacy: this is the only part of the engine that can send anything off the
machine. It is disabled unless you pass --ai and a key. Even then it sends only
the findings text, with PANs blanked out first, never the GL dumps, the working
or the master. Supplier names in a finding are not removed, so turn this on only
if you accept sending those few names to the model's API. Everything else in the
engine runs fully on your machine.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import os
import re

_PAN = re.compile(r"\b[A-Z]{5}\d{4}[A-Z]\b")


def _redact(text):
    return _PAN.sub("[PAN]", text)


def summarize(findings, enabled=False, api_key=None, model=None):
    """Return a short narrative, or None if the summary is off or cannot run."""
    if not enabled:
        return None
    key = api_key or os.environ.get("ANTHROPIC_API_KEY")
    model = model or os.environ.get("ANTHROPIC_MODEL")
    if not key:
        return "AI summary skipped: no API key (set ANTHROPIC_API_KEY or pass --ai-key)."
    if not model:
        return "AI summary skipped: no model set (set ANTHROPIC_MODEL or pass --ai-model with the current model id)."
    try:
        import anthropic  # noqa: lazy, optional dependency
    except ImportError:
        return "AI summary skipped: the 'anthropic' package is not installed (pip install anthropic)."

    lines = [f"{f.level}: {f.area} / {f.check} [{f.where}] {f.message}" for f in findings.sorted()]
    body = _redact("\n".join(lines)) or "No findings."
    prompt = (
        "You are reviewing the output of a deterministic TDS scrutiny tool for an "
        "Indian finance team. Below are its findings, with PANs blanked. Write a short, "
        "plain summary: what to fix first, any pattern across the findings, and what looks "
        "safe to ignore. No markdown headings, no stock phrases. Findings:\n\n" + body
    )
    try:
        client = anthropic.Anthropic(api_key=key)
        msg = client.messages.create(
            model=model, max_tokens=700,
            messages=[{"role": "user", "content": prompt}],
        )
        return "".join(getattr(b, "text", "") for b in msg.content).strip()
    except Exception as e:  # noqa: any API error should not crash the run
        return f"AI summary skipped: the API call failed ({type(e).__name__}: {e})."
