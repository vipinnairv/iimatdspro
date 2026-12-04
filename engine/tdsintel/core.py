"""Shared TDS logic for the scrutiny engine, written fresh in Python so it is an
independent check on the app's own calculations, not a copy of them.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import re
from decimal import Decimal, ROUND_HALF_UP

PAN_RE = re.compile(r"^[A-Z]{5}\d{4}[A-Z]$")
SUFFIX = re.compile(r"\s*-\s*N?FC\s*$", re.I)
TV_RE = re.compile(
    r"on\s*(?:rs\.?\s*)?([\d,]+(?:\.\d+)?)\s*(?:/-)?\s*(?:x|\*|at)\s*(\d+(?:\.\d+)?)\s*(?:%|percent)",
    re.I,
)

# code -> (new section label, old section tag, use)
SEC = {
    "1002": ("392", "192", "Salary (non government employees)"),
    "1023": ("393(1) 6(i) D(a)", "194C", "Contractor, Individual or HUF, 1%"),
    "1024": ("393(1) 6(i) D(b)", "194C", "Contractor, others, 2%"),
    "1008": ("393(1) 2(ii) D(a)", "194I(a)", "Rent, plant and machinery, 2%"),
    "1009": ("393(1) 2(ii) D(b)", "194I(b)", "Rent, land building furniture, 10%"),
    "1026": ("393(1) 6(iii) D(a)", "194J(a)", "Fees for technical services, 2%"),
    "1027": ("393(1) 6(iii) D(b)", "194J(b)", "Professional fees, 10%"),
    "1028": ("393(1) 6(iii) D(b)", "194J", "Director remuneration"),
}
CODE_ORDER = ["1002", "1023", "1024", "1008", "1009", "1026", "1027", "1028"]


def base_name(s):
    return SUFFIX.sub("", str(s or "")).strip()


def key_of(s):
    return re.sub(r"[^A-Z0-9]", "", base_name(s).upper())


def rnd(x):
    """Round to the nearest rupee, a half rupee going up, as Excel ROUND does."""
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def to_float(x, default=0.0):
    try:
        if x is None or x == "":
            return default
        return float(str(x).replace(",", "").replace("/-", "").strip())
    except (ValueError, TypeError):
        return default


def pan_type(pan):
    p = str(pan or "").strip().upper()
    return p[3] if len(p) >= 4 else ""


def nature_of_pan(pan):
    return "Corporate" if pan_type(pan) == "C" else "Other than Corporate"


def section_from_account(acc):
    a = str(acc or "").lower()
    if "salary" in a:
        return "192 B"
    if "contractor" in a:
        return "194 C"
    if "rent" in a:
        return "194 I"
    if "professional" in a or "technical" in a:
        return "194 J"
    return None


def is_tds_account(acc):
    a = str(acc or "")
    return "TDS" in a and "Receivable" not in a


def expected_code(old, rate, pan):
    """Section code the engine expects for an old section, rate and PAN."""
    pt = pan_type(pan)
    old = str(old or "").replace(" ", "")
    if old.startswith("192"):
        return "1002"
    if "194C" in old or old == "194C":
        if pt in ("P", "H"):
            return "1023"
        if pt and pt not in ("P", "H"):
            return "1024"
        return "1023" if rate == 0.01 else "1024"
    if "194I" in old:
        return "1008" if rate == 0.02 else "1009" if rate == 0.1 else ""
    if "194J" in old:
        return "1026" if rate == 0.02 else "1027" if rate == 0.1 else ""
    return ""


def expected_rate(old, pan):
    """Rate the engine expects, where it is fixed by section and PAN type."""
    old = str(old or "").replace(" ", "")
    pt = pan_type(pan)
    if "194C" in old:
        return 0.01 if pt in ("P", "H") else 0.02
    return None  # 194I and 194J depend on the sub section, salary has none


def parse_tv(remark):
    out = []
    for m in TV_RE.finditer(str(remark or "")):
        out.append((float(m.group(1).replace(",", "")), float(m.group(2)) / 100))
    return out


def norm_code(v):
    m = re.search(r"\b(10\d\d)\b", str(v or ""))
    return m.group(1) if m and m.group(1) in SEC else ""
