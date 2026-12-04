"""A finding is one point the engine wants a human to look at.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
from dataclasses import dataclass, field

# severity order, worst first
LEVELS = ["High", "Medium", "Low", "Info"]
_RANK = {lvl: i for i, lvl in enumerate(LEVELS)}


@dataclass
class Finding:
    area: str          # Working, Master, Return, Cross-period, Anomaly
    level: str         # High, Medium, Low, Info
    check: str         # short name of the check
    where: str         # row, voucher, supplier, file, wherever it was seen
    message: str       # plain words, what and why
    source: str = ""   # which file it came from

    def rank(self):
        return _RANK.get(self.level, len(LEVELS))


class Findings:
    def __init__(self):
        self.items = []

    def add(self, area, level, check, where, message, source=""):
        self.items.append(Finding(area, level, check, where, str(message), source))

    def extend(self, other):
        self.items.extend(other.items if isinstance(other, Findings) else other)

    def sorted(self):
        return sorted(self.items, key=lambda f: (f.rank(), f.area, f.check))

    def counts(self):
        c = {lvl: 0 for lvl in LEVELS}
        for f in self.items:
            c[f.level] = c.get(f.level, 0) + 1
        return c

    def __len__(self):
        return len(self.items)
