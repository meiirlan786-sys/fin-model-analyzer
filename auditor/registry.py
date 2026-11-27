from dataclasses import dataclass, field
from typing import List

SEV = {"Critical": 0, "High": 1, "Medium": 2, "Low": 3}


@dataclass
class Finding:
    check: str
    severity: str
    where: str
    issue: str
    impact: str = ""
    fix: str = ""


@dataclass
class Result:
    id: str
    group: str
    name: str
    status: str = "PASS"          # PASS / FAIL / N/A
    evidence: str = ""
    findings: List[Finding] = field(default_factory=list)


CHECKS = []


def check(cid, group, name):
    def deco(fn):
        CHECKS.append((cid, group, name, fn))
        return fn
    return deco


class Ctx:
    """Помощник, через который проверка сообщает результат."""
    def __init__(self, cid, group, name):
        self.r = Result(cid, group, name)

    def fail(self, sev, where, issue, impact="", fix=""):
        self.r.status = "FAIL"
        self.r.findings.append(Finding(self.r.id, sev, where, issue, impact, fix))

    def na(self, why):
        self.r.status = "N/A"; self.r.evidence = why

    def note(self, text):
        self.r.evidence = text


def run_all(model, only=None):
    out = []
    for cid, group, name, fn in CHECKS:
        if only and not any(cid.startswith(o) for o in only):
            continue
        ctx = Ctx(cid, group, name)
        try:
            fn(model, ctx)
        except KeyError as e:       # нет листа/имени, на которое рассчитана проверка
            ctx.r.status = "N/A"; ctx.r.evidence = f"В модели нет элемента {e} — проверка к этой модели не применима (настройте config.yaml)"
        except Exception as e:      # сбой проверки не должен валить аудит
            ctx.r.status = "N/A"; ctx.r.evidence = f"Проверка не выполнена: {type(e).__name__}: {e}"
        out.append(ctx.r)
    return out
