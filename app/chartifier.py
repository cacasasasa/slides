# app/chartifier.py
from __future__ import annotations
import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Dict

from app.models import ChartSpec, Series  # 直接复用模型

_NUM = r"(?P<num>-?\d+(?:\.\d+)?)"
_PCT = re.compile(fr"{_NUM}\s*%")
_YEAR = re.compile(r"(?P<y>20\d{2})\s*年")
_QUARTER = re.compile(r"(?:Q|q)(?P<q>[1-4])|(?P<cq>[一二三四])季度")
_MONTH = re.compile(r"(?P<m>1[0-2]|0?[1-9])\s*月")
_UNITED = re.compile(fr"{_NUM}\s*(亿|万|千|百|元|人民币|美元|人|次|单|笔|家|个|篇|亿 次|亿元|万元)")
_PAIR_YEAR_NUM = re.compile(fr"(20\d{{2}})\s*年[：:，,\s]*{_NUM}\s*(%|亿|万|千|元|人民币|美元)?")
_PAIR_Q_NUM = re.compile(fr"(?:Q|q)([1-4])[：:，,\s]*{_NUM}\s*%?")
_PAIR_MON_NUM = re.compile(fr"([1-9]|1[0-2])\s*月[：:，,\s]*{_NUM}\s*%?")

_CHN_Q = {"一":1,"二":2,"三":3,"四":4}

def _to_float(x: str) -> Optional[float]:
    try: return float(x)
    except Exception: return None

def _scale_unit(v: float, unit: Optional[str]) -> float:
    if not unit: return v
    if unit in ("亿","亿元"): return v*1e8
    if unit in ("万","万元"): return v*1e4
    if unit in ("千",): return v*1e3
    return v

def _dedup_keep_order(items: List[str]) -> List[str]:
    seen, out = set(), []
    for s in items:
        if s not in seen:
            out.append(s); seen.add(s)
    return out

def _extract_pairs(text: str) -> Dict[str, float]:
    pairs: Dict[str, float] = {}
    for y, num, unit in _PAIR_YEAR_NUM.findall(text):
        v = _to_float(num)
        if v is None: continue
        pairs[f"{y}年"] = _scale_unit(v, unit if unit and unit not in ("%",) else None)
    for q, num in _PAIR_Q_NUM.findall(text):
        v = _to_float(num)
        if v is None: continue
        pairs[f"Q{q}"] = v
    for m, num in _PAIR_MON_NUM.findall(text):
        v = _to_float(num)
        if v is None: continue
        m = int(m); pairs[f"{m}月"] = v
    return pairs

def _collect_time_buckets(text: str) -> Tuple[List[str], List[str], List[str]]:
    years  = [m.group("y")+"年" for m in _YEAR.finditer(text)]
    quarts = []
    for m in _QUARTER.finditer(text):
        if m.group("q"):   quarts.append(f"Q{m.group('q')}")
        elif m.group("cq"): quarts.append(f"Q{_CHN_Q.get(m.group('cq'), '')}")
    months = [f"{int(m.group('m'))}月" for m in _MONTH.finditer(text)]
    return _dedup_keep_order(years), _dedup_keep_order(quarts), _dedup_keep_order(months)

def infer_chart_from_text(title: str, bullets: List[str], detail: Optional[str]) -> Optional[ChartSpec]:
    chunks: List[str] = []
    if title: chunks.append(title)
    chunks += (bullets or [])
    if detail: chunks.append(detail)
    text = "。".join(chunks)

    pairs = _extract_pairs(text)
    if len(pairs) >= 3:
        cats = list(pairs.keys())
        vals = [pairs[c] for c in cats]
        t = "line" if (all(c.endswith("年") for c in cats) or all(c.startswith("Q") for c in cats) or all(c.endswith("月") for c in cats)) else "column"
        return ChartSpec(type=t, categories=cats, series=[Series(name="数值", values=vals)])

    years, quarts, months = _collect_time_buckets(text)
    pcts = [ _to_float(m.group("num")) for m in _PCT.finditer(text) ]
    pcts = [ p for p in pcts if p is not None ]
    if (len(months) >= 3 or len(quarts) >= 3 or len(years) >= 3) and len(pcts) >= 3:
        cats = months or quarts or years
        vals = pcts[:len(cats)] + [0.0] * max(0, len(cats)-len(pcts))
        return ChartSpec(type="line", categories=cats, series=[Series(name="占比(%)", values=vals)])

    unit_nums = [ (_to_float(m.group("num")), m.group(1)) for m in _UNITED.finditer(text) ]
    unit_nums = [ (_scale_unit(v, u), u) for v, u in unit_nums if v is not None ]
    if len(unit_nums) >= 3:
        cats = [f"指标{i+1}" for i in range(len(unit_nums))]
        vals = [v for v, _ in unit_nums][:len(cats)]
        return ChartSpec(type="column", categories=cats, series=[Series(name="指标值", values=vals)])

    return None
