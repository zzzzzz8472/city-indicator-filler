# -*- coding: utf-8 -*-
"""OCR helpers for statistical-yearbook image tables.

Downloads a table image (cached), runs PaddleOCR's lightweight ONNX implementation
(rapidocr_onnxruntime, Apache-2.0, https://github.com/RapidAI/RapidOCR), caches the
raw OCR tokens, and exposes them grouped into table rows.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
from pathlib import Path

import requests

HERE = Path(__file__).resolve().parent
CACHE_DIR = Path(os.environ.get("YEARBOOK_CACHE", HERE.parent / ".cache"))
CACHE_DIR.mkdir(parents=True, exist_ok=True)
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36")

_engine = None


def _ocr():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _engine = RapidOCR()
    return _engine


def fetch_image(url: str, name: str) -> Path:
    img_dir = CACHE_DIR / "images"
    img_dir.mkdir(exist_ok=True)
    p = img_dir / (name + ".jpg")
    if not p.exists() or p.stat().st_size < 1000:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=60)
        r.raise_for_status()
        p.write_bytes(r.content)
    return p


def ocr_tokens(image_path: Path) -> list[dict]:
    """Return cached OCR tokens: [{x, y, text, score}]."""
    key = hashlib.md5(image_path.read_bytes()[:200000] + str(image_path.stat().st_size).encode()).hexdigest()
    cache = CACHE_DIR / "ocr" / f"{key}.json"
    cache.parent.mkdir(exist_ok=True)
    if cache.exists():
        return json.loads(cache.read_text(encoding="utf-8"))
    res, _ = _ocr()(str(image_path))
    tokens = []
    for box, text, score in res or []:
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        tokens.append({"x": sum(xs) / 4, "y": sum(ys) / 4, "text": text, "score": float(score)})
    cache.write_text(json.dumps(tokens, ensure_ascii=False), encoding="utf-8")
    return tokens


def group_rows(tokens: list[dict], tol: float = 14) -> list[dict]:
    """Cluster tokens into rows by y-centre. Returns [{y, cells:[(x,text)]}]."""
    items = sorted(tokens, key=lambda t: (t["y"], t["x"]))
    rows: list[dict] = []
    for t in items:
        if rows and abs(t["y"] - rows[-1]["y"]) <= tol:
            rows[-1]["cells"].append((t["x"], t["text"]))
            rows[-1]["y"] = (rows[-1]["y"] * (len(rows[-1]["cells"]) - 1) + t["y"]) / len(rows[-1]["cells"])
        else:
            rows.append({"y": t["y"], "cells": [(t["x"], t["text"])]})
    for r in rows:
        r["cells"].sort()
    return rows


def row_text(row: dict) -> str:
    return " | ".join(t for _, t in row["cells"])


_NUM_RE = re.compile(r"^-?\d[\d,，]*(?:\.\d+)?$")


def to_num(s: str):
    s = s.replace(",", "").replace("，", "").replace(" ", "")
    s = s.replace("O", "0").replace("o", "0").replace("l", "1").replace("I", "1")
    if s.endswith("%"):
        s = s[:-1]
    if not _NUM_RE.match(s):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def numbers_in_row(row: dict, min_x: float = 0) -> list[float]:
    out = []
    for x, t in row["cells"]:
        if x < min_x:
            continue
        v = to_num(t)
        if v is not None:
            out.append(v)
    return out


def cells_with_nums(row: dict) -> list[tuple[float, float]]:
    out = []
    for x, t in row["cells"]:
        v = to_num(t)
        if v is not None:
            out.append((x, v))
    return out


def pick_by_x(row: dict, x_target: float, tol: float = 45):
    best = None
    for x, t in row["cells"]:
        v = to_num(t)
        if v is None:
            continue
        d = abs(x - x_target)
        if d <= tol and (best is None or d < best[0]):
            best = (d, v)
    return None if best is None else best[1]


def find_row(rows: list[dict], city: str, skip_markers=("①", "#", "＃"), y_min: float = 0):
    """Return the first row for a city (excluding sub-city rows like 石家庄市① / #辛集)."""
    cands = []
    for r in rows:
        if r["y"] < y_min:
            continue
        txt = row_text(r)
        if not txt.startswith(city):
            continue
        if any(m in txt for m in skip_markers):
            continue
        cands.append(r)
    return cands[0] if cands else None


def find_row_containing(rows: list[dict], keyword: str, y_min: float = 0):
    for r in rows:
        if r["y"] >= y_min and keyword in row_text(r):
            return r
    return None
