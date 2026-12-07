#!/usr/bin/env python3
"""SDG alignment check: does an event's text support the SDGs it was tagged with?

How it works (no paid service, nothing leaves the computer / GitHub runner):
  1. A small free AI language model (BAAI bge-small-en-v1.5, via the fastembed
     library) turns the event's title + description + objective into a
     "meaning vector", and does the same for each of the 17 SDG profiles in
     docs/sdgs.json. How close two vectors are = how close the meanings are.
  2. A keyword list per SDG (also in docs/sdgs.json) adds evidence that can be
     shown to people ("matched: workshop, training").
  3. Each tagged SDG is ranked against all 17. A tagged SDG that ranks near the
     top fits; one that ranks low, with no keyword evidence, is flagged.
If the model can't be loaded, the keyword evidence alone is used.

Used by import_export.py (RSMS export) and scrape.py (website events). Only the
verdict is stored, never the description text.
"""
import json, re
from functools import lru_cache
from pathlib import Path

HERE = Path(__file__).resolve().parent
GOALS = json.loads((HERE / "docs" / "sdgs.json").read_text())["goals"]
BY_N = {g["n"]: g for g in GOALS}
_NAME_TO_N = {}
for g in GOALS:
    for k in (g["name"], g["short"]):
        _NAME_TO_N[re.sub(r"[^a-z]", "", k.lower())] = g["n"]
_NAME_TO_N.update({"industryinnovationandinfrastructure": 9, "peacejusticeandstronginstitutions": 16,
                   "decentwork": 8, "goodhealth": 3, "sustainablecities": 11, "responsibleconsumption": 12,
                   "industryinnovation": 9, "peacejustice": 16, "cleanwater": 6, "cleanenergy": 7})
NOT_CONNECTED = "none"   # marker for "Not Connected with SDG"
MODEL_NAME = "BAAI/bge-small-en-v1.5"
QUERY = "Represent this sentence for searching relevant passages: "
VERSION = 1  # bump to re-check every event after changing the method or the profiles


def parse_sdgs(items):
    """'Quality Education (SDG-4)', 'Quality Education', '4' ... -> sorted SDG numbers.
    Returns [] for nothing/Nil, or ['none'] when marked 'Not Connected with SDG'."""
    if isinstance(items, str):
        items = items.split("\n")
    out = set()
    for raw in items or []:
        s = (raw or "").strip()
        if not s or s.lower() in ("nil", "-", "na", "n/a"):
            continue
        if "not connected" in s.lower():
            return [NOT_CONNECTED]
        m = re.search(r"SDG\s*-?\s*(\d{1,2})", s, re.I)
        if m and 1 <= int(m.group(1)) <= 17:
            out.add(int(m.group(1)))
            continue
        key = re.sub(r"[^a-z]", "", s.lower())
        if key in _NAME_TO_N:
            out.add(_NAME_TO_N[key])
        elif key.isdigit() and 1 <= int(key) <= 17:
            out.add(int(key))
    return sorted(out)


def clean_text(s):
    s = re.sub(r"<[^>]+>", " ", s or "")
    return " ".join(s.replace("\xa0", " ").split())


def _words(s):
    return re.findall(r"[a-z0-9][a-z0-9'&+-]*", s.lower())


def keyword_hits(text):
    t = " " + " ".join(_words(text)) + " "
    hits = {}
    for g in GOALS:
        found = [k for k in g["keywords"] if f" {k} " in t]
        if found:
            hits[g["n"]] = found
    return hits


@lru_cache(maxsize=1)
def _model():
    try:
        from fastembed import TextEmbedding
        import os
        m = TextEmbedding(MODEL_NAME, cache_dir=os.environ.get("FASTEMBED_CACHE_PATH",
                                                              os.path.expanduser("~/.cache/fastembed")))
        profiles = [f'{g["name"]}. {g["about"]} {g["profile"]}' for g in GOALS]
        vecs = list(m.embed(profiles))
        return m, vecs
    except Exception as e:  # library or model download unavailable: keyword-only
        print("SDG check: AI model unavailable, using keywords only:", e)
        return None, None


def similarities(texts):
    """Cosine similarity of each text with each SDG profile -> list of {n: sim}."""
    m, vecs = _model()
    if m is None:
        return [None] * len(texts)
    import numpy as np
    P = np.array(vecs)
    P = P / np.linalg.norm(P, axis=1, keepdims=True)
    out = []
    for v in m.embed([QUERY + t for t in texts]):
        v = np.array(v)
        sims = P @ (v / np.linalg.norm(v))
        out.append({g["n"]: float(s) for g, s in zip(GOALS, sims)})
    return out


def judge(title, details, organiser, tagged, sims, etype=""):
    """details = description / objective / write-up text (title excluded)."""
    title, details = clean_text(title), clean_text(details)
    text = f"{title}. {details}".strip(". ")
    hits = keyword_hits(text + " " + (organiser or "") + " " + (etype or ""))
    title_words = set(_words(title))
    extra = [w for w in _words(details) if w not in title_words and len(w) > 2]
    # partnership is about who ran it: an outside body named in the organiser line counts
    if re.search(r"in association with|in collaboration with|jointly|\bmou\b", organiser or "", re.I):
        hits.setdefault(17, []).append("joint organiser")

    score = {}
    for g in GOALS:
        n = g["n"]
        base = sims[n] if sims else 0.0
        score[n] = base + 0.015 * min(len(hits.get(n, [])), 4)
    ranked = sorted(score, key=lambda n: -score[n])
    rank = {n: i + 1 for i, n in enumerate(ranked)}
    top = score[ranked[0]]

    # Quality Education and Industry & Innovation apply to most events in an engineering
    # college, so they are flagged only when clearly unrelated.
    generic = {4, 9}

    def fits(n):
        k = len(hits.get(n, []))
        if sims is None:
            return "fits" if k else "weak"
        if rank[n] <= 4 or k >= 2 or (k == 1 and rank[n] <= 8) or score[n] >= top - 0.025:
            return "fits"
        if k == 0 and rank[n] >= (13 if n in generic else 10):
            return "no"
        return "weak"

    # suggest only goals the AI ranks near the top AND that have word evidence in the text
    # (Partnerships only when the text itself speaks of a partnership/MoU, not just a co-organiser)
    def evidence(n):
        h = [w for w in hits.get(n, []) if w != "joint organiser"]
        return bool(h) if n != 17 else any(w in ("mou", "memorandum", "partnership", "partnerships", "collaboration",
                                                    "signing", "alliance") for w in h)
    suggest = [n for n in ranked[:5] if evidence(n)][:2]
    res = {"v": VERSION}
    if len(_words(text)) < 3:
        res.update(status="unclear", note="Title and description are too short to check.")
        return res
    if not tagged:
        res.update(status="none", suggest=suggest, note="No SDG has been mapped.")
        return res
    if tagged == [NOT_CONNECTED]:
        res.update(status="notconnected", suggest=suggest if any(hits.get(n) for n in suggest) else [])
        return res
    per = {n: fits(n) for n in tagged}
    bad = [n for n in tagged if per[n] == "no"]
    weak = [n for n in tagged if per[n] == "weak"]
    res["per"] = {str(n): per[n] for n in tagged}
    better = [n for n in suggest if n not in tagged]
    if bad:
        res.update(status="mismatch", bad=bad, suggest=better)
    elif weak and len(weak) == len(tagged):
        res.update(status="weak", weak=weak, suggest=better)
    else:
        res.update(status="aligned")
        if weak:
            res["weak"] = weak
    if len(extra) < 4:
        res["thin"] = 1  # description adds little beyond the title; verdict rests mostly on the title
    ev = {str(n): hits[n][:4] for n in set(tagged) | set(res.get("suggest", [])) if n != NOT_CONNECTED and hits.get(n)}
    if ev:
        res["why"] = ev
    return res


def check_many(rows):
    """rows: list of dicts with title, details, organiser, sdgs (list as from parse_sdgs).
    Returns a list of verdict dicts in the same order."""
    texts = [f'{clean_text(r.get("type", ""))}: {clean_text(r["title"])}. {clean_text(r["details"])[:1500]}' for r in rows]
    sims = similarities(texts) if rows else []
    return [judge(r["title"], r["details"], r.get("organiser", ""), r["sdgs"], s, r.get("type", ""))
            for r, s in zip(rows, sims)]


if __name__ == "__main__":
    import sys
    print(json.dumps(check_many([{"title": sys.argv[1], "details": " ".join(sys.argv[3:]),
                                  "sdgs": parse_sdgs(sys.argv[2].split(","))}]), indent=1))
