"""
只读歌单筛查脚本：复用 weDanceWeb 的归一化 + 哈希精确命中 + 编辑距离模糊匹配，
并对「未知」曲目补充基于子串与序列相似度的深度候选提示。

用法：
  python scripts/screen_order.py path/to/order.txt
  (支持纯歌名每行一首，或 Tab 分隔「曲名\t备注」)
"""

import csv
import json
import os
import sys
from difflib import SequenceMatcher
from pathlib import Path

import opencc
import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
CFG_PATH = ROOT / "config.json"
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8")) if CFG_PATH.exists() else {}
CSV_PATH = ROOT / CFG.get("PATH_MUSIC_INFO", "./music_info.csv")
XLSX_PATH = ROOT / CFG.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
MUSIC_DIR = ROOT / "music"

Decode = lambda x: x.encode("utf-8").decode("unicode-escape")

roman_numerals = {
    "Ⅰ": 1, "Ⅱ": 2, "Ⅲ": 3, "Ⅳ": 4, "Ⅴ": 5, "Ⅵ": 6, "Ⅶ": 7, "Ⅷ": 8, "Ⅸ": 9, "Ⅹ": 10, "Ⅺ": 11, "Ⅻ": 12,
    "ⅰ": 1, "ⅱ": 2, "ⅲ": 3, "ⅳ": 4, "ⅴ": 5, "ⅵ": 6, "ⅶ": 7, "ⅷ": 8, "ⅸ": 9, "ⅹ": 10, "ⅺ": 11, "ⅻ": 12,
}
punctuations = {
    "，": ",", "。": ".", "；": ";", "：": ":", "？": "?", "！": "!",
    "“": '"', "”": '"', "‘": "'", "’": "'", "＂": '"', "・": "·",
}
specials = {"ー": "一"}
try:
    converter = opencc.OpenCC("t2s")
except Exception:
    converter = opencc.OpenCC("t2s.json")


def custom_lower(s: str) -> str:
    s = converter.convert(str(s))
    new_s = []
    for char in s:
        if "A" <= char <= "Z":
            new_s.append(char.lower())
        elif char in roman_numerals:
            new_s.append(str(roman_numerals[char]))
        elif char in punctuations:
            new_s.append(punctuations[char])
        elif char in specials:
            new_s.append(specials[char])
        elif char in (" ", "\u3000", "\xa0", "\t"):
            continue
        else:
            new_s.append(char)
    return "".join(new_s)


def super_clean(s: str) -> str:
    return "".join(ch for ch in custom_lower(s) if ch.isalnum())


def levenshtein_distance(s1: str, s2: str) -> int:
    if len(s1) < len(s2):
        return levenshtein_distance(s2, s1)
    if len(s2) == 0:
        return len(s1)
    prev = list(range(len(s2) + 1))
    for i, c1 in enumerate(s1):
        curr = [i + 1]
        for j, c2 in enumerate(s2):
            curr.append(min(prev[j + 1] + 1, curr[j] + 1, prev[j] + (c1 != c2)))
        prev = curr
    return prev[-1]


def load_db():
    music_info = {}
    if CSV_PATH.exists():
        with open(CSV_PATH, "r", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                if row.get("Name"):
                    music_info[Decode(row["Name"])] = {
                        "path": Decode(row["Path"]),
                        "begin": row.get("Begin", "-1"),
                        "end": row.get("End", "-1"),
                    }

    disk_files = {}
    if MUSIC_DIR.exists():
        for root, _, files in os.walk(MUSIC_DIR):
            for fn in files:
                if fn.lower().endswith((".mp3", ".flac", ".wav", ".ogg", ".m4a")):
                    p = Path(root) / fn
                    disk_files[p.stem] = {
                        "path": str(p.relative_to(ROOT)),
                        "category": str(Path(root).relative_to(MUSIC_DIR)),
                    }

    exact_map, alias_cache, aliases_by_std = {}, [], {}
    if XLSX_PATH.exists():
        wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
        sheet = wb.active
        for idx, row in enumerate(sheet.iter_rows(values_only=True)):
            if idx == 0 or not row or row[0] is None:
                continue
            clean = [str(x).strip() if x is not None else None for x in row]
            std = clean[0]
            raw_aliases = [x for x in clean if x]
            aliases_by_std[std] = raw_aliases
            norm_aliases = []
            for x in raw_aliases:
                nx = custom_lower(x)
                if nx:
                    norm_aliases.append(nx)
                    exact_map.setdefault(nx, [])
                    if std not in exact_map[nx]:
                        exact_map[nx].append(std)
            if norm_aliases:
                alias_cache.append((std, norm_aliases))
        wb.close()

    all_std = set(music_info) | set(aliases_by_std) | set(disk_files)
    corpus = []
    for std in sorted(all_std):
        als = aliases_by_std.get(std, [std])
        corpus.append({
            "std": std,
            "aliases": als,
            "clean_aliases": [super_clean(a) for a in als],
            "on_disk": std in disk_files,
            "category": disk_files.get(std, {}).get("category", ""),
            "begin": music_info.get(std, {}).get("begin", "-1"),
            "end": music_info.get(std, {}).get("end", "-1"),
        })
    return exact_map, alias_cache, corpus, {c["std"]: c for c in corpus}


def query_single(q: str, exact_map, alias_cache):
    q_ = custom_lower(q)
    if not q_:
        return "", "empty"
    if q_ in exact_map:
        matched = exact_map[q_]
        return (matched[0] if len(matched) == 1 else matched), "exact"

    score = {}
    len_q = len(q_)
    for std_name, norm_aliases in alias_cache:
        for s in norm_aliases:
            if not s:
                continue
            len_s = len(s)
            threshold = 0.2 * min(len_s, len_q)
            if abs(len_s - len_q) > threshold:
                continue
            d = levenshtein_distance(q_, s)
            if d <= threshold and (std_name not in score or d < score[std_name]):
                score[std_name] = d
    if not score:
        return "", "none"
    min_val = min(score.values())
    names = [k for k, v in score.items() if v == min_val]
    return (names[0] if len(names) == 1 else names), f"lev({min_val})"


def deep_candidates(q: str, corpus, top_k: int = 5):
    qc = super_clean(q)
    if not qc:
        return []
    scored = []
    for item in corpus:
        best, best_al = 0.0, item["std"]
        for al, ca in zip(item["aliases"], item["clean_aliases"]):
            if not ca:
                continue
            if qc == ca:
                sc = 1.0
            elif qc in ca or ca in qc:
                sc = 0.65 + 0.34 * (min(len(qc), len(ca)) / max(len(qc), len(ca)))
            else:
                sc = SequenceMatcher(None, qc, ca).ratio()
            if sc > best:
                best, best_al = sc, al
        if best >= 0.42:
            scored.append((best, item["std"], best_al, item["category"]))
    scored.sort(key=lambda x: x[0], reverse=True)
    return scored[:top_k]


def main():
    if len(sys.argv) < 2:
        print("用法: python scripts/screen_order.py <歌单文件路径.txt>")
        sys.exit(1)

    order_path = Path(sys.argv[1])
    exact_map, alias_cache, corpus, corpus_map = load_db()
    print(f"已加载曲库: {len(corpus)} 首")

    lines = order_path.read_text(encoding="utf-8").splitlines()
    seen = {}
    counts = {"找到": 0, "复数": 0, "重复": 0, "未知": 0}
    unknowns, multis, dups = [], [], []

    for line_no, raw in enumerate(lines, 1):
        if not raw.strip():
            continue
        cols = [c.strip() for c in raw.split("\t")]
        title = cols[0]
        note = cols[1] if len(cols) > 1 else ""
        if line_no == 1 and title in ("曲目名", "歌名", "歌曲名", "名称"):
            continue
        res, method = query_single(title, exact_map, alias_cache)
        if res == "":
            counts["未知"] += 1
            unknowns.append((line_no, title, note, deep_candidates(title, corpus, top_k=3)))
        elif isinstance(res, list):
            counts["复数"] += 1
            multis.append((line_no, title, note, res))
        elif res in seen:
            counts["重复"] += 1
            dups.append((line_no, title, res, seen[res]))
        else:
            counts["找到"] += 1
            seen[res] = line_no

    print("筛查统计:", counts)
    if dups:
        print("\n=== 重复 ===")
        for ln, t, std, first_ln in dups:
            print(f"  L{ln} {t} -> {std} (与 L{first_ln} 重复)")
    if multis:
        print("\n=== 复数（多版本） ===")
        for ln, t, note, cands in multis:
            print(f"  L{ln} {t} [{note}]:")
            for c in cands:
                info = corpus_map.get(c, {})
                print(f"    - {c} ({info.get('begin')}~{info.get('end')}s)")
    if unknowns:
        print("\n=== 未知（含深度候选） ===")
        for ln, t, note, cands in unknowns:
            print(f"  L{ln} {t} [{note}]:")
            for sc, std, al, cat in cands:
                print(f"    ({sc:.2f}) {std} [via: {al}]")


if __name__ == "__main__":
    main()
