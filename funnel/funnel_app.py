import csv
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import opencc
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from pydub import AudioSegment

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

FUNNEL_CODE_DIR = Path(__file__).resolve().parent
ROOT = FUNNEL_CODE_DIR.parent
DRAFTS_DIR = FUNNEL_CODE_DIR / "drafts"
DRAFTS_DIR.mkdir(parents=True, exist_ok=True)

FUNNEL_DIR = ROOT / "漏斗"
MUSIC_DIR = ROOT / "music"
CONFIG_PATH = ROOT / "config.json"
DRAFTS_PATH = DRAFTS_DIR / "funnel_drafts.json"
PENDING_INGEST_PATH = DRAFTS_DIR / "pending_ingest.json"
PATCH_OUTPUT_PATH = DRAFTS_DIR / "ingest_patch.json"
CUTS_PATH = ROOT / "music_cuts.json"
UI_HTML_PATH = FUNNEL_CODE_DIR / "funnel_ui.html"

FUNNEL_DIR.mkdir(parents=True, exist_ok=True)
MUSIC_DIR.mkdir(parents=True, exist_ok=True)

AUDIO_EXTS = {".mp3", ".wav", ".flac", ".ogg", ".m4a"}

Encode = lambda x: x.encode("unicode-escape").decode("utf-8")
Decode = lambda x: x.encode("utf-8").decode("unicode-escape")

try:
    _converter = opencc.OpenCC("t2s")
except Exception:
    _converter = opencc.OpenCC("t2s.json")

_roman = {
    "Ⅰ": "1", "Ⅱ": "2", "Ⅲ": "3", "Ⅳ": "4", "Ⅴ": "5", "Ⅵ": "6",
    "Ⅶ": "7", "Ⅷ": "8", "Ⅸ": "9", "Ⅹ": "10", "Ⅺ": "11", "Ⅻ": "12",
}


def norm_str(s: str) -> str:
    s = _converter.convert(str(s or ""))
    out = []
    for ch in s:
        if "A" <= ch <= "Z":
            out.append(ch.lower())
        elif ch in _roman:
            out.append(_roman[ch])
        elif ch.isalnum():
            out.append(ch)
    return "".join(out)


def load_config() -> dict:
    if CONFIG_PATH.exists():
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    return {
        "PATH_MUSIC_INFO": "./music_info.csv",
        "PATH_MUSIC_ALIAS": "./music_alias.xlsx",
        "FADE_IN": "1000",
        "FADE_OUT": "1000",
        "PATH_COUNTDOWN": "./countdown_3s.mp3",
    }


def list_music_categories() -> list[str]:
    cats = []
    if MUSIC_DIR.exists():
        for root, dirs, _ in os.walk(MUSIC_DIR):
            dirs.sort()
            rel = Path(root).relative_to(MUSIC_DIR)
            if str(rel) != ".":
                cats.append(str(rel).replace("\\", "/"))
    cats.sort()
    return cats


def split_title(stem: str) -> str:
    if " - " in stem:
        return stem.split(" - ", 1)[1].strip()
    if "-" in stem:
        return stem.split("-", 1)[1].strip()
    return stem.strip()


def load_db_readonly() -> dict[str, Any]:
    cfg = load_config()
    csv_path = ROOT / cfg.get("PATH_MUSIC_INFO", "./music_info.csv")
    xlsx_path = ROOT / cfg.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")

    csv_info = {}
    if csv_path.exists():
        with open(csv_path, "r", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                if row.get("Name"):
                    std = Decode(row["Name"])
                    csv_info[std] = {
                        "path": Decode(row["Path"]),
                        "begin": int(row.get("Begin", -1) or -1),
                        "end": int(row.get("End", -1) or -1),
                    }

    alias_rows = {}
    norm_to_std = {}
    if xlsx_path.exists():
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        sheet = wb.active
        for idx, row in enumerate(sheet.iter_rows(values_only=True)):
            if idx == 0 or not row or row[0] is None:
                continue
            vals = [str(x).strip() if x is not None else "" for x in row]
            std = vals[0]
            alias_rows[std] = vals
            for v in vals:
                nv = norm_str(v)
                if nv:
                    norm_to_std.setdefault(nv, [])
                    if std not in norm_to_std[nv]:
                        norm_to_std[nv].append(std)
        wb.close()

    disk_music = {}
    if MUSIC_DIR.exists():
        for root, _, files in os.walk(MUSIC_DIR):
            for fn in files:
                p = Path(root) / fn
                if p.suffix.lower() in AUDIO_EXTS:
                    rel_cat = str(Path(root).relative_to(MUSIC_DIR)).replace("\\", "/")
                    disk_music[p.stem] = {
                        "rel_path": str(p.relative_to(ROOT)).replace("\\", "/"),
                        "category": "" if rel_cat == "." else rel_cat,
                    }

    return {
        "csv_info": csv_info,
        "alias_rows": alias_rows,
        "norm_to_std": norm_to_std,
        "disk_music": disk_music,
    }


def load_drafts() -> dict[str, Any]:
    if DRAFTS_PATH.exists():
        try:
            return json.loads(DRAFTS_PATH.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_drafts(drafts: dict[str, Any]):
    DRAFTS_PATH.write_text(json.dumps(drafts, ensure_ascii=False, indent=2), encoding="utf-8")


def load_sidecar_cuts() -> dict[str, Any]:
    if CUTS_PATH.exists():
        try:
            return json.loads(CUTS_PATH.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def load_pending_ingest() -> list[dict]:
    if PENDING_INGEST_PATH.exists():
        try:
            data = json.loads(PENDING_INGEST_PATH.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return data
        except Exception:
            return []
    return []


def resolve_safe_audio_path(rel_path: str) -> Path:
    p = (ROOT / rel_path).resolve()
    allowed_roots = [FUNNEL_DIR.resolve(), MUSIC_DIR.resolve()]
    if any(p.is_relative_to(ar) for ar in allowed_roots) and p.is_file():
        return p
    cfg = load_config()
    cd_p = (ROOT / cfg.get("PATH_COUNTDOWN", "./countdown_3s.mp3")).resolve()
    if p == cd_p and p.is_file():
        return p
    raise HTTPException(status_code=403, detail="Access denied or file not found")


_waveform_cache: dict[str, dict] = {}


def compute_waveform(file_path: Path, n_bins: int = 1000) -> dict:
    stat = file_path.stat()
    cache_key = f"{file_path}|{stat.st_mtime_ns}|{stat.st_size}|{n_bins}"
    if cache_key in _waveform_cache:
        return _waveform_cache[cache_key]

    audio = AudioSegment.from_file(file_path)
    duration_sec = len(audio) / 1000.0
    mono = audio.set_channels(1).set_frame_rate(11025)
    samples = np.array(mono.get_array_of_samples(), dtype=np.float32)
    max_amp = float(np.max(np.abs(samples))) if len(samples) else 1.0
    if max_amp > 0:
        samples /= max_amp

    n_samples = len(samples)
    if n_samples == 0:
        peaks = [0.0] * n_bins
        rms = [0.0] * n_bins
    else:
        edges = np.linspace(0, n_samples, n_bins + 1, dtype=np.int64)
        peaks, rms = [], []
        for i in range(n_bins):
            seg = samples[edges[i]:edges[i + 1]]
            if len(seg) == 0:
                peaks.append(0.0)
                rms.append(0.0)
            else:
                peaks.append(round(float(np.max(np.abs(seg))), 4))
                rms.append(round(float(np.sqrt(np.mean(seg * seg))), 4))

    payload = {
        "duration": round(duration_sec, 3),
        "bins": n_bins,
        "peaks": peaks,
        "rms": rms,
        "sample_rate": audio.frame_rate,
        "channels": audio.channels,
    }
    _waveform_cache[cache_key] = payload
    return payload


def find_pending_hint(stem: str, pending_list: list[dict]) -> dict | None:
    ns = norm_str(stem)
    nt = norm_str(split_title(stem))
    best_score = 0
    best_item = None
    for item in pending_list:
        cands = [item.get("std_name", ""), item.get("title", ""), item.get("cn_name", ""), item.get("en_name", ""), item.get("query", "")]
        item_score = 0
        for c in cands:
            nc = norm_str(c)
            if not nc:
                continue
            if nt and nc == nt:
                item_score = max(item_score, 1000 + len(nc))
            elif nc == ns:
                item_score = max(item_score, 900 + len(nc))
            elif len(nc) >= 2 and (nc in nt or (nt and nt in nc and len(nt) >= 2)):
                item_score = max(item_score, 500 + min(len(nc), len(nt)))
            elif len(nc) >= 2 and (nc in ns or ns in nc):
                item_score = max(item_score, 300 + len(nc))
            elif len(nc) == 1 and nt and (nt == nc or nt.startswith(nc + "feat")):
                item_score = max(item_score, 200)
        if item_score > best_score:
            best_score = item_score
            best_item = item
    return best_item


app = FastAPI(title="weDance 入料漏斗")


@app.get("/", response_class=HTMLResponse)
def index():
    return HTMLResponse(UI_HTML_PATH.read_text(encoding="utf-8"))


@app.get("/api/meta")
def get_meta():
    cfg = load_config()
    cd_rel = cfg.get("PATH_COUNTDOWN", "./countdown_3s.mp3")
    cd_p = ROOT / cd_rel
    cd_dur = round(len(AudioSegment.from_file(cd_p)) / 1000.0, 3) if cd_p.exists() else 0.0
    cats = list_music_categories()
    if "" not in cats:
        cats = [""] + cats
    return {
        "funnel_dir": str(FUNNEL_DIR),
        "categories": cats,
        "fade_in": int(cfg.get("FADE_IN", 1000)),
        "fade_out": int(cfg.get("FADE_OUT", 1000)),
        "countdown_path": cd_rel,
        "countdown_duration": cd_dur,
    }


@app.get("/api/queue")
def get_queue():
    db = load_db_readonly()
    drafts = load_drafts()
    sidecar = load_sidecar_cuts()
    pending = load_pending_ingest()
    categories = list_music_categories()

    funnel_items = []
    if FUNNEL_DIR.exists():
        for root, _, files in os.walk(FUNNEL_DIR):
            for fn in sorted(files):
                p = Path(root) / fn
                if p.suffix.lower() not in AUDIO_EXTS:
                    continue
                rel_path = str(p.relative_to(ROOT)).replace("\\", "/")
                stem = p.stem
                item_id = f"funnel::{rel_path}"
                draft = drafts.get(item_id, {})

                dup_matches = []
                if stem in db["csv_info"] or stem in db["alias_rows"]:
                    dup_matches.append(stem)
                nt = norm_str(split_title(stem))
                if nt and nt in db["norm_to_std"]:
                    for m in db["norm_to_std"][nt]:
                        if m not in dup_matches:
                            dup_matches.append(m)

                hint = find_pending_hint(stem, pending)
                default_cat = (hint.get("category") if hint else None) or (categories[0] if categories else "")
                default_title = (hint.get("title") if hint else None) or split_title(stem)
                default_en = (hint.get("en_name") if hint else "") or ""
                default_cn = (hint.get("cn_name") if hint else "") or ""
                default_extra = (hint.get("extra_aliases") if hint else "") or ""

                funnel_items.append({
                    "id": item_id,
                    "source": "funnel",
                    "rel_path": rel_path,
                    "ext": p.suffix.lower(),
                    "orig_stem": stem,
                    "std_name": draft.get("std_name", stem),
                    "category": draft.get("category", default_cat),
                    "title": draft.get("title", default_title),
                    "en_name": draft.get("en_name", default_en),
                    "cn_name": draft.get("cn_name", default_cn),
                    "extra_aliases": draft.get("extra_aliases", default_extra),
                    "begin": draft.get("begin", -1),
                    "end": draft.get("end", -1),
                    "prep8": bool(draft.get("prep8", False)),
                    "extra_cuts": draft.get("extra_cuts", []),
                    "ready": bool(draft.get("ready", False)),
                    "has_draft": item_id in drafts,
                    "dup_matches": dup_matches[:5],
                    "hint_query": hint.get("query", "") if hint else "",
                })

    untagged_items = []
    all_music_stems = sorted(set(db["disk_music"].keys()) | set(db["csv_info"].keys()))
    for stem in all_music_stems:
        cinfo = db["csv_info"].get(stem)
        dinfo = db["disk_music"].get(stem)
        in_csv = cinfo is not None
        in_xlsx = stem in db["alias_rows"]
        if not dinfo:
            continue
        is_untagged = (not in_csv) or (cinfo["begin"] < 0) or (cinfo["end"] <= cinfo["begin"]) or (not in_xlsx)
        if not is_untagged:
            continue
        rel_path = dinfo["rel_path"]
        item_id = f"music::{stem}"
        draft = drafts.get(item_id, {})
        arow = db["alias_rows"].get(stem, [])
        existing_cuts = [
            {"name": k, "begin": v.get("begin", -1), "end": v.get("end", -1), "note": v.get("note", "")}
            for k, v in sidecar.get(stem, {}).items()
        ]
        reasons = []
        if not in_csv:
            reasons.append("未入CSV")
        elif cinfo["begin"] < 0 or cinfo["end"] <= cinfo["begin"]:
            reasons.append("未标起止")
        if not in_xlsx:
            reasons.append("未入别名表")

        untagged_items.append({
            "id": item_id,
            "source": "untagged",
            "rel_path": rel_path,
            "ext": Path(rel_path).suffix.lower(),
            "orig_stem": stem,
            "std_name": draft.get("std_name", stem),
            "category": draft.get("category", dinfo["category"]),
            "title": draft.get("title", arow[1] if len(arow) > 1 and arow[1] else split_title(stem)),
            "en_name": draft.get("en_name", arow[2] if len(arow) > 2 else ""),
            "cn_name": draft.get("cn_name", arow[3] if len(arow) > 3 else ""),
            "extra_aliases": draft.get("extra_aliases", " / ".join(x for x in arow[4:] if x)),
            "begin": draft.get("begin", cinfo["begin"] if in_csv else -1),
            "end": draft.get("end", cinfo["end"] if in_csv else -1),
            "prep8": bool(draft.get("prep8", False)),
            "extra_cuts": draft.get("extra_cuts", existing_cuts),
            "ready": bool(draft.get("ready", False)),
            "has_draft": item_id in drafts,
            "reasons": reasons,
            "dup_matches": [],
        })

    return {
        "funnel": funnel_items,
        "untagged": untagged_items,
        "total_library": len(db["disk_music"]),
    }


@app.get("/api/library")
def search_library(q: str = Query(""), limit: int = 50):
    db = load_db_readonly()
    drafts = load_drafts()
    sidecar = load_sidecar_cuts()
    nq = norm_str(q)

    results = []
    for stem, dinfo in sorted(db["disk_music"].items()):
        arow = db["alias_rows"].get(stem, [stem])
        if nq:
            if not any(nq in norm_str(x) for x in arow if x):
                continue
        cinfo = db["csv_info"].get(stem, {"begin": -1, "end": -1})
        item_id = f"library::{stem}"
        draft = drafts.get(item_id, {})
        existing_cuts = [
            {"name": k, "begin": v.get("begin", -1), "end": v.get("end", -1), "note": v.get("note", "")}
            for k, v in sidecar.get(stem, {}).items()
        ]
        results.append({
            "id": item_id,
            "source": "library",
            "rel_path": dinfo["rel_path"],
            "ext": Path(dinfo["rel_path"]).suffix.lower(),
            "orig_stem": stem,
            "std_name": stem,
            "category": dinfo["category"],
            "title": draft.get("title", arow[1] if len(arow) > 1 and arow[1] else split_title(stem)),
            "en_name": draft.get("en_name", arow[2] if len(arow) > 2 else ""),
            "cn_name": draft.get("cn_name", arow[3] if len(arow) > 3 else ""),
            "extra_aliases": draft.get("extra_aliases", " / ".join(x for x in arow[4:] if x)),
            "begin": draft.get("begin", cinfo["begin"]),
            "end": draft.get("end", cinfo["end"]),
            "prep8": bool(draft.get("prep8", False)),
            "extra_cuts": draft.get("extra_cuts", existing_cuts),
            "ready": bool(draft.get("ready", False)),
            "has_draft": item_id in drafts,
            "dup_matches": [],
        })
        if len(results) >= limit:
            break
    return {"items": results}


@app.get("/api/waveform")
def get_waveform(path: str = Query(...)):
    p = resolve_safe_audio_path(path)
    return compute_waveform(p, n_bins=1000)


@app.get("/api/audio")
def stream_audio(path: str = Query(...)):
    p = resolve_safe_audio_path(path)
    media_map = {
        ".mp3": "audio/mpeg",
        ".wav": "audio/wav",
        ".flac": "audio/flac",
        ".ogg": "audio/ogg",
        ".m4a": "audio/mp4",
    }
    return FileResponse(p, media_type=media_map.get(p.suffix.lower(), "application/octet-stream"))


class DraftPayload(BaseModel):
    id: str
    source: str
    rel_path: str
    std_name: str
    category: str = ""
    title: str = ""
    en_name: str = ""
    cn_name: str = ""
    extra_aliases: str = ""
    begin: int = -1
    end: int = -1
    prep8: bool = False
    extra_cuts: list[dict] = []
    ready: bool = False


@app.post("/api/draft")
def save_draft(payload: DraftPayload):
    drafts = load_drafts()
    drafts[payload.id] = payload.model_dump()
    save_drafts(drafts)
    return {"ok": True, "count": len(drafts)}


@app.delete("/api/draft")
def delete_draft(id: str = Query(...)):
    drafts = load_drafts()
    if id in drafts:
        del drafts[id]
        save_drafts(drafts)
    return {"ok": True}


def build_patch_preview() -> dict:
    drafts = load_drafts()
    ready_items = [v for v in drafts.values() if v.get("ready")]
    all_drafts = list(drafts.values())

    file_moves = []
    csv_rows = []
    xlsx_rows = []
    extra_cuts_patch = {}

    for item in ready_items:
        std = item["std_name"].strip()
        cat = item.get("category", "").strip().strip("/\\")
        ext = Path(item["rel_path"]).suffix or ".mp3"
        target_rel = f"./music/{cat}/{std}{ext}" if cat else f"./music/{std}{ext}"
        target_rel_win = target_rel.replace("/", "\\")

        if item.get("source") == "funnel":
            file_moves.append({
                "from": item["rel_path"],
                "to": target_rel.lstrip("./"),
            })
            csv_path_str = target_rel_win
        else:
            csv_path_str = ".\\" + item["rel_path"].replace("/", "\\")

        csv_rows.append({
            "Name_plain": std,
            "Path_plain": csv_path_str,
            "Name_encoded": Encode(std),
            "Path_encoded": Encode(csv_path_str),
            "Begin": str(item.get("begin", -1)),
            "End": str(item.get("end", -1)),
        })

        extras = [x.strip() for x in re.split(r"[/,，]", item.get("extra_aliases", "")) if x.strip()]
        xlsx_rows.append([
            std,
            item.get("title", "").strip(),
            item.get("en_name", "").strip(),
            item.get("cn_name", "").strip(),
            *extras,
        ])

        for cut in item.get("extra_cuts", []):
            cname = str(cut.get("name", "")).strip()
            cb = int(cut.get("begin", -1))
            ce = int(cut.get("end", -1))
            if cname and cb >= 0 and ce > cb:
                extra_cuts_patch.setdefault(std, {})[cname] = {
                    "begin": cb,
                    "end": ce,
                    "note": str(cut.get("note", "")).strip(),
                }

    return {
        "safe_mode": True,
        "ready_count": len(ready_items),
        "draft_count": len(all_drafts),
        "file_moves": file_moves,
        "csv_rows": csv_rows,
        "xlsx_rows": xlsx_rows,
        "extra_cuts": extra_cuts_patch,
    }


@app.get("/api/preview_patch")
def preview_patch():
    return build_patch_preview()


@app.post("/api/export_patch")
def export_patch():
    patch = build_patch_preview()
    PATCH_OUTPUT_PATH.write_text(json.dumps(patch, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"ok": True, "path": str(PATCH_OUTPUT_PATH), "ready_count": patch["ready_count"]}


if __name__ == "__main__":
    import uvicorn
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8088
    print(f"weDance 入料漏斗启动中: http://127.0.0.1:{port}")
    print(f"漏斗投放目录: {FUNNEL_DIR}")
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")
