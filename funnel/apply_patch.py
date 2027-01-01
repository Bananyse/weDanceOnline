import csv
import datetime
import json
import shutil
import sys
from pathlib import Path
import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

FUNNEL_CODE_DIR = Path(__file__).resolve().parent
ROOT = FUNNEL_CODE_DIR.parent
DRAFTS_DIR = FUNNEL_CODE_DIR / "drafts"
CFG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
CSV_PATH = ROOT / CFG.get("PATH_MUSIC_INFO", "./music_info.csv")
XLSX_PATH = ROOT / CFG.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
CUTS_PATH = ROOT / "music_cuts.json"
PATCH_PATH = Path(sys.argv[1]) if len(sys.argv) > 1 else (DRAFTS_DIR / "ingest_patch.json")
DRAFTS_PATH = DRAFTS_DIR / "funnel_drafts.json"
PENDING_PATH = DRAFTS_DIR / "pending_ingest.json"

if not PATCH_PATH.exists():
    print(f"找不到补丁文件: {PATCH_PATH}")
    sys.exit(1)

patch = json.loads(PATCH_PATH.read_text(encoding="utf-8"))
if patch.get("ready_count", 0) == 0:
    print("补丁里没有就绪曲目，无需落盘。")
    sys.exit(0)

# 1. Backup current CSV/XLSX/cuts before applying
ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
snap_dir = FUNNEL_CODE_DIR / "backups" / ts
snap_dir.mkdir(parents=True, exist_ok=True)
for src_p in (CSV_PATH, XLSX_PATH, CUTS_PATH, PATCH_PATH):
    if src_p.exists():
        shutil.copy2(src_p, snap_dir / src_p.name)
print(f"[1/5] 已留存快照至 {snap_dir.relative_to(ROOT)}")

# 2. Pre-flight check & move audio files
moves = patch.get("file_moves", [])
for m in moves:
    src, dst = ROOT / m["from"], ROOT / m["to"]
    if not src.exists():
        raise FileNotFoundError(f"源文件不存在: {src}")
    if dst.exists():
        raise FileExistsError(f"目标文件已存在，避免覆盖: {dst}")
    dst.parent.mkdir(parents=True, exist_ok=True)

for m in moves:
    shutil.move(str(ROOT / m["from"]), str(ROOT / m["to"]))
print(f"[2/5] 已移动 {len(moves)} 个音频文件至 music/ 对应目录")

# 3. Update/append music_info.csv (4-column schema)
existing_rows = []
name_to_idx = {}
if CSV_PATH.exists():
    with open(CSV_PATH, "r", encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            if row.get("Name"):
                name_to_idx[row["Name"]] = len(existing_rows)
                existing_rows.append(row)

added_csv, updated_csv = 0, 0
for crow in patch.get("csv_rows", []):
    enc_name = crow["Name_encoded"]
    new_row = {
        "Name": enc_name,
        "Path": crow["Path_encoded"],
        "Begin": str(crow["Begin"]),
        "End": str(crow["End"]),
    }
    if enc_name in name_to_idx:
        existing_rows[name_to_idx[enc_name]] = new_row
        updated_csv += 1
    else:
        name_to_idx[enc_name] = len(existing_rows)
        existing_rows.append(new_row)
        added_csv += 1

with open(CSV_PATH, "w", encoding="utf-8", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=["Name", "Path", "Begin", "End"])
    writer.writeheader()
    writer.writerows(existing_rows)
print(f"[3/5] music_info.csv 更新完成: 新增 {added_csv} / 更新 {updated_csv}（现共 {len(existing_rows)} 首）")

# 4. Append new rows to music_alias.xlsx (force text data_type to prevent '=' formula corruption)
if XLSX_PATH.exists():
    wb = openpyxl.load_workbook(XLSX_PATH)
    sheet = wb.active
else:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.append(["文件名", "本名", "英文名", "官方译名", "别名1"])

existing_xlsx = set()
for r_idx in range(2, sheet.max_row + 1):
    val = sheet.cell(row=r_idx, column=1).value
    if val is not None:
        existing_xlsx.add(str(val).strip())

added_xlsx = 0
for xrow in patch.get("xlsx_rows", []):
    std = str(xrow[0]).strip()
    if std in existing_xlsx:
        continue
    col1 = std
    col2 = xrow[1].strip() or None if len(xrow) > 1 else None
    col3 = xrow[2].strip() or None if len(xrow) > 2 else None
    col4 = xrow[3].strip() or None if len(xrow) > 3 else None
    extras = [str(x).strip() for x in xrow[4:] if str(x).strip()]
    row_vals = [col1, col2, col3, col4] + extras
    next_row = sheet.max_row + 1
    for c_idx, val in enumerate(row_vals, 1):
        cell = sheet.cell(row=next_row, column=c_idx, value=val)
        if isinstance(val, str):
            cell.data_type = "s"
            cell.number_format = "@"
    existing_xlsx.add(std)
    added_xlsx += 1

wb.save(XLSX_PATH)
wb.close()
print(f"[4/5] music_alias.xlsx 追加 {added_xlsx} 首（现共 {len(existing_xlsx)} 首）")

# 5. Merge optional extra_cuts into music_cuts.json & clean committed drafts
extra_cuts = patch.get("extra_cuts", {})
if extra_cuts:
    cur_cuts = json.loads(CUTS_PATH.read_text(encoding="utf-8")) if CUTS_PATH.exists() else {}
    for std, presets in extra_cuts.items():
        cur_cuts.setdefault(std, {}).update(presets)
    CUTS_PATH.write_text(json.dumps(cur_cuts, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

if DRAFTS_PATH.exists():
    drafts = json.loads(DRAFTS_PATH.read_text(encoding="utf-8"))
    committed_from = {m["from"] for m in moves}
    remaining = {k: v for k, v in drafts.items() if v.get("rel_path") not in committed_from}
    DRAFTS_PATH.write_text(json.dumps(remaining, ensure_ascii=False, indent=2), encoding="utf-8")
if PENDING_PATH.exists():
    PENDING_PATH.write_text("[]\n", encoding="utf-8")
print("[5/5] 落盘完成！")
