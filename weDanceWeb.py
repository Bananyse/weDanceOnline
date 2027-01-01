import os
import csv
import json
import random
import asyncio
import urllib.parse
from pathlib import Path

import openpyxl
import opencc
import pyperclip
from pydub import AudioSegment
from fastapi import Query
from fastapi.responses import FileResponse, Response
from nicegui import ui, app

# ==================== 1. 基础配置与编码兼容层 ====================
PATH_CONFIG = "./config.json"

# 保持与原版 music_info.csv 的 unicode-escape 完全兼容
Encode = lambda x: x.encode('unicode-escape').decode('utf-8')
Decode = lambda x: x.encode('utf-8').decode('unicode-escape')


def eztime(t_str: str) -> int:
    """原版快捷时间转换：支持 '1.25' 或 '1:25' -> 85秒，末尾带 '-' 自动减 8 秒（随舞八拍预备）"""
    try:
        t = str(t_str).strip()
        if not t:
            return -1
        do_sub = t.endswith('-')
        if do_sub:
            t = t[:-1].strip()
        if '.' in t:
            m, s = map(int, t.split('.'))
            ret = m * 60 + s
        elif ':' in t:
            m, s = map(int, t.split(':'))
            ret = m * 60 + s
        else:
            ret = int(t)
        if do_sub:
            ret = max(0, ret - 8)
        return ret
    except Exception:
        return -1


# ==================== 2. 搜索引擎（带预归一化缓存加速） ====================
roman_numerals = {
    'Ⅰ': 1, 'Ⅱ': 2, 'Ⅲ': 3, 'Ⅳ': 4, 'Ⅴ': 5, 'Ⅵ': 6, 'Ⅶ': 7, 'Ⅷ': 8, 'Ⅸ': 9, 'Ⅹ': 10, 'Ⅺ': 11, 'Ⅻ': 12,
    'ⅰ': 1, 'ⅱ': 2, 'ⅲ': 3, 'ⅳ': 4, 'ⅴ': 5, 'ⅵ': 6, 'ⅶ': 7, 'ⅷ': 8, 'ⅸ': 9, 'ⅹ': 10, 'ⅺ': 11, 'ⅻ': 12
}
punctuations = {
    "，": ",", "。": ".", "；": ";", "：": ":", "？": "?", "！": "!",
    "“": "\"", "”": "\"", "‘": "'", "’": "'", "＂": "\"", "・": "·"
}
specials = {"ー": "一"}
try:
    converter = opencc.OpenCC('t2s')
except Exception:
    converter = opencc.OpenCC('t2s.json')


def custom_lower(s: str) -> str:
    s = converter.convert(str(s))
    new_s = []
    for char in s:
        if 'A' <= char <= 'Z':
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


def levenshtein_distance(s1: str, s2: str) -> int:
    if len(s1) < len(s2):
        return levenshtein_distance(s2, s1)
    if len(s2) == 0:
        return len(s1)
    previous_row = list(range(len(s2) + 1))
    for i, c1 in enumerate(s1):
        current_row = [i + 1]
        for j, c2 in enumerate(s2):
            insertions = previous_row[j + 1] + 1
            deletions = current_row[j] + 1
            substitutions = previous_row[j] + (c1 != c2)
            current_row.append(min(insertions, deletions, substitutions))
        previous_row = current_row
    return previous_row[-1]


# ==================== 3. 本地音频流媒体路由（供网页内嵌播放器调用） ====================
@app.get('/api/audio')
def serve_local_audio(path: str = Query(...)):
    if os.path.exists(path) and os.path.isfile(path):
        return FileResponse(path, media_type="audio/mpeg")
    return Response(status_code=404, content="Audio file not found")


# ==================== 4. 全局状态与热更新核心 ====================
class AppState:
    def __init__(self):
        self.config = {}
        self.music_info = {}        # 原始 CSV 字典 (key 为 Encode 后的歌名)
        self.music_alias_raw = []   # 原始 XLSX 行列表
        self.alias_cache = []       # 预计算的 (标准歌名, [归一化后的别名列表])
        self.countdown = AudioSegment.empty()  # 预加载的全局倒计时 AudioSegment
        self.duration_cache = {}    # 缓存全曲的真实时长（毫秒）
        self.tracks = []            # 当前工作台中的歌单列表
        self.dirty_keys = set()     # 记录修改过起止时间的歌曲 key
        self.latest_sync_tsv = ""   # 供直接粘贴到腾讯文档的 TSV 缓存
        self.reload_all()

    def reload_all(self):
        """一键热更新所有配置、曲库、别名表与倒计时音频"""
        if os.path.exists(PATH_CONFIG):
            with open(PATH_CONFIG, "r", encoding="utf-8") as f:
                self.config = json.load(f)
        else:
            self.config = {
                "PATH_MUSIC_INFO": "./music_info.csv",
                "PATH_MUSIC_ALIAS": "./music_alias.xlsx",
                "PATH_EXPORT": "./output.mp3",
                "PATH_REPORT": "./report.txt",
                "FADE_IN": "1000",
                "FADE_OUT": "1000",
                "RAND_SEED": "weDance",
                "PATH_COUNTDOWN": "./countdown_3s.mp3"
            }

        random.seed(str(self.config.get("RAND_SEED", "weDance")))
        self.load_music_info()
        self.load_music_alias()
        self.load_countdown()

    def load_music_info(self):
        self.music_info = {}
        self.orig_music_info = {}  # 新增：磁盘原始数据快照，用于精准比对是否修改及高亮显示
        self.dirty_keys.clear()
        csv_path = self.config.get("PATH_MUSIC_INFO", "./music_info.csv")
        if not os.path.exists(csv_path):
            return
        with open(csv_path, 'r', encoding='utf-8') as f:
            for row in csv.DictReader(f):
                if row.get("Name"):
                    self.music_info[row["Name"]] = dict(row)
                    self.orig_music_info[row["Name"]] = dict(row)

    def refresh_dirty_keys(self):
        """
        根据当前内存值与磁盘快照 orig_music_info 实时比对：
        1. 改回原值自动 -1
        2. 若当前歌单中该曲目处于「特例」模式，自动豁免不计入待保存列表
        """
        special_keys = {
            Encode(t["result"]) for t in self.tracks
            if t.get("status") in ("找到", "指定") and t.get("result") and t.get("note") == "特例"
        }
        new_dirty = set()
        for k, cur_info in self.music_info.items():
            if k in special_keys:
                continue
            orig_info = self.orig_music_info.get(k)
            if not orig_info:
                new_dirty.add(k)
            elif str(cur_info.get("Begin")) != str(orig_info.get("Begin")) or str(cur_info.get("End")) != str(orig_info.get("End")):
                new_dirty.add(k)
        self.dirty_keys = new_dirty

    def save_music_info(self):
        self.refresh_dirty_keys()
        csv_path = self.config.get("PATH_MUSIC_INFO", "./music_info.csv")
        rows_to_save = []
        for k, cur_info in self.music_info.items():
            if k in self.dirty_keys:
                # 确认需要保存的修改，更新磁盘快照
                self.orig_music_info[k] = dict(cur_info)
                rows_to_save.append(cur_info)
            else:
                # 未修改或处于「特例」豁免状态的曲目，写盘时严格保持磁盘原始秒数不被污染！
                rows_to_save.append(self.orig_music_info.get(k, cur_info))

        with open(csv_path, 'w', encoding='utf-8', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=["Name", "Path", "Begin", "End"])
            writer.writeheader()
            writer.writerows(rows_to_save)
        self.dirty_keys.clear()

    def load_music_alias(self):
        path = self.config.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
        self.music_alias_raw = []
        self.alias_cache = []
        self.exact_map = {}  # 新增：O(1) 哈希精确匹配字典 {归一化别名: [标准歌名, ...]}
        if not os.path.exists(path):
            return
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheet = wb.active
        for idx, row in enumerate(sheet.iter_rows(values_only=True)):
            if idx == 0 or not row or row[0] is None:
                continue
            clean_row = [str(x).strip() if x is not None else None for x in row]
            self.music_alias_raw.append(clean_row)
            std_name = clean_row[0]
            norm_aliases = []
            for x in clean_row:
                if x:
                    nx = custom_lower(x)
                    if nx:
                        norm_aliases.append(nx)
                        # 建立哈希索引
                        if nx not in self.exact_map:
                            self.exact_map[nx] = []
                        if std_name not in self.exact_map[nx]:
                            self.exact_map[nx].append(std_name)
            if norm_aliases:
                self.alias_cache.append((std_name, norm_aliases))
        wb.close()

    def add_alias_to_xlsx(self, std_name: str, new_alias: str, old_std_name: str = "") -> bool:
        """
        将新别名自动写入 music_alias.xlsx 对应行第 5 列起的第一个空白单元格（严格保护前 4 列）。
        若提供了 old_std_name（重新指定曲目），会自动清理旧曲目第 5 列起的同名野生别名。
        """
        path = self.config.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
        if not os.path.exists(path):
            return False
        new_alias = new_alias.strip()
        if not new_alias:
            return False

        norm_new = custom_lower(new_alias)
        wb = openpyxl.load_workbook(path)
        sheet = wb.active

        # 1. 反悔清理机制：如果是重新手动指定，先去旧歌的第 5 列及之后把绑错的别名清理掉
        if old_std_name and old_std_name != std_name:
            for row_idx in range(2, sheet.max_row + 1):
                cell_val = sheet.cell(row=row_idx, column=1).value
                if cell_val is not None and str(cell_val).strip() == old_std_name:
                    for col_idx in range(5, sheet.max_column + 1):
                        val = sheet.cell(row=row_idx, column=col_idx).value
                        if val is not None and custom_lower(str(val)) == norm_new:
                            sheet.cell(row=row_idx, column=col_idx, value=None)
                    break

        # 2. 查找目标歌曲所在行
        target_row_idx = None
        for row_idx in range(2, sheet.max_row + 1):
            cell_val = sheet.cell(row=row_idx, column=1).value
            if cell_val is not None and str(cell_val).strip() == std_name:
                target_row_idx = row_idx
                break

        if target_row_idx is not None:
            # 检查该行（全列）是否已经存在相同的别名（归一化比对）
            for col_idx in range(1, sheet.max_column + 1):
                val = sheet.cell(row=target_row_idx, column=col_idx).value
                if val is not None and custom_lower(str(val)) == norm_new:
                    wb.save(path)
                    wb.close()
                    self.load_music_alias()
                    return True  # 已存在，直接保存刚才可能的清理结果并返回

            # 严格跳过前 4 列，从第 5 列（E 列）开始向右寻找第一个空白单元格填入
            start_col = 5
            max_search_col = max(sheet.max_column + 1, start_col + 1)
            placed = False
            for col_idx in range(start_col, max_search_col):
                val = sheet.cell(row=target_row_idx, column=col_idx).value
                if val is None or str(val).strip() == "":
                    sheet.cell(row=target_row_idx, column=col_idx, value=new_alias)
                    placed = True
                    break
            if not placed:
                sheet.cell(row=target_row_idx, column=max_search_col, value=new_alias)
        else:
            # 如果是刚进曲库还没在 xlsx 里的纯新歌，前 2~4 列留空，直接把野生别名放在第 5 列
            sheet.append([std_name, None, None, None, new_alias])

        wb.save(path)
        wb.close()
        self.load_music_alias()  # 立即刷新内存索引与 O(1) 哈希表
        return True

    def search_library(self, keyword: str, limit: int = 30) -> list[tuple[str, str]]:
        """供手动指定弹窗使用：同时检索本地曲库歌名 + 全部别名，返回 [(标准歌名, 别名预览), ...]"""
        kw = custom_lower(keyword)
        # 汇总所有已知曲目（包含 music_info.csv 和 music_alias.xlsx）
        all_songs = {Decode(k): [] for k in self.music_info.keys()}
        for row in self.music_alias_raw:
            if row and row[0]:
                std_name = row[0]
                aliases = [x for x in row[1:] if x]
                all_songs[std_name] = aliases

        results = []
        for std_name, aliases in sorted(all_songs.items(), key=lambda x: x[0]):
            alias_preview = " / ".join(aliases[:5]) + (" ..." if len(aliases) > 5 else "")
            if not kw:
                results.append((std_name, alias_preview))
            else:
                # 只要标准歌名或任意一个别名包含搜索词，即命中
                if kw in custom_lower(std_name) or any(kw in custom_lower(a) for a in aliases):
                    results.append((std_name, alias_preview))
            if len(results) >= limit:
                break
        return results

    def query_single(self, q: str):
        q_ = custom_lower(q)
        if not q_:
            return ''
        # 第一层加速：O(1) 哈希字典直接命中（耗时 0.0001ms）
        if q_ in self.exact_map:
            matched = self.exact_map[q_]
            return matched[0] if len(matched) == 1 else matched

        # 第二层加速：带长度差剪枝的编辑距离匹配
        score = {}
        len_q = len(q_)
        for std_name, norm_aliases in self.alias_cache:
            for s in norm_aliases:
                if not s:
                    continue
                len_s = len(s)
                threshold = 0.2 * min(len_s, len_q)
                # 长度差剪枝：如果长度差已经大于阈值，编辑距离绝不可能达标，直接跳过！
                if abs(len_s - len_q) > threshold:
                    continue
                d = levenshtein_distance(q_, s)
                if d <= threshold:
                    if std_name not in score or d < score[std_name]:
                        score[std_name] = d
        if not score:
            return ''
        min_val = min(score.values())
        names = [k for k, v in score.items() if v == min_val]
        return names[0] if len(names) == 1 else names

    def load_countdown(self):
        self.countdown = AudioSegment.empty()
        cd_path = str(self.config.get("PATH_COUNTDOWN", "")).strip()
        if cd_path and os.path.exists(cd_path):
            try:
                self.countdown = AudioSegment.from_file(cd_path)
            except Exception as e:
                print(f"[警告] 无法加载倒计时音频 {cd_path}: {e}")

    def get_full_audio_duration_ms(self, path: str) -> int:
        if path in self.duration_cache:
            return self.duration_cache[path]
        if os.path.exists(path):
            try:
                dur = len(AudioSegment.from_file(path))
                self.duration_cache[path] = dur
                return dur
            except Exception:
                return 0
        return 0

    def recalc_duplicates(self):
        """
        全局动态重算【重复】状态：
        1. 若前面的撞车曲目换了版本，后面的【重复】自动恢复为【找到】或【指定】
        2. 若手动指定或下拉选择了已存在的曲目，自动标为【重复】（除非开启了 allow_dup 强制放行）
        """
        seen = set()
        for t in self.tracks:
            res = t.get("result", "")
            status = t.get("status", "未知")
            if status in ("未知", "复数") or not res:
                continue

            if res not in seen:
                seen.add(res)
                # 如果之前被标为重复，现在前面不撞车了，自动恢复！
                if status == "重复":
                    t["status"] = "指定" if t.get("manual") else "找到"
            else:
                # 撞车了：如果用户点击徽章开启了 allow_dup（强制保留两首一样的歌），则放行为「指定」
                if t.get("allow_dup"):
                    t["status"] = "指定"
                else:
                    t["status"] = "重复"

    def search_queries(self, queries: list[str]):
        self.tracks = []
        for idx, q in enumerate(queries):
            res = self.query_single(q)
            if res == '':
                self.tracks.append({
                    "idx": idx + 1, "query": q, "status": "未知",
                    "result": "", "candidates": [], "note": "默认",
                    "manual": False, "allow_dup": False
                })
            elif isinstance(res, list):
                self.tracks.append({
                    "idx": idx + 1, "query": q, "status": "复数",
                    "result": "", "candidates": res, "note": "默认",
                    "manual": False, "allow_dup": False
                })
            else:
                self.tracks.append({
                    "idx": idx + 1, "query": q, "status": "找到",
                    "result": res, "candidates": [res], "note": "默认",
                    "manual": False, "allow_dup": False
                })
        self.recalc_duplicates()

    def scan_new_music(self, music_dir: str = "./music") -> dict:
        """
        无损热扫描本地音乐目录：
        1. 自动更新已入库老歌可能变动的子文件夹路径（保留内存中的未保存标注 dirty_keys）
        2. 找出尚未进入 music_info.csv 或尚未进入 music_alias.xlsx 的新歌，并自动生成第2列本名推荐值
        """
        if not os.path.exists(music_dir):
            os.makedirs(music_dir, exist_ok=True)

        disk_files = {}  # {标准歌名: 完整路径}
        for root, _, files in os.walk(music_dir):
            for file_name in files:
                if not file_name.lower().endswith(".mp3"):
                    continue
                full_path = os.path.join(root, file_name)
                music_name = Path(full_path).stem
                disk_files[music_name] = full_path

        # 已知的别名表第一列歌名集合
        alias_songs = {row[0] for row in self.music_alias_raw if row and row[0]}

        updated_paths = 0
        new_candidates = []

        for music_name, full_path in sorted(disk_files.items(), key=lambda x: x[0]):
            enc_name = Encode(music_name)
            enc_path = Encode(full_path)

            in_csv = enc_name in self.music_info
            in_xlsx = music_name in alias_songs

            if in_csv:
                # 如果老歌移动了子目录，静默修正路径
                if self.music_info[enc_name].get('Path') != enc_path:
                    self.music_info[enc_name]['Path'] = enc_path
                    updated_paths += 1

            if not in_csv or not in_xlsx:
                # 智能预填充第 2 列（本名）：截取第一个 ' - ' 之后的内容
                if ' - ' in music_name:
                    suggested_title = music_name.split(' - ', 1)[1].strip()
                elif '-' in music_name:
                    suggested_title = music_name.split('-', 1)[1].strip()
                else:
                    suggested_title = music_name

                new_candidates.append({
                    "std_name": music_name,
                    "path": full_path,
                    "title": suggested_title,
                    "en_name": "",
                    "cn_name": "",
                    "extra_aliases": "",
                    "in_csv": in_csv,
                    "in_xlsx": in_xlsx
                })

        return {
            "total_disk": len(disk_files),
            "updated_paths": updated_paths,
            "new_candidates": new_candidates
        }

    def commit_new_music(self, items: list[dict]) -> int:
        """
        将核对完毕的新歌正式热入库：
        1. 追加写入 music_info.csv（绝不冲掉当前未保存的 dirty_keys）
        2. 按照 [文件名, 本名, 英文名, 官方译名, 其它别名...] 追加写入 music_alias.xlsx
        3. 立即刷新内存索引，并自动重新匹配当前歌单里的「未知」曲目
        """
        if not items:
            return 0

        # 1. 更新内存中的 music_info，并仅将新增条目安全写入磁盘 CSV
        csv_path = self.config.get("PATH_MUSIC_INFO", "./music_info.csv")
        disk_csv_rows = {}
        if os.path.exists(csv_path):
            with open(csv_path, 'r', encoding='utf-8') as f:
                for row in csv.DictReader(f):
                    if row.get("Name"):
                        disk_csv_rows[row["Name"]] = dict(row)

        for item in items:
            enc_name = Encode(item["std_name"])
            enc_path = Encode(item["path"])
            if enc_name not in self.music_info:
                new_entry = {'Name': enc_name, 'Path': enc_path, 'Begin': '-1', 'End': '-1'}
                self.music_info[enc_name] = new_entry
                self.orig_music_info[enc_name] = dict(new_entry)
                disk_csv_rows[enc_name] = new_entry
            else:
                self.music_info[enc_name]['Path'] = enc_path
                if enc_name in disk_csv_rows:
                    disk_csv_rows[enc_name]['Path'] = enc_path

        with open(csv_path, 'w', encoding='utf-8', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=["Name", "Path", "Begin", "End"])
            writer.writeheader()
            writer.writerows(disk_csv_rows.values())

        # 2. 写入 music_alias.xlsx
        alias_path = self.config.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
        if os.path.exists(alias_path):
            wb = openpyxl.load_workbook(alias_path)
            sheet = wb.active
        else:
            wb = openpyxl.Workbook()
            sheet = wb.active
            sheet.append(["文件名", "本名", "英文名", "官方译名", "别名1"])

        existing_xlsx_names = set()
        for row_idx in range(2, sheet.max_row + 1):
            val = sheet.cell(row=row_idx, column=1).value
            if val is not None:
                existing_xlsx_names.add(str(val).strip())

        for item in items:
            std_name = item["std_name"]
            if std_name in existing_xlsx_names:
                continue
            col2 = item["title"].strip() or None
            col3 = item["en_name"].strip() or None
            col4 = item["cn_name"].strip() or None
            # 解析第 5+ 列其它别名（支持用 / 或 ， 或 , 分隔）
            raw_extra = item["extra_aliases"].replace('，', '/').replace(',', '/')
            extra_list = [x.strip() for x in raw_extra.split('/') if x.strip()]
            row_to_append = [std_name, col2, col3, col4] + extra_list
            sheet.append(row_to_append)

        wb.save(alias_path)
        wb.close()

        # 3. 立即热重载别名缓存
        self.load_music_alias()

        # 4. 自动拯救当前歌单中处于「未知」状态的曲目！
        rescued = 0
        seen_results = {t["result"] for t in self.tracks if t["status"] in ("找到", "指定") and t["result"]}
        for t in self.tracks:
            if t["status"] == "未知":
                res = self.query_single(t["query"])
                if res == '':
                    continue
                elif isinstance(res, list):
                    t["status"] = "复数"
                    t["candidates"] = res
                    rescued += 1
                else:
                    t["status"] = "找到" if res not in seen_results else "重复"
                    t["result"] = res
                    t["candidates"] = [res]
                    seen_results.add(res)
                    rescued += 1
        return rescued

    def export_sync_chart(self) -> int:
        """生成 output_chart.csv 并缓存 TSV 供粘贴至腾讯文档"""
        name_set = {Decode(k) for k in self.music_info.keys()}
        chart = []
        alias_path = self.config.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")

        if os.path.exists(alias_path):
            wb = openpyxl.load_workbook(alias_path, read_only=True, data_only=True)
            sheet = wb.active
            for idx, row in enumerate(sheet.iter_rows(values_only=True)):
                if idx == 0 or not row or row[0] is None:
                    continue
                std_name = str(row[0]).strip()
                if std_name in name_set:
                    chart.append([str(cell).strip() if cell is not None else '' for cell in row])
            wb.close()

        chart.sort(key=lambda x: x[0])
        col_count = max((len(r) for r in chart), default=5)
        existing_in_chart = {row[0] for row in chart}
        for name in sorted(name_set):
            if name not in existing_in_chart:
                chart.append([name] + [''] * (col_count - 1))

        with open('output_chart.csv', 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerows(chart)

        self.latest_sync_tsv = "\n".join(["\t".join(row) for row in chart])
        return len(chart)


state = AppState()


# ==================== 5. NiceGUI 现代极简工作台界面 ====================
@ui.page('/')
def main_page():
    ui.colors(primary='#2563eb', secondary='#475569', accent='#7c3aed')

    # --- 顶部常驻统计栏 ---
    with ui.header().classes('bg-slate-900 text-white items-center justify-between px-6 py-3 shadow-md'):
        with ui.row().classes('items-center gap-3'):
            ui.icon('music_note', size='md').classes('text-blue-400')
            ui.label('weDance 随舞剪辑工作台').classes('text-xl font-bold tracking-wide')
        stats_label = ui.label('📊 总曲目: 0 | ✅ 有效: 0 | ❓ 未知: 0 | ⚠️ 待标注: 0 | ⏱️ 预计时长: 00:00') \
            .classes('text-sm bg-slate-800 px-4 py-1.5 rounded-full font-mono text-blue-200')

    # --- 底部浮动试听与进度条栏 ---
    with ui.footer().classes('bg-white border-t border-slate-200 px-6 py-2 items-center justify-between text-slate-800 shadow-lg'):
        with ui.row().classes('items-center gap-4'):
            now_playing_label = ui.label('🎧 点击表格右侧的 [▶] 按钮即可在网页内直接试听音乐').classes('text-sm font-medium text-slate-600')
            audio_player = ui.audio('').classes('h-9 w-80 hidden')
        with ui.row().classes('items-center gap-3 w-1/3 justify-end'):
            progress_bar = ui.linear_progress(value=0, show_value=False).classes('w-48 hidden')
            progress_text = ui.label('').classes('text-xs text-slate-600 font-mono')

    # --- 核心统计刷新函数 ---
    def calc_stats():
        total = len(state.tracks)
        avail = 0
        unknown = sum(1 for t in state.tracks if t["status"] == "未知")
        untagged = 0
        total_ms = 0
        cd_len = len(state.countdown)

        for t in state.tracks:
            if t["status"] in ("找到", "指定") and t["result"]:
                avail += 1
                key = Encode(t["result"])
                info = state.music_info.get(key)
                if not info:
                    untagged += 1
                    continue
                begin, end = int(info.get("Begin", -1)), int(info.get("End", -1))
                note = t["note"]

                if note == "半曲":
                    if end == -1:
                        untagged += 1
                    else:
                        total_ms += cd_len + end * 1000
                elif note == "全曲":
                    dur = state.get_full_audio_duration_ms(Decode(info["Path"]))
                    total_ms += cd_len + dur
                else:  # 默认 / 特例
                    if begin == -1 or end == -1 or begin >= end:
                        untagged += 1
                    else:
                        total_ms += cd_len + (end - begin) * 1000

        sec = total_ms // 1000
        stats_label.set_text(
            f"📊 总曲目: {total}  |  ✅ 有效: {avail}  |  ❓ 未知: {unknown}  |  ⚠️ 待标注: {untagged}  |  ⏱️ 预计时长: {sec // 60}:{sec % 60:02d}"
        )
        save_btn.set_text(f"💾 保存标注 ({len(state.dirty_keys)})")
        save_btn.props('color=orange' if state.dirty_keys else 'color=secondary')

    # --- 操作按钮栏 ---
    with ui.row().classes('w-full px-6 pt-4 pb-2 items-center justify-between flex-wrap gap-2'):
        with ui.row().classes('gap-2 flex-wrap'):
            ui.button('📥 批量输入歌单', on_click=lambda: open_query_dialog()).props('unelevated color=primary')
            ui.button('🏷️ 批量打标', on_click=lambda: open_tag_dialog()).props('outline color=primary')
            ui.button('🔀 洗乱顺序', on_click=lambda: shuffle_tracks()).props('outline color=primary')
            save_btn = ui.button('💾 保存标注 (0)', on_click=lambda: open_save_dialog()).props('unelevated color=secondary')
            ui.button('🔄 重载数据', on_click=lambda: reload_all_data()).props('flat color=secondary')
        with ui.row().classes('gap-2 flex-wrap'):
            ui.button('➕ 新歌入库', on_click=lambda: open_hot_ingest_dialog()).props('unelevated color=indigo')
            ui.button('📊 同步表格', on_click=lambda: open_sync_dialog()).props('outline color=indigo')
            ui.button('📋 导出/复制歌单', on_click=lambda: open_report_dialog()).props('outline color=secondary')
            ui.button('⚙️ 设置', on_click=lambda: open_settings_dialog()).props('flat icon=settings color=secondary')
            ui.button('🎬 开始剪辑', on_click=lambda: start_clip_task()).props('unelevated color=green icon=movie')

    # --- 主表格区域 ---
    table_container = ui.column().classes('w-full px-6 pb-20')

    @ui.refreshable
    def render_table():
        state.refresh_dirty_keys()
        calc_stats()
        if not state.tracks:
            with ui.card().classes('w-full py-16 items-center justify-center bg-slate-50 border-dashed border-2 border-slate-200 shadow-none'):
                ui.icon('queue_music', size='xl').classes('text-slate-300 mb-2')
                ui.label('暂无歌单，请点击左上角「📥 批量输入歌单」开始工作').classes('text-slate-400')
            return

        with ui.element('div').classes('w-full border border-slate-200 rounded-lg overflow-hidden bg-white shadow-sm'):
            # 表头
            with ui.row().classes('w-full bg-slate-100 px-4 py-2.5 font-bold text-slate-700 text-sm items-center border-b border-slate-200 no-wrap'):
                ui.label('序号').classes('w-12 shrink-0')
                ui.label('查询内容').classes('w-1/5 shrink-0')
                ui.label('状态').classes('w-20 text-center shrink-0')
                ui.label('匹配结果 / 版本选择').classes('grow')
                ui.label('起点 (支持 1.25-)').classes('w-32 text-center shrink-0')
                ui.label('终点 (秒)').classes('w-28 text-center shrink-0')
                ui.label('剪辑模式').classes('w-24 text-center shrink-0')
                ui.label('试听').classes('w-24 text-center shrink-0')

            # 表体
            for idx, track in enumerate(state.tracks):
                status = track["status"]
                res = track["result"]
                info = state.music_info.get(Encode(res)) if res and status in ("找到", "指定", "重复") else None

                bg_cls = 'bg-white hover:bg-blue-50/30' if idx % 2 == 0 else 'bg-slate-50/60 hover:bg-blue-50/30'
                with ui.row().classes(f'w-full px-4 py-1.5 items-center border-b border-slate-100 text-sm no-wrap {bg_cls}'):
                    ui.label(str(idx + 1)).classes('w-12 text-slate-400 font-mono shrink-0')
                    ui.label(track["query"]).classes('w-1/5 truncate font-medium text-slate-800 shrink-0').tooltip(track["query"])

                    # 状态徽章（支持点击「重复」徽章直接强制放行为「指定」！）
                    badge_colors = {"找到": "green", "指定": "blue", "复数": "orange", "重复": "grey", "未知": "red"}
                    with ui.element('div').classes('w-20 text-center shrink-0'):
                        if status == "重复" or (status == "指定" and track.get("allow_dup")):
                            def toggle_dup(t=track):
                                t["allow_dup"] = not t.get("allow_dup", False)
                                if t["allow_dup"]:
                                    t["manual"] = True
                                state.recalc_duplicates()
                                render_table.refresh()
                                if t["allow_dup"]:
                                    ui.notify(f'🔓 已强制放行重复曲目「{t["result"]}」，将正常参与剪辑！', type='positive')
                                else:
                                    ui.notify(f'🔒 已恢复为「重复」忽略状态', type='info')

                            tip_text = '点击强制允许这首重复曲目参与剪辑' if status == "重复" else '当前为强制允许的重复曲目（点击可恢复为重复忽略）'
                            ui.button(status, on_click=toggle_dup) \
                                .props(f'dense unelevated color={badge_colors.get(status, "grey")} size=xs') \
                                .classes('px-2 py-0.5').tooltip(tip_text)
                        else:
                            ui.badge(status, color=badge_colors.get(status, "grey")).classes('px-2 py-0.5')

                    # 匹配结果（全状态打通：支持复数下拉切换 + 任意状态点击 🔍 全库搜索换版本/修补）
                    with ui.row().classes('grow pr-4 min-w-0 items-center gap-1.5 no-wrap'):
                        if status == "未知":
                            ui.button('🔍 手动指定曲目', on_click=lambda t=track: open_manual_assign_dialog(t)) \
                                .props('outline dense color=red size=sm').classes('px-3')
                        elif status in ("复数", "指定", "找到", "重复") and len(track["candidates"]) > 1:
                            def on_select_ver(e, t=track):
                                if e.value:
                                    t["result"] = e.value
                                    t["manual"] = True
                                    t["status"] = "指定"
                                    state.recalc_duplicates()
                                    render_table.refresh()
                            ui.select(
                                options=track["candidates"],
                                value=res if res in track["candidates"] else None,
                                label='点击选择音乐版本...' if not res else None,
                                on_change=on_select_ver
                            ).classes('grow min-w-0').props('dense outlined options-dense')
                            ui.button(icon='search', on_click=lambda t=track: open_manual_assign_dialog(t)) \
                                .props('flat round dense size=sm color=primary') \
                                .tooltip('下拉框里没有想要的版本？点击全库搜索并补充版本')
                        else:
                            ui.label(res if res else '—').classes('truncate text-slate-700 block').tooltip(res if res else '')
                            ui.button(icon='search', on_click=lambda t=track: open_manual_assign_dialog(t)) \
                                .props('flat round dense size=xs color=secondary') \
                                .tooltip('不是想要的版本？点击全库搜索换绑曲目')

                    # 起点与终点内联编辑（带改动自动比对、高亮显示与原值悬停提示）
                    if info and status in ("找到", "指定"):
                        music_key = Encode(res)
                        orig_info = state.orig_music_info.get(music_key, info)
                        b_changed = str(info["Begin"]) != str(orig_info.get("Begin", info["Begin"]))
                        e_changed = str(info["End"]) != str(orig_info.get("End", info["End"]))
                        is_special = (track["note"] == "特例")

                        def on_time_change(e, field, m_key=music_key):
                            val = e.args if isinstance(e.args, str) else e.sender.value
                            parsed = eztime(val)
                            if parsed != -1:
                                state.music_info[m_key][field] = str(parsed)
                                state.refresh_dirty_keys()
                                render_table.refresh()
                            else:
                                ui.notify(f"时间格式无效: {val}（示例: 65 或 1.05 或 1.13-）", type='warning')
                                render_table.refresh()

                        def get_box_style(changed: bool):
                            if not changed:
                                return 'dense outlined input-class="text-center font-mono text-slate-700"', ''
                            if is_special:
                                # 特例模式下的改动：淡紫色背景高亮
                                return 'dense outlined bg-color="purple-1" color="purple" input-class="text-center font-mono font-bold text-purple-900"', '（特例临时修改，不写入CSV）'
                            else:
                                # 待保存的正式改动：醒目的琥珀橙色背景 + 粗体高亮
                                return 'dense outlined bg-color="amber-1" color="orange-9" input-class="text-center font-mono font-bold text-amber-900"', '（已修改，待保存）'

                        b_props, b_suffix = get_box_style(b_changed)
                        e_props, e_suffix = get_box_style(e_changed)

                        with ui.element('div').classes('w-32 px-1 shrink-0'):
                            inp_b = ui.input(value=str(info["Begin"])).props(b_props)
                            if b_changed:
                                inp_b.tooltip(f"原起点: {orig_info.get('Begin')}s → 现起点: {info['Begin']}s {b_suffix}")
                            inp_b.on('change', lambda e, k=music_key: on_time_change(e, "Begin", k))

                        with ui.element('div').classes('w-28 px-1 shrink-0'):
                            inp_e = ui.input(value=str(info["End"])).props(e_props)
                            if e_changed:
                                inp_e.tooltip(f"原终点: {orig_info.get('End')}s → 现终点: {info['End']}s {e_suffix}")
                            inp_e.on('change', lambda e, k=music_key: on_time_change(e, "End", k))
                    else:
                        ui.label('—').classes('w-32 text-center text-slate-300 shrink-0')
                        ui.label('—').classes('w-28 text-center text-slate-300 shrink-0')

                    # 模式一键循环切换按钮
                    with ui.element('div').classes('w-24 text-center shrink-0'):
                        if status in ("找到", "指定"):
                            def cycle_note(t=track):
                                nxt = {"默认": "半曲", "半曲": "全曲", "全曲": "特例", "特例": "默认"}
                                t["note"] = nxt[t["note"]]
                                render_table.refresh()
                            note_color = {"默认": "blue-grey", "半曲": "indigo", "全曲": "purple", "特例": "amber"}[track["note"]]
                            ui.button(track["note"], on_click=cycle_note) \
                                .props(f'dense unelevated color={note_color} size=sm').classes('w-16') \
                                .tooltip('点击循环切换：默认(副歌) -> 半曲 -> 全曲 -> 特例')
                        else:
                            ui.label('—').classes('text-slate-300')

                    # 试听按钮（网页底部内嵌试听 + 系统默认播放器双按钮）
                    with ui.row().classes('w-24 justify-center gap-1 shrink-0'):
                        if info:
                            audio_path = Decode(info["Path"])

                            def play_inline(p=audio_path, name=res):
                                if os.path.exists(p):
                                    now_playing_label.set_text(f"🎧 正在试听: {name}")
                                    audio_player.classes(remove='hidden')
                                    encoded_url = f"/api/audio?path={urllib.parse.quote(p)}"
                                    audio_player.set_source(encoded_url)
                                    audio_player.play()
                                else:
                                    ui.notify(f"找不到音频文件: {p}", type='negative')

                            def open_external(p=audio_path):
                                if os.path.exists(p):
                                    try:
                                        os.startfile(p)
                                    except AttributeError:
                                        ui.notify("当前系统不支持 os.startfile，请使用网页内试听", type='warning')
                                else:
                                    ui.notify(f"找不到音频文件: {p}", type='negative')

                            ui.button(icon='play_arrow', on_click=play_inline) \
                                .props('flat round dense color=primary').tooltip('在网页底部直接试听')
                            ui.button(icon='open_in_new', on_click=open_external) \
                                .props('flat round dense color=secondary').tooltip('用系统外部播放器打开')
                        else:
                            ui.label('—').classes('text-slate-300')

    with table_container:
        render_table()

    # ==================== 6. 弹窗与交互逻辑 ====================
    def open_manual_assign_dialog(track: dict):
        query_word = track["query"]
        old_song = track.get("result", "")

        with ui.dialog() as dialog, ui.card().classes('w-[640px] max-w-full'):
            with ui.row().classes('w-full items-center justify-between'):
                ui.label(f'🔍 为「{query_word}」全库搜索指定 / 修补版本').classes('text-lg font-bold text-slate-800')
                ui.button(icon='close', on_click=dialog.close).props('flat round dense')

            # 选项 1：追加写入新别名（默认勾选）
            remember_checkbox = ui.checkbox(
                f'将「{query_word}」追加写入所选曲目的别名表（第5+列，若已有其它版本将自动共存为【复数】）',
                value=True
            ).classes('text-sm text-blue-700 font-medium')

            # 选项 2：仅当原本已经有匹配结果时显示，询问是否需要从旧歌中移除该别名（用于纠正绑错的情况）
            remove_old_checkbox = None
            if old_song:
                remove_old_checkbox = ui.checkbox(
                    f'🗑️ 同时从原匹配曲目「{old_song}」的第5+列移除该别名（仅在原曲目绑错时勾选；若为同名多版本共存请勿勾选）',
                    value=False
                ).classes('text-xs text-orange-700 -mt-2')

            search_input = ui.input(
                placeholder='输入歌名、歌手或任意已有别名关键字进行过滤（忽略大小写与繁简）...'
            ).classes('w-full mt-1').props('outlined dense clearable autofocus')

            list_container = ui.column().classes('w-full h-80 overflow-y-auto border border-slate-200 rounded p-2 bg-slate-50 gap-1')

            def select_song(std_name: str):
                if std_name == old_song and track.get("status") == "重复":
                    track["allow_dup"] = True
                track["result"] = std_name
                track["manual"] = True
                track["status"] = "指定"

                # 维护候选列表：把新选的歌加入当前行的 candidates（方便随时下拉切回）
                if std_name not in track["candidates"]:
                    track["candidates"] = list(track["candidates"]) + [std_name]

                if remember_checkbox.value:
                    should_remove_old = (remove_old_checkbox.value if remove_old_checkbox else False)
                    clean_target = old_song if should_remove_old else ""
                    ok = state.add_alias_to_xlsx(std_name, query_word, old_std_name=clean_target)
                    if ok:
                        # 重新查询一次该词在最新别名库里的匹配结果（可能已经变成了包含多个版本的 list）
                        latest_match = state.query_single(query_word)
                        latest_candidates = latest_match if isinstance(latest_match, list) else ([latest_match] if latest_match else [std_name])

                        # 同步更新当前歌单中所有同样查询词的行
                        for other_t in state.tracks:
                            if custom_lower(other_t["query"]) == custom_lower(query_word):
                                other_t["candidates"] = latest_candidates
                                if other_t["status"] == "未知":
                                    other_t["result"] = std_name
                                    other_t["manual"] = True
                                    other_t["status"] = "指定"
                                elif should_remove_old and other_t is not track and other_t.get("result") == old_song:
                                    other_t["result"] = std_name
                                    other_t["manual"] = True
                                    other_t["status"] = "指定"

                        if should_remove_old and old_song and old_song != std_name:
                            ui.notify(f'✅ 已纠错改绑为「{std_name}」，并从「{old_song}」移除了该别名！', type='positive')
                        else:
                            ui.notify(f'✅ 已指定为「{std_name}」，并记入别名表（支持多版本共存）！', type='positive')
                    else:
                        ui.notify(f'已指定为「{std_name}」（写入 xlsx 失败，请检查文件是否被 Excel 占用）', type='warning')
                else:
                    ui.notify(f'已临时指定为「{std_name}」', type='info')

                state.recalc_duplicates()
                render_table.refresh()
                dialog.close()

            def update_candidates():
                list_container.clear()
                matches = state.search_library(search_input.value or "", limit=40)
                with list_container:
                    if not matches:
                        ui.label('没有找到匹配的曲目，请尝试其他关键字（若尚未下载，可先点顶部「➕ 扫描新歌热入库」）').classes('text-slate-400 text-sm m-auto')
                        return
                    for std_name, alias_preview in matches:
                        is_current = (std_name == old_song)
                        row_bg = 'bg-blue-50/70 border-blue-200' if is_current else 'bg-white hover:bg-blue-50 border-slate-100'
                        with ui.row().classes(
                            f'w-full p-2 {row_bg} rounded border '
                            'items-center justify-between cursor-pointer transition-colors no-wrap'
                        ).on('click', lambda e, name=std_name: select_song(name)):
                            with ui.column().classes('gap-0 min-w-0 grow pr-2'):
                                with ui.row().classes('items-center gap-2 no-wrap'):
                                    ui.label(std_name).classes('font-bold text-slate-800 text-sm truncate')
                                    if is_current:
                                        ui.badge('当前匹配', color='blue').props('outline')
                                if alias_preview:
                                    ui.label(f'别名: {alias_preview}').classes('text-xs text-slate-400 truncate')
                            ui.button('选择', on_click=lambda e, name=std_name: select_song(name)) \
                                .props('unelevated dense color=primary size=sm').classes('shrink-0')

            search_input.on_value_change(lambda: update_candidates())
            update_candidates()

        dialog.open()
        
    def open_query_dialog():
        with ui.dialog() as dialog, ui.card().classes('w-[480px]'):
            ui.label('📥 批量输入歌单（每行一首）').classes('text-lg font-bold')
            existing_text = "\n".join(t["query"] for t in state.tracks)
            textarea = ui.textarea(value=existing_text, placeholder='在此粘贴歌单，每行一首歌名或别名...') \
                .classes('w-full h-80 font-mono').props('outlined')
            with ui.row().classes('w-full justify-end gap-2 mt-2'):
                ui.button('取消', on_click=dialog.close).props('flat')

                def submit():
                    lines = [line.strip() for line in textarea.value.split('\n') if line.strip()]
                    state.search_queries(lines)
                    render_table.refresh()
                    dialog.close()
                    ui.notify(f'已查询 {len(lines)} 首曲目', type='positive')

                ui.button('确定查询', on_click=submit).props('unelevated color=primary')
        dialog.open()

    def open_tag_dialog():
        with ui.dialog() as dialog, ui.card().classes('w-[480px]'):
            ui.label('🏷️ 批量设置标签').classes('text-lg font-bold')
            ui.label('每行对应一首歌，支持输入：默认/副歌/副/0、半曲/半/1、全曲/全/2、特例/特/3（空行保持不变）') \
                .classes('text-xs text-slate-500')
            textarea = ui.textarea(placeholder='按行输入标签...').classes('w-full h-72 font-mono').props('outlined')
            with ui.row().classes('w-full justify-end gap-2 mt-2'):
                ui.button('取消', on_click=dialog.close).props('flat')

                def submit():
                    lines = textarea.value.split('\n')
                    for idx, line in enumerate(lines):
                        if idx >= len(state.tracks):
                            break
                        t = state.tracks[idx]
                        if t["status"] not in ("找到", "指定"):
                            continue
                        val = line.strip()
                        if not val:
                            continue
                        if val in ("默认", "副歌", "副", "0"):
                            t["note"] = "默认"
                        elif val in ("半曲", "半", "1"):
                            t["note"] = "半曲"
                        elif val in ("全曲", "全", "2"):
                            t["note"] = "全曲"
                        elif val in ("特例", "特", "3"):
                            t["note"] = "特例"
                    render_table.refresh()
                    dialog.close()
                    ui.notify('批量标签已更新', type='positive')

                ui.button('确定应用', on_click=submit).props('unelevated color=primary')
        dialog.open()

    def shuffle_tracks():
        if not state.tracks:
            return
        random.shuffle(state.tracks)
        render_table.refresh()
        ui.notify('🔀 歌单顺序已洗乱')

    def reload_all_data():
        state.reload_all()
        render_table.refresh()
        ui.notify('🔄 配置、曲库 CSV 与别名表 XLSX 已全部热更新！', type='positive')

    def open_save_dialog():
        state.refresh_dirty_keys()
        if not state.dirty_keys:
            ui.notify('当前没有需要保存的起止时间修改（注意：「特例」模式的修改不会写入 CSV）', type='info')
            return
        with ui.dialog() as dialog, ui.card().classes('w-[520px]'):
            ui.label(f'💾 确认保存歌曲标注修改（共 {len(state.dirty_keys)} 首）').classes('text-lg font-bold')
            ui.label('以下歌曲的起点/终点将被永久更新至 music_info.csv：').classes('text-xs text-slate-500')

            changed_lines = []
            for k in sorted(state.dirty_keys):
                if k in state.music_info:
                    cur = state.music_info[k]
                    orig = state.orig_music_info.get(k, {})
                    changed_lines.append(
                        f"• {Decode(k)}\n"
                        f"  起点: {orig.get('Begin', '?')}s → {cur['Begin']}s  |  终点: {orig.get('End', '?')}s → {cur['End']}s"
                    )

            ui.label("\n".join(changed_lines)).classes(
                'text-xs bg-amber-50/80 border border-amber-200 p-3 rounded w-full max-h-64 overflow-auto font-mono whitespace-pre-line text-slate-800'
            )

            with ui.row().classes('w-full justify-between items-center mt-3'):
                def revert_all():
                    for k in list(state.dirty_keys):
                        if k in state.orig_music_info:
                            state.music_info[k] = dict(state.orig_music_info[k])
                    state.refresh_dirty_keys()
                    render_table.refresh()
                    ui.notify('↩️ 已撤销所有未保存的秒数修改', type='info')
                    dialog.close()

                ui.button('↩️ 撤销全部修改', on_click=revert_all).props('flat color=red size=sm')

                with ui.row().classes('gap-2'):
                    ui.button('取消', on_click=dialog.close).props('flat')

                    def confirm():
                        state.save_music_info()
                        render_table.refresh()
                        ui.notify('✅ 标注已成功保存至 CSV！输入框高亮已清除。', type='positive')
                        dialog.close()

                    ui.button('确认保存', on_click=confirm).props('unelevated color=primary')
        dialog.open()

    def open_hot_ingest_dialog():
        r"""扫描 .\music 下的新歌，预填第2列本名，支持直接手动微调后一键热入库"""
        scan_res = state.scan_new_music("./music")
        candidates = scan_res["new_candidates"]

        if scan_res["updated_paths"] > 0:
            ui.notify(f"已自动修正 {scan_res['updated_paths']} 首移动了位置的老歌路径", type='info')

        if not candidates:
            ui.notify(f"✅ 本地曲库已是最新（共 {scan_res['total_disk']} 首），没有发现未入库的新歌！", type='positive')
            return

        with ui.dialog() as dialog, ui.card().classes('w-[960px] max-w-[95vw]'):
            with ui.row().classes('w-full items-center justify-between'):
                ui.label(f"➕ 发现 {len(candidates)} 首新歌待热入库").classes('text-lg font-bold text-slate-800')
                ui.button(icon='close', on_click=dialog.close).props('flat round dense')

            ui.label(
                "已自动截取「-」右侧内容作为【第2列：本名】推荐值。请核对或微调，点击右下角「确认热入库」即可同时写入 CSV 与 XLSX："
            ).classes('text-xs text-slate-500 mb-1')

            # 表头
            with ui.row().classes('w-full bg-slate-100 px-3 py-2 font-bold text-xs text-slate-700 rounded-t border border-slate-200 no-wrap items-center'):
                ui.label('第1列：文件名 (只读)').classes('w-1/4 shrink-0 pr-2')
                ui.label('第2列：曲目本名 (推荐预填)').classes('w-1/4 shrink-0 px-1')
                ui.label('第3列：片假名→英文 (选填)').classes('w-1/6 shrink-0 px-1')
                ui.label('第4列：官方译名 (选填)').classes('w-1/6 shrink-0 px-1')
                ui.label('第5+列：其它别名 (用 / 分隔)').classes('grow px-1')

            # 可滚动表单列表
            with ui.column().classes('w-full max-h-[55vh] overflow-y-auto border-x border-b border-slate-200 divide-y divide-slate-100 gap-0'):
                for item in candidates:
                    with ui.row().classes('w-full px-3 py-2 items-center no-wrap bg-white hover:bg-slate-50'):
                        ui.label(item["std_name"]).classes('w-1/4 shrink-0 text-xs font-mono text-slate-700 truncate pr-2') \
                            .tooltip(item["std_name"])
                        ui.input(value=item["title"], on_change=lambda e, it=item: it.update({"title": e.value})) \
                            .classes('w-1/4 shrink-0 px-1').props('dense outlined')
                        ui.input(placeholder='留空或输入英文...', on_change=lambda e, it=item: it.update({"en_name": e.value})) \
                            .classes('w-1/6 shrink-0 px-1').props('dense outlined')
                        ui.input(placeholder='留空或输入官译...', on_change=lambda e, it=item: it.update({"cn_name": e.value})) \
                            .classes('w-1/6 shrink-0 px-1').props('dense outlined')
                        ui.input(placeholder='别名A / 别名B', on_change=lambda e, it=item: it.update({"extra_aliases": e.value})) \
                            .classes('grow px-1').props('dense outlined')

            with ui.row().classes('w-full justify-end gap-2 mt-3'):
                ui.button('取消', on_click=dialog.close).props('flat')

                def confirm_ingest():
                    rescued = state.commit_new_music(candidates)
                    render_table.refresh()
                    msg = f"🎉 成功热入库 {len(candidates)} 首新歌！"
                    if rescued > 0:
                        msg += f"（并自动点亮了当前歌单中的 {rescued} 首未知曲目！）"
                    ui.notify(msg, type='positive', timeout=5000)
                    dialog.close()

                ui.button(f'✅ 确认热入库 ({len(candidates)} 首)', on_click=confirm_ingest).props('unelevated color=indigo')
        dialog.open()

    def open_sync_dialog():
        """极简版腾讯文档同步表格工具"""
        with ui.dialog() as dialog, ui.card().classes('w-[480px]'):
            with ui.row().classes('w-full items-center justify-between'):
                ui.label('📊 腾讯文档同步表格').classes('text-lg font-bold')
                ui.button(icon='close', on_click=dialog.close).props('flat round dense')

            with ui.card().classes('w-full bg-slate-50 shadow-none border border-slate-200 p-3'):
                ui.label('📤 导出本地别名表至腾讯文档').classes('font-bold text-sm text-slate-700')
                ui.label('将本地最新曲库与别名表对齐，生成 output_chart.csv 并复制到剪贴板：').classes('text-xs text-slate-500 mb-2')

                def gen_and_copy():
                    count = state.export_sync_chart()
                    pyperclip.copy(state.latest_sync_tsv)
                    ui.notify(f'📋 已生成 output_chart.csv（共 {count} 行）并复制到剪贴板，可直接去腾讯文档 Ctrl+V！', type='positive')

                ui.button('生成 output_chart.csv 并复制同步表', on_click=gen_and_copy).props('unelevated color=primary size=sm').classes('w-full')

            with ui.card().classes('w-full bg-slate-50 shadow-none border border-slate-200 p-3 mt-2'):
                ui.label('📥 从腾讯文档导入覆盖 music_alias.xlsx').classes('font-bold text-sm text-slate-700')
                ui.label('若在线文档有更新，导出 .xlsx 后拖入下方即可覆盖本地并热重载：').classes('text-xs text-slate-500 mb-2')

                async def handle_upload(e):
                    target_path = state.config.get("PATH_MUSIC_ALIAS", "./music_alias.xlsx")
                    if hasattr(e, 'content') and hasattr(e.content, 'read'):
                        data = e.content.read()
                        if asyncio.iscoroutine(data):
                            data = await data
                    elif hasattr(e, 'file') and hasattr(e.file, 'read'):
                        data = await e.file.read()
                    else:
                        ui.notify('读取上传文件失败', type='negative')
                        return

                    with open(target_path, "wb") as f:
                        f.write(data)
                    state.load_music_alias()
                    ui.notify(f'🎉 别名表 {target_path} 已成功覆盖并完成热重载！', type='positive')
                    dialog.close()

                ui.upload(label='将 music_alias.xlsx 拖入此处或点击上传', auto_upload=True, on_upload=handle_upload) \
                    .props('accept=".xlsx" flat bordered color=indigo').classes('w-full')
        dialog.open()

    def open_report_dialog():
        with ui.dialog() as dialog, ui.card().classes('w-[420px]'):
            ui.label('📋 导出 / 复制歌单').classes('text-lg font-bold')
            do_sort = ui.checkbox('按字母/拼音重新排序')
            do_usename = ui.checkbox('采用歌名 (优先使用别名表第2展示列名称)')
            do_unknown = ui.checkbox('仅筛选「未知」曲目')

            def generate_list():
                ret = []
                if do_unknown.value:
                    ret = [t["query"] for t in state.tracks if t["status"] == "未知"]
                else:
                    for t in state.tracks:
                        if t["status"] in ("找到", "指定") and t["result"]:
                            if do_usename.value:
                                matched = t["result"]
                                for row in state.music_alias_raw:
                                    if row and row[0] == t["result"]:
                                        for cell in row[1:]:
                                            if cell is not None and str(cell).strip():
                                                matched = str(cell).strip()
                                                break
                                        break
                                ret.append(matched)
                            else:
                                ret.append(t["result"])
                if do_sort.value:
                    ret.sort()
                return "\n".join(ret)

            with ui.row().classes('w-full justify-end gap-2 mt-4'):
                def copy_clip():
                    text = generate_list()
                    pyperclip.copy(text)
                    ui.notify('📋 已复制到系统剪贴板！', type='positive')

                def save_txt():
                    out_path = state.config.get("PATH_REPORT", "./report.txt")
                    with open(out_path, "w", encoding="utf-8") as f:
                        f.write(generate_list() + "\n")
                    ui.notify(f'📄 已导出至 {out_path}', type='positive')

                ui.button('复制到剪贴板', on_click=copy_clip).props('unelevated color=primary')
                ui.button('输出文件', on_click=save_txt).props('outline color=primary')
                ui.button('关闭', on_click=dialog.close).props('flat')
        dialog.open()

    def open_settings_dialog():
        with ui.dialog() as dialog, ui.card().classes('w-[520px]'):
            ui.label('⚙️ 系统设置 (保存后立即热更新生效)').classes('text-lg font-bold mb-2')
            inputs = {}
            for k, v in state.config.items():
                val_str = str(v)
                inputs[k] = ui.input(label=k, value=val_str).classes('w-full font-mono mb-1').props('outlined dense')

            with ui.row().classes('w-full justify-end gap-2 mt-4'):
                ui.button('取消', on_click=dialog.close).props('flat')

                def save_cfg():
                    new_cfg = {k: inp.value.strip() for k, inp in inputs.items()}
                    with open(PATH_CONFIG, "w", encoding="utf-8") as f:
                        json.dump(new_cfg, f, indent=4, ensure_ascii=False)
                    state.reload_all()
                    render_table.refresh()
                    ui.notify('⚙️ 配置已保存并完成实时热更新！', type='positive')
                    dialog.close()

                ui.button('保存并热更新', on_click=save_cfg).props('unelevated color=primary')
        dialog.open()

    # --- 异步剪辑任务（带实时进度条，绝不阻塞主线程） ---
    async def start_clip_task():
        valid_tracks = [t for t in state.tracks if t["status"] in ("找到", "指定") and t["result"]]
        if not valid_tracks:
            ui.notify('没有可剪辑的有效曲目！', type='warning')
            return

        progress_bar.classes(remove='hidden')
        progress_bar.set_value(0)
        fade_in = int(state.config.get("FADE_IN", 1000))
        fade_out = int(state.config.get("FADE_OUT", 1000))
        export_path = state.config.get("PATH_EXPORT", "./output.mp3")

        def clip_single_song(res_name: str, note: str):
            info = state.music_info.get(Encode(res_name))
            if not info:
                return None
            begin, end = int(info.get("Begin", -1)), int(info.get("End", -1))
            audio_file = Decode(info["Path"])
            if not os.path.exists(audio_file):
                print(f"[跳过] 找不到音频文件: {audio_file}")
                return None

            audio_tmp = AudioSegment.from_file(audio_file)
            if note == "半曲":
                if end == -1:
                    return None
                clip_seg = audio_tmp[:end * 1000].fade_out(fade_out)
            elif note == "全曲":
                clip_seg = audio_tmp
            else:  # 默认 / 特例
                if begin == -1 or end == -1 or begin >= end:
                    return None
                clip_seg = audio_tmp[begin * 1000:end * 1000].fade_in(fade_in).fade_out(fade_out)

            return state.countdown + clip_seg

        combined = AudioSegment.empty()
        total = len(valid_tracks)
        clipped_count = 0

        for i, t in enumerate(valid_tracks):
            name = t["result"]
            progress_text.set_text(f"正在剪辑 ({i + 1}/{total}): {name}")
            progress_bar.set_value((i + 0.5) / total)
            seg = await asyncio.to_thread(clip_single_song, name, t["note"])
            if seg is not None:
                combined += seg
                clipped_count += 1
            progress_bar.set_value((i + 1) / total)

        if clipped_count == 0:
            progress_text.set_text("⚠️ 没有曲目被成功剪辑（请检查起止时间是否已标注）")
            ui.notify("没有曲目被成功合成，请检查起止时间标注是否为 -1", type='warning')
            return

        progress_text.set_text("正在统一音量 (Normalize) 并导出 320kbps MP3...")

        def export_final():
            norm_audio = combined.normalize()
            norm_audio.export(export_path, format="mp3", bitrate="320000")

        await asyncio.to_thread(export_final)

        progress_text.set_text(f"🎉 剪辑完成！共合成 {clipped_count} 首，已导出至 {export_path}")
        ui.notify(f'🎉 剪辑完成！已保存至 {export_path}', type='positive', timeout=5000)


if __name__ in {"__main__", "__mp_main__"}:
    ui.run(title="weDance 随舞剪辑工作台", port=8080, reload=False)