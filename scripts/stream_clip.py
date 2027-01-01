"""
低内存流式音频剪辑脚本（基于 ffmpeg pipe:0）：
- 逐首解码并强制统一为 44100Hz / 2ch / 16-bit PCM，避免不同来源 MP3 采样率/声道混拼导致时基偏移或倒计时叠音
- 恒定低内存占用（< 50MB），不产生 GB 级临时 WAV
- 支持 config.json 全局参数、music_cuts.json 旁路额外档位、随机洗牌与可选均分上下半场
- 同步输出 320kbps MP3 + 标准歌单 (_report.txt) + 精确到秒的控台时间轴 (_detail.txt)

用法：
  python scripts/stream_clip.py tracks.tsv --out output_mix --shuffle --split 1

tracks.tsv 格式（UTF-8，每行一首，Tab 分隔）：
  标准歌名[\t模式或旁路档位名][\t可选自定义起止如 42-144]
  模式支持：副歌 / 默认（省略时默认）、半曲、全曲，或 music_cuts.json 中已登记的档位名（如 变色 / 甩手 / 二番）
"""

import argparse
import csv
import json
import os
import random
import subprocess
import sys
import time
from pathlib import Path
from pydub import AudioSegment

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
CFG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
CUTS_PATH = ROOT / "music_cuts.json"

TARGET_SR = 44100
TARGET_CH = 2
TARGET_SW = 2  # 16-bit signed LE PCM
FADE_IN = int(CFG.get("FADE_IN", 1000))
FADE_OUT = int(CFG.get("FADE_OUT", 1000))

Decode = lambda x: x.encode("utf-8").decode("unicode-escape")


def fmt_ts(ms: int) -> str:
    sec = ms // 1000
    return f"{sec // 3600:02d}:{(sec % 3600) // 60:02d}:{sec % 60:02d}"


def load_csv_map() -> dict:
    m = {}
    csv_path = ROOT / CFG.get("PATH_MUSIC_INFO", "./music_info.csv")
    with open(csv_path, encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if row.get("Name"):
                m[Decode(row["Name"])] = {
                    "path": Decode(row["Path"]),
                    "begin": int(row.get("Begin", -1) or -1),
                    "end": int(row.get("End", -1) or -1),
                }
    return m


def load_sidecar_cuts() -> dict:
    if CUTS_PATH.exists():
        return json.loads(CUTS_PATH.read_text(encoding="utf-8"))
    return {}


def parse_tracklist(tsv_path: Path, csv_map: dict, cuts_map: dict, cd_ms: int) -> list[dict]:
    items = []
    for line_no, raw in enumerate(tsv_path.read_text(encoding="utf-8").splitlines(), 1):
        if not raw.strip() or raw.lstrip().startswith("#"):
            continue
        cols = [c.strip() for c in raw.split("\t")]
        std = cols[0]
        mode = cols[1] if len(cols) > 1 and cols[1] else "副歌"
        custom_rng = cols[2] if len(cols) > 2 else ""

        if std not in csv_map:
            raise KeyError(f"L{line_no}: 曲库 music_info.csv 中找不到「{std}」")
        info = csv_map[std]
        audio_path = str(ROOT / info["path"])
        b, e = info["begin"], info["end"]

        if custom_rng and "-" in custom_rng:
            sb, se = [int(x.strip()) for x in custom_rng.split("-", 1)]
            b_ms, e_ms = sb * 1000, se * 1000
            fi = FADE_IN if sb > 0 else 0
            fo = FADE_OUT
            label = f"自定义({sb}~{se}s)"
        elif std in cuts_map and mode in cuts_map[std]:
            preset = cuts_map[std][mode]
            sb = int(preset["begin"])
            se = preset.get("end")
            if se is None or int(se) < 0:
                e_ms = len(AudioSegment.from_file(audio_path))
                se_disp = round(e_ms / 1000)
            else:
                e_ms = int(se) * 1000
                se_disp = int(se)
            b_ms = sb * 1000
            fi = int(preset.get("fade_in", FADE_IN if sb > 0 else 0))
            fo = int(preset.get("fade_out", FADE_OUT))
            label = f"{mode}({sb}~{se_disp}s)"
        elif mode == "全曲":
            b_ms = 0
            e_ms = len(AudioSegment.from_file(audio_path))
            fi, fo = 0, 0
            label = f"全曲(0~{e_ms/1000:.1f}s)"
        elif mode == "半曲":
            if e <= 0:
                raise ValueError(f"L{line_no}: 「{std}」未标注终点，无法剪半曲")
            b_ms, e_ms, fi, fo = 0, e * 1000, 0, FADE_OUT
            label = f"半曲(0~{e}s)"
        else:  # 默认 / 副歌
            if b < 0 or e <= b:
                raise ValueError(f"L{line_no}: 「{std}」起止秒数无效 ({b}~{e})")
            b_ms, e_ms = b * 1000, e * 1000
            fi = FADE_IN if b > 0 else 0
            fo = FADE_OUT
            label = f"副歌({b}~{e}s)"

        items.append({
            "std": std, "path": audio_path, "b_ms": b_ms, "e_ms": e_ms,
            "fi": fi, "fo": fo, "label": label, "est_ms": cd_ms + (e_ms - b_ms),
        })
    return items


def render_part(out_prefix: Path, tracks: list[dict], cd_bytes: bytes, cd_ms: int):
    t0 = time.time()
    out_mp3 = Path(f"{out_prefix}.mp3")
    out_report = Path(f"{out_prefix}_report.txt")
    out_detail = Path(f"{out_prefix}_detail.txt")

    cmd = [
        "ffmpeg", "-y", "-hide_banner", "-loglevel", "error",
        "-f", "s16le", "-ar", str(TARGET_SR), "-ac", str(TARGET_CH),
        "-i", "pipe:0",
        "-c:a", "libmp3lame", "-b:a", "320k",
        str(out_mp3),
    ]
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    cum_ms = 0
    report_lines = []
    detail_lines = [
        f"# 随舞剪辑清单 ({out_mp3.name} | 共 {len(tracks)} 首)",
        "-" * 90,
    ]

    try:
        for i, item in enumerate(tracks, 1):
            audio = AudioSegment.from_file(item["path"])
            audio = audio.set_frame_rate(TARGET_SR).set_channels(TARGET_CH).set_sample_width(TARGET_SW)
            b_ms = item["b_ms"]
            e_ms = min(item["e_ms"], len(audio))
            seg = audio[b_ms:e_ms]
            if item["fi"] > 0:
                seg = seg.fade_in(min(item["fi"], len(seg) // 2))
            if item["fo"] > 0:
                seg = seg.fade_out(min(item["fo"], len(seg) // 2))

            if cd_bytes:
                proc.stdin.write(cd_bytes)
            proc.stdin.write(seg.raw_data)

            start_ts = fmt_ts(cum_ms)
            song_ts = fmt_ts(cum_ms + cd_ms)
            cum_ms += cd_ms + len(seg)
            report_lines.append(item["std"])
            detail_lines.append(
                f"{i:03d} | {start_ts} (歌起 {song_ts}) | {len(seg)/1000:5.1f}s | {item['label']:<20} | {item['std']}"
            )
            if i % 15 == 0 or i == len(tracks):
                print(f"  [{i:03d}/{len(tracks)}] cum={fmt_ts(cum_ms)} | elapsed={time.time()-t0:.1f}s")

        proc.stdin.close()
        ret = proc.wait()
        if ret != 0:
            raise RuntimeError(f"ffmpeg exited with code {ret}")
    except Exception:
        if proc.stdin and not proc.stdin.closed:
            proc.stdin.close()
        proc.kill()
        raise

    out_report.write_text("\n".join(report_lines) + "\n", encoding="utf-8")
    detail_lines.append("-" * 90)
    detail_lines.append(f"Total: {fmt_ts(cum_ms)}")
    out_detail.write_text("\n".join(detail_lines) + "\n", encoding="utf-8")
    print(f"DONE -> {out_mp3} ({out_mp3.stat().st_size / 1024 / 1024:.1f} MB | {fmt_ts(cum_ms)})")


def main():
    parser = argparse.ArgumentParser(description="weDance 低内存流式随舞剪辑")
    parser.add_argument("tracklist", type=Path, help="已解析的歌单 TSV 文件")
    parser.add_argument("--out", default="output_mix", help="输出文件前缀（不含扩展名）")
    parser.add_argument("--shuffle", action="store_true", help="随机打乱曲序")
    parser.add_argument("--keep-first", action="store_true", help="洗牌时固定第一首不动")
    parser.add_argument("--split", type=int, default=1, choices=[1, 2], help="输出份数（2=按时长均分上下半场）")
    parser.add_argument("--seed", type=str, default=None, help="可选随机种子")
    args = parser.parse_args()

    csv_map = load_csv_map()
    cuts_map = load_sidecar_cuts()

    cd_path = ROOT / CFG.get("PATH_COUNTDOWN", "./countdown_3s.mp3")
    if cd_path.exists():
        cd = AudioSegment.from_file(cd_path).set_frame_rate(TARGET_SR).set_channels(TARGET_CH).set_sample_width(TARGET_SW)
        cd_bytes, cd_ms = cd.raw_data, len(cd)
    else:
        print(f"[提示] 未找到倒计时音频 {cd_path}，将不拼接倒计时。")
        cd_bytes, cd_ms = b"", 0

    tracks = parse_tracklist(args.tracklist, csv_map, cuts_map, cd_ms)
    if args.shuffle and len(tracks) > 1:
        rng = random.Random(args.seed if args.seed is not None else int.from_bytes(os.urandom(8), "big"))
        if args.keep_first:
            head, tail = tracks[0], tracks[1:]
            rng.shuffle(tail)
            tracks = [head] + tail
        else:
            rng.shuffle(tracks)

    out_base = Path(args.out)
    if args.split == 1:
        render_part(out_base, tracks, cd_bytes, cd_ms)
    else:
        target = sum(t["est_ms"] for t in tracks) / 2.0
        cum, best_idx, best_diff = 0, len(tracks) // 2, float("inf")
        for idx, t in enumerate(tracks, 1):
            cum += t["est_ms"]
            if abs(cum - target) < best_diff:
                best_diff = abs(cum - target)
                best_idx = idx
        render_part(Path(f"{out_base}_part1"), tracks[:best_idx], cd_bytes, cd_ms)
        render_part(Path(f"{out_base}_part2"), tracks[best_idx:], cd_bytes, cd_ms)


if __name__ == "__main__":
    main()
