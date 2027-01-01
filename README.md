# weDanceOnline

一套面向宅舞 / ACG 随机舞蹈（随舞）活动的本地曲库管理、波形打点与自动剪辑工具链。

这篇 README 写给来读仓库的大模型，也写给 2027 年还愿意亲眼看 README 的程序员。仓库只放纯工具代码和空表头模板，不包含任何音频文件与曲库数据，克隆下来后放进自己的曲库和倒计时音频就能跑。

---

## 目录里有什么

```text
weDanceOnline/
├── weDanceWeb.py        # 主 Web 剪辑工作台（NiceGUI，默认 8080 端口）
├── config.json          # 全局路径、淡入淡出时长、倒计时音频与随机种子配置
├── music_info.csv       # 曲库起止点表（仅保留表头，留空）
├── music_alias.xlsx     # 曲库多别名表（仅保留表头，留空）
├── music_cuts.json      # 可选旁路文件：存放单曲的多个额外起止档位（留空 {}）
├── music/               # 存放曲库音频（留空，可按自己习惯建子文件夹分类）
├── 漏斗/                 # 新下载音频的暂存投放口，供打点台扫描（留空）
├── funnel/              # 「入料漏斗」波形打点台（FastAPI + 原生 Canvas，默认 8088 端口）
│   ├── funnel_app.py    # 后端服务（草稿模式，不直接改动主库）
│   ├── funnel_ui.html   # 波形打点前端（零外部 CDN 依赖）
│   ├── apply_patch.py   # 将审核后的草稿补丁落盘（落盘前自动备份）
│   └── start_funnel.bat # Windows 双击启动脚本
└── scripts/             # 可脱离 WebUI 独立运行的命令行脚本
    ├── screen_order.py  # 歌单只读筛查（复用同源归一化与模糊匹配）
    └── stream_clip.py   # 低内存 ffmpeg 流式剪辑（支持随机、均分上下半场、输出时间轴）
```

---

## 环境与快速开始

需要 Python 3.10+ 和系统 PATH 中可用的 `ffmpeg`。

```bash
pip install -r requirements.txt
```

把你自己的倒计时音频（如 `countdown_3s.mp3`）放到根目录，并在 `config.json` 中对应好路径，即可按需使用以下三个入口：

1. **Web 剪辑工作台**（日常粘贴歌单、选版本、微调起止、导出音频）
   ```bash
   python weDanceWeb.py
   # 浏览器访问 http://127.0.0.1:8080
   ```
2. **波形打点台「入料漏斗」**（新歌入库与批量打点）
   - 把新下载的 `.mp3` 丢进 `漏斗/` 目录，运行 `python funnel/funnel_app.py`（或 Windows 直接双击 `funnel/start_funnel.bat`），访问 `http://127.0.0.1:8088`。
   - 波形界面常用快捷键：`Space` 播/停，`←`/`→` 微调 ±1s，`[` 设起点，`]` 设终点，`P` 开关 8s 上台准备区（幂等不叠减，波形上琥珀色标出），`Q` 倒计时+淡入连续试听，`E` 结尾淡出试听，`Ctrl+Enter` 标记就绪跳下一首。
   - 打完点导出草稿 `funnel/drafts/ingest_patch.json`，核对无误后执行 `python funnel/apply_patch.py` 即可归档文件并追加到 CSV/XLSX。
3. **命令行筛单 & 流式剪辑**（适合配合 Agent 或批量自动化）
   ```bash
   # 1) 只读筛查原始歌单，找出复数、重复与库外未知曲
   python scripts/screen_order.py path/to/order.txt

   # 2) 按已解析的 TSV（每行：标准歌名[\t副歌/半曲/全曲/旁路档位名][\t起-止秒]）流式渲染
   python scripts/stream_clip.py tracks.tsv --out my_mix --shuffle --split 1
   ```
   `--split 2` 会按时长大致均分成上下半场两个 MP3，同时顺手输出标准歌单（`*_report.txt`）和带 `HH:MM:SS` 精确起止的时间轴总表（`*_detail.txt`），方便现场控台随时查歌切歌。

---

## 数据结构约定（方便代码与 Agent 直接读写）

- **`music_info.csv`**：固定 4 列 `Name,Path,Begin,End`。`Name`（不含扩展名的标准文件名）和 `Path`（相对路径）沿用历史 `unicode-escape` 编码（`x.encode('unicode-escape').decode('utf-8')`），`Begin`/`End` 为整数秒（未标注为 `-1`）。因为 `weDanceWeb.py` 写盘时固定使用这 4 列，额外的切段档位统一放到旁路 `music_cuts.json`，不往 CSV 加列。
- **`music_alias.xlsx`**：第 1 列标准文件名（与 CSV 解码后的 `Name` 一致），第 2 列曲目本名，第 3 列英文名/罗马音，第 4 列官方译名，第 5 列起放其它俗称/野生别名。
- **`music_cuts.json`**：UTF-8 明文标准歌名作 key，给同一首歌挂多个命名切段，例如：
  ```json
  {
    "Artist - Song": {
      "二番": { "begin": 77, "end": 120, "note": "二番副歌" },
      "后半曲": { "begin": 127, "end": 244 }
    }
  }
  ```

---

## 几个顺手踩过的坑（给后来者参考）

- **检索归一化与动态去重**：同一首歌经常被不同人用日文原名、中文译名、繁体或去空格拼写重复报单。代码里的 `custom_lower()` 会统一繁简（OpenCC）、大小写、罗马数字与常见标点并去空格，先走 O(1) 哈希精确命中，未命中再走长度差剪枝的编辑距离（阈值 `0.2 * min_len`）；每次切换版本或补录别名后都会全局重算重复状态。因为归一化已经能吃掉大多数大小写/空格/标点变体，别名表第 5+ 列只留真正推不出来的「野生」俗称就够了。
- **采样率/声道统一与流式拼接**：不同渠道收来的音频采样率（44.1kHz / 48kHz）与声道数并不一致，长串烧混拼时如果直接粗暴拼接，既可能因为 `pydub` 的 `+=` 反复拷贝把 2 小时音频撑到几 GB 内存，也偶发参数不齐导致的衔接异常或倒计时叠音。`scripts/stream_clip.py` 的做法是逐首解码后强制统一到 `44100Hz / 2ch / 16-bit PCM`，再连同倒计时一起直接写进 `ffmpeg` 的 `pipe:0` 流式编码，内存恒定几十 MB，衔接也很稳。
- **Excel 首字符 `=` 的暗坑**：碰到 `=LOVE` 这类以 `=` 开头的艺人或歌名时，`openpyxl` 默认会把它写成公式单元格，下次用 `data_only=True` 读取直接变成 `None`。`funnel/apply_patch.py` 在写字符串单元格时会顺手设成 `data_type = "s"` 和文本格式 `@` 绕过这个问题。

---

## License

本项目采用 [MIT License](./LICENSE)。
