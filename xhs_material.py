#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""小红书生活素材 CLI：链接进，无水印原图+嵌图Excel+编号文件夹出。
提取发动机是 XHS-Downloader（JoeanAmier，GPL-3.0），本工具只调用它，不包含它的代码。
用法见 SKILL.md / README.md。Python 3.10+，依赖 openpyxl、Pillow。
"""
import argparse, asyncio, csv, io, json, re, shutil, subprocess, sys, time, urllib.parse, urllib.request, zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

VERSION = "2027.01.01.1"

GROUPS = {"青年组": "青年组", "年轻组": "青年组", "青年": "青年组", "年轻": "青年组",
          "中年组": "中年组", "中年": "中年组"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".gif", ".bmp"}
ALIASES = {
    "分类": ["分类", "组别", "category"], "序号": ["序号", "编号", "index"],
    "话题": ["真人性争议话题", "争议话题", "话题", "topic"],
    "链接": ["链接", "分享链接", "笔记链接", "url", "link"],
    "二创标题": ["二创标题"], "二创文案": ["二创文案"],
    "场景词": ["场景词", "搜索词", "关键词"], "类型": ["类型", "素材类型", "type"],
}

def norm_group(v):
    v = str(v or "").strip()
    if v not in GROUPS:
        raise ValueError(f"分类只能是青年组/中年组，收到：{v!r}")
    return GROUPS[v]

def state_path(batch): return Path(batch) / ".batch-state.json"

def load_state(batch):
    p = state_path(batch)
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return {"date": Path(batch).name, "items": {}}

def save_state(batch, st):
    state_path(batch).write_text(json.dumps(st, ensure_ascii=False, indent=2), encoding="utf-8")

def read_rows(path):
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = []
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            try: header = [str(c).strip() if c is not None else "" for c in next(it)]
            except StopIteration: continue
            for r in it:
                d = {header[i]: r[i] for i in range(min(len(header), len(r))) if header[i]}
                if any(v not in (None, "") for v in d.values()):
                    if "分类" not in d:  # sheet名如「青年13」时用sheet名推分类
                        for k in GROUPS:
                            if k in ws.title: d["分类"] = k; break
                    rows.append(d)
        return rows
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))

def pick(row, field):
    for k in ALIASES[field]:
        if row.get(k) not in (None, ""):
            return str(row[k]).strip()
    return ""

def parse_items(rows):
    items, counters = [], {}
    for row in rows:
        link = pick(row, "链接")
        m = re.search(r"https?://\S+", link)
        if m: link = m.group(0).rstrip("，。；、）)")
        if not link: continue
        group = norm_group(pick(row, "分类"))
        idx_raw = pick(row, "序号")
        counters[group] = counters.get(group, 0) + 1
        idx = int(re.sub(r"\D", "", idx_raw) or counters[group])
        counters[group] = max(counters[group], idx)
        typ_raw = pick(row, "类型").lower()
        items.append({"分类": group, "序号": idx, "话题": pick(row, "话题"),
                      "类型": "视频" if typ_raw in ("视频", "video", "mp4") else "图文",
                      "链接": link, "二创标题": pick(row, "二创标题"),
                      "二创文案": pick(row, "二创文案"), "场景词": pick(row, "场景词")})
    return items

# ---------- init ----------
def cmd_init(a):
    d = a.date or date.today().strftime("%Y%m%d")
    if not re.fullmatch(r"\d{8}", d): sys.exit("日期格式要 YYYYMMDD，如 20261226")
    batch = Path(a.out) / d
    for g in ("青年组", "中年组"): (batch / g).mkdir(parents=True, exist_ok=True)
    st = load_state(batch); st["date"] = d
    st["plan"] = {"青年组": a.young, "中年组": a.middle}
    save_state(batch, st)
    tpl = batch / "links.csv"
    if not tpl.exists():
        tpl.write_text("分类,序号,类型,真人性争议话题,场景词,链接,二创标题,二创文案\n"
                       "青年组,1,图文,示例话题（改掉）,场景词,https://www.xiaohongshu.com/explore/xxx?xsec_token=xxx,,\n"
                       "青年组,2,视频,示例视频话题（改掉）,场景词,https://www.xiaohongshu.com/explore/xxx?xsec_token=xxx,,\n",
                       encoding="utf-8-sig")
    print(f"批次已建：{batch}（青年组/中年组/ + links.csv 模板）")
    print(f"Excel 将生成在日期总文件夹根目录：{batch / (d + '-小红书养号素材.xlsx')}")
    return 0

# ---------- extract ----------
def mock_extract(item, folder):
    from PIL import Image, ImageDraw
    if "fail" in item["链接"]: raise RuntimeError("模拟失败：链接无token/笔记不存在")
    if item.get("类型") == "视频" or "video" in item["链接"]:
        from PIL import Image, ImageDraw
        img = Image.new("RGB", (900, 1200), (180, 200, 220))
        ImageDraw.Draw(img).text((40, 40), "MOCK VIDEO COVER", fill=(60, 40, 30))
        img.save(folder / "cover.jpg", quality=90)
        (folder / "video01.mp4").write_bytes(b"\x00\x00\x00\x18ftypmp42mock-video")
        return {"作品类型": "视频", "原标题": "模拟视频笔记", "原文案": "模拟视频文案",
                "原标签": "生活 日常", "发布时间": "2026-12-26_10:00:00",
                "作者": "mock作者", "files": ["cover.jpg", "video01.mp4"]}
    files = []
    for i in range(1, 4):
        ext = ".webp" if i == 2 else ".jpg"  # 模拟原图 webp，交付须转 jpg
        p = folder / f"{i:02d}{ext}"
        img = Image.new("RGB", (900, 1200), (200 + i * 15, 180, 160))
        ImageDraw.Draw(img).text((40, 40), f"MOCK {item['分类']} {item['序号']:02d}-{i}", fill=(60, 40, 30))
        img.save(p, quality=90); files.append(p.name)
    files = normalize_images_jpg(folder, files)
    if item["序号"] == 1:  # 模拟实况图：01.jpg + 01.MOV 同名配对（爱思助手格式）
        (folder / "01.MOV").write_bytes(b"\x00\x00\x00\x18ftypmp42mock-live")
        files.append("01.MOV")
    return {"作品类型": "图文", "原标题": f"模拟原标题{item['序号']}",
            "原文案": "模拟原文案，真实运行时这里是笔记正文。", "原标签": "生活 日常",
            "发布时间": "2026-12-26_10:00:00", "作者": "mock作者", "files": files}

def find_xhs(a):
    cands = [a.xhs_path, str(Path(__file__).parent / "tools" / "xhs-downloader"),
             str(Path.home() / "workspace" / "tools" / "xhs-downloader")]
    for c in cands:
        if c and (Path(c) / "source" / "__init__.py").exists(): return Path(c)
    return None

async def real_extract_all(items_todo, a, batch, st):
    xhs_dir = find_xhs(a)
    if not xhs_dir:
        sys.exit("没找到 XHS-Downloader。请从官方 GitHub JoeanAmier/XHS-Downloader 下载，"
                 "解压到本工具 tools/xhs-downloader/（含 source 文件夹），或用 --xhs-path 指定路径。")
    sys.path.insert(0, str(xhs_dir))
    from source import XHS  # noqa
    async with XHS(work_path=str(batch), folder_name="_xhs_tmp", image_format="JPEG",
                   live_download=True, video_download=a.allow_video,
                   download_record=False, record_data=False, author_archive=False) as xhs:
        for item, folder in items_todo:
            yield item, folder, await xhs.extract(item["链接"], download=False)

def download(url, dest, force_ext=None):
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130 Safari/537.36",
        "Referer": "https://www.xiaohongshu.com/"}
    try:
        import requests
        r = requests.get(url, headers=headers, timeout=60)
        r.raise_for_status()
        data = r.content
        ctype = (r.headers.get("Content-Type") or "").split(";")[0].strip()
    except ImportError:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = resp.read()
            ctype = resp.headers.get_content_type()
    ext = {"image/jpeg": ".jpg", "image/png": ".png", "image/webp": ".webp",
           "video/mp4": ".mp4"}.get(ctype) or Path(url.split("?")[0]).suffix.lower() or ".jpg"
    if ext not in IMG_EXT and ext != ".mp4": ext = ".jpg"
    if force_ext: ext = force_ext
    p = Path(str(dest) + ext); p.write_bytes(data); return p

def ensure_jpg(path):
    """实况配对图必须是 .jpg（爱思助手认 xxx.jpg + xxx.MOV 同名配对）。"""
    if path.suffix == ".jpg":
        return path
    from PIL import Image
    out = path.with_suffix(".jpg")
    Image.open(path).convert("RGB").save(out, quality=95)
    path.unlink()
    return out

def normalize_images_jpg(folder, files):
    """图片统一转 JPG 交付（用户定：不要 WEBP 等其他格式）。转不了报错进待补抓。"""
    out = []
    for f in files:
        if Path(f).suffix.lower() in IMG_EXT and not f.endswith(".jpg"):
            try:
                out.append(ensure_jpg(folder / f).name)
            except Exception as e:
                raise RuntimeError(f"图片 {f} 转 JPG 失败：{e}")
        else:
            out.append(f)
    return out

def ensure_video_cover(folder, files):
    """视频条目必须有 mp4 + 封面图：引擎没给封面就用 ffmpeg 抽一帧，都没有就报错进待补抓。"""
    mp4s = [f for f in files if Path(f).stem.startswith("video") and Path(f).suffix.lower() in (".mp4", ".mov")]
    if not mp4s:
        raise RuntimeError("视频条目没下载到 mp4")
    if any(Path(f).stem == "cover" for f in files):
        return files
    imgs = [f for f in files if Path(f).suffix.lower() in IMG_EXT]
    if imgs:
        shutil.copyfile(folder / imgs[0], folder / "cover.jpg")
        return files + ["cover.jpg"]
    ff = shutil.which("ffmpeg")
    if ff:
        r = subprocess.run([ff, "-y", "-ss", "1", "-i", str(folder / mp4s[0]),
                            "-frames:v", "1", str(folder / "cover.jpg")],
                           capture_output=True, text=True)
        if r.returncode == 0 and (folder / "cover.jpg").exists():
            return files + ["cover.jpg"]
    raise RuntimeError("视频没拿到封面图（引擎未返回封面且无 ffmpeg 抽帧）")

def save_real(data, folder, allow_video):
    if isinstance(data, list):  # XHS-Downloader extract 返回列表
        data = next((x for x in data if isinstance(x, dict) and x), None)
    if not data: raise RuntimeError("提取返回空：链接可能无xsec_token、已删除或被限制")
    typ = str(data.get("作品类型") or "")
    meta = {"作品类型": typ, "原标题": data.get("作品标题") or "",
            "原文案": data.get("作品描述") or "", "原标签": data.get("作品标签") or "",
            "发布时间": str(data.get("发布时间") or ""), "作者": data.get("作者昵称") or ""}
    if typ == "视频" and not allow_video:
        meta["files"] = []; return meta
    urls = data.get("下载地址") or []
    if isinstance(urls, str): urls = urls.split()
    lives = data.get("动图地址") or []
    if isinstance(lives, str): lives = [x if x != "NaN" else None for x in lives.split()]
    files = []
    for i, u in enumerate(urls, 1):
        if not u: continue
        if typ == "视频":
            p = download(u, folder / "video01")
            if p.suffix.lower() in IMG_EXT:  # 视频笔记的封面图
                cover = folder / "cover.jpg"
                if cover.exists(): p.unlink()
                else: p.rename(cover); files.append(cover.name)
            else:
                files.append(p.name)
            continue
        p = download(u, folder / f"{i:02d}")
        files.append(p.name)
        live = lives[i - 1] if i - 1 < len(lives) else None
        if live:
            jpg = ensure_jpg(p)
            if jpg.name != p.name:
                files[files.index(p.name)] = jpg.name
            lp = download(live, folder / f"{i:02d}", force_ext=".MOV")
            files.append(lp.name)
    if not files: raise RuntimeError("没下载到任何文件")
    files = normalize_images_jpg(folder, files)
    if typ == "视频":
        files = ensure_video_cover(folder, files)
    meta["files"] = files
    return meta


# ---------- 第三方解析站引擎（云端投链接，解析站服务器去取，不直连小红书） ----------
TOOLPRO_URL = "https://www.toolpro.cc/tool/xiaohongshu-parser"

def toolpro_extract(link, folder, allow_video, want_video=False):
    """把链接投给 ToolPro 解析站（免费、无需注册），拿无水印原图/实况/文案。
    解析站服务器直连小红书，本机只和解析站说话，海外出口不直连小红书。"""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130 Safari/537.36",
        "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8"}
    j = None
    for attempt in range(3):
        try:
            # 解析站响应无 Content-Length 且会提前断开，urllib 易 IncompleteRead；
            # requests 能完整读回（2026-12-26 本机实测），优先用它。
            import requests
            r = requests.post(TOOLPRO_URL,
                              data={"action": "parse", "text": link, "cookie": ""},
                              headers=headers, timeout=100)
            r.raise_for_status()
            j = r.json()
            break
        except ImportError:
            body = urllib.parse.urlencode({"action": "parse", "text": link, "cookie": ""}).encode()
            req = urllib.request.Request(TOOLPRO_URL, data=body, headers=headers)
            with urllib.request.urlopen(req, timeout=100) as resp:
                j = json.loads(resp.read().decode("utf-8", "ignore"))
            break
        except Exception:
            if attempt == 2: raise
            time.sleep(3)
    if not j.get("ok"):
        raise RuntimeError("解析站返回失败：" + str(j.get("error") or "未知")[:200])
    d = j.get("data") or {}; m = d.get("meta") or {}
    origs = [x for x in (d.get("images") or []) if "原图" in str(x.get("label", ""))]
    videos = d.get("videos") or []; lives = d.get("live") or []
    meta = {"作品类型": "视频" if videos and (want_video or not origs) else "图文",
            "原标题": m.get("title") or "", "原文案": m.get("desc") or m.get("pure_desc") or "",
            "原标签": " ".join("#" + t for t in (m.get("hashtags") or [])),
            "发布时间": str(m.get("create_time") or ""), "作者": m.get("author") or ""}
    if meta["作品类型"] == "视频" and not allow_video:
        meta["files"] = []; return meta
    def dl(item, dest, force_ext=None):
        sg = item.get("signed") or {}
        if sg.get("u"):
            url = TOOLPRO_URL + "?action=download&u=" + urllib.parse.quote(sg["u"]) + \
                  "&sig=" + urllib.parse.quote(sg.get("sig", "")) + "&name=" + urllib.parse.quote(dest.name)
        else:
            url = item.get("url") or ""
        if not url: raise RuntimeError("解析站没给下载地址")
        return download(url, dest, force_ext=force_ext)
    files = []
    if meta["作品类型"] == "视频" and origs:
        files.append(dl(origs[0], folder / "cover").name)
        if Path(files[0]).stem != "cover":
            (folder / files[0]).rename(folder / "cover.jpg"); files[0] = "cover.jpg"
    else:
        for i, im in enumerate(origs, 1):
            files.append(dl(im, folder / f"{i:02d}").name)
    for i, lv in enumerate(lives, 1):
        try:
            if i - 1 < len(files) and Path(files[i - 1]).suffix.lower() in IMG_EXT:
                jpg = ensure_jpg(folder / files[i - 1])
                files[i - 1] = jpg.name
            files.append(dl(lv, folder / f"{i:02d}", force_ext=".MOV").name)
        except Exception: pass
    if allow_video:
        for i, v in enumerate(videos, 1):
            files.append(dl(v, folder / f"video{i:02d}").name)
    if not files: raise RuntimeError("解析站没返回原图/视频")
    files = normalize_images_jpg(folder, files)
    if meta["作品类型"] == "视频":
        files = ensure_video_cover(folder, files)
    meta["files"] = files
    return meta


WANYI_ZIP_URL = "https://codeload.github.com/Ryan7t/wanyi-watermark/zip/refs/heads/master"

def wanyi_extract(link, folder, allow_video):
    """GitHub 去水印工具 wanyi-watermark（云端本地运行）：投链接出原图/视频/标题/文案。"""
    here = Path(__file__).parent
    wdir = here / "tools" / "wanyi-watermark"
    if not (wdir / "wanyi_watermark" / "xiaohongshu_processor.py").exists():
        raise RuntimeError("wanyi-watermark 未安装，先跑 setup")
    sys.path.insert(0, str(wdir))
    from wanyi_watermark.xiaohongshu_processor import XiaohongshuProcessor
    r = XiaohongshuProcessor(timeout=30).parse_media(link)
    meta = {"作品类型": "视频" if r.get("type") == "video" else "图文",
            "原标题": r.get("title") or "", "原文案": r.get("desc") or "",
            "原标签": "", "发布时间": "", "作者": ""}
    if meta["作品类型"] == "视频" and not allow_video:
        meta["files"] = []; return meta
    files = []
    for i, im in enumerate(r.get("images") or [], 1):
        files.append(download(im.get("url_png") or im.get("url_webp"), folder / f"{i:02d}").name)
    if allow_video and r.get("url"):
        files.append(download(r["url"], folder / "video01").name)
    if not files: raise RuntimeError("wanyi 没返回图片/视频")
    files = normalize_images_jpg(folder, files)
    if meta["作品类型"] == "视频":
        files = ensure_video_cover(folder, files)
    meta["files"] = files
    return meta

def cmd_extract(a):
    batch = Path(a.batch); st = load_state(batch)
    items = parse_items(read_rows(a.links))
    if not items: sys.exit("链接表里没有可用行（检查分类/链接列）")
    if any(it.get("类型") == "视频" for it in items) and not a.allow_video:
        a.allow_video = True
        print("链接表里有视频条目，自动开启视频提取")
    todo = []
    seen_keys = set()
    for item in items:
        key = f"{item['分类']}-{item['序号']:02d}"
        if key in seen_keys:
            sys.exit(f"链接表里 {key} 重复了，一个序号只能对应一条笔记")
        seen_keys.add(key)
        folder = batch / item["分类"] / f"{item['序号']:02d}"
        old = st["items"].get(key, {})
        link_changed = bool(old.get("链接")) and old["链接"].strip() != item["链接"].strip()
        if old.get("status") == "done" and old.get("files") and not link_changed and \
                all((folder / f).exists() for f in old["files"]):
            old.update({k: item[k] for k in ("话题", "二创标题", "二创文案", "链接", "类型") if item[k]})
            st["items"][key] = old
            print(f"跳过已完成 {key}（断点续跑）"); continue
        if link_changed and old.get("files"):
            for f in old["files"]:
                fp = folder / f
                if fp.exists(): fp.unlink()
            print(f"链接已变更 {key}：清掉旧图，重新提取（换备选）")
        folder.mkdir(parents=True, exist_ok=True)
        todo.append((item, folder))
    async def run_real():
        async for item, folder, data in real_extract_all(todo, a, batch, st):
            yield item, folder, data
    results = []
    if not a.mock and getattr(a, "engine", "auto") in ("auto", "toolpro") and todo:
        remain = []
        for item, folder in todo:
            try:
                results.append((item, folder, toolpro_extract(item["链接"], folder, a.allow_video, item.get("类型") == "视频"), None))
                print(f"解析站提取成功 {item['分类']}-{item['序号']:02d}")
            except Exception as e:
                print(f"解析站失败 {item['分类']}-{item['序号']:02d}：{e}，换 GitHub 去水印工具 wanyi 再试")
                try:
                    results.append((item, folder, wanyi_extract(item["链接"], folder, a.allow_video), None))
                    print(f"wanyi 提取成功 {item['分类']}-{item['序号']:02d}")
                except Exception as e2:
                    print(f"wanyi 失败 {item['分类']}-{item['序号']:02d}：{e2}")
                    remain.append((item, folder))
            time.sleep(2)  # 对解析站放慢节奏
        todo = remain if getattr(a, "engine", "auto") == "auto" else []
        for item, folder in (remain if getattr(a, "engine", "auto") == "toolpro" else []):
            results.append((item, folder, None, "解析站提取失败"))
    if a.mock:
        for item, folder in todo:
            try: results.append((item, folder, mock_extract(item, folder), None))
            except Exception as e: results.append((item, folder, None, str(e)))
    elif todo:
        async def collect():
            out = []
            async for item, folder, data in run_real():
                try: out.append((item, folder, save_real(data, folder, a.allow_video), None))
                except Exception as e: out.append((item, folder, None, str(e)))
            return out
        results.extend(asyncio.run(collect()))
    for item, folder, meta, err in results:
        key = f"{item['分类']}-{item['序号']:02d}"
        rec = {**item, "folder": f"{item['分类']}/{item['序号']:02d}"}
        if err:
            rec.update(status="failed", error=err, files=[])
            print(f"失败 {key}：{err}（进待补抓，不卡整批）")
        elif item.get("类型") == "视频" and meta.get("作品类型") != "视频":
            rec.update(status="failed", error="标了视频但提取到的是图文，换一条视频笔记", files=[])
            print(f"失败 {key}：标了视频但提取到图文（进待补抓）")
        elif item.get("类型") != "视频" and meta.get("作品类型") == "视频" and a.allow_video:
            rec.update(status="failed", error="标了图文但提取到的是视频，换一条图文笔记或改类型", files=[])
            print(f"失败 {key}：标了图文但提取到视频（进待补抓）")
        elif meta["作品类型"] == "视频" and not a.allow_video:
            rec.update(status="skipped-video", **meta)
            print(f"跳过纯视频 {key}（默认不提取，--allow-video 可开）")
        else:
            rec.update(status="done", **meta)
            print(f"完成 {key}：{len(meta['files'])} 个文件")
        st["items"][key] = rec
    save_state(batch, st)
    done = sum(1 for v in st["items"].values() if v["status"] == "done")
    print(f"本批状态：完成 {done} / 共 {len(st['items'])}，状态文件 {state_path(batch)}")
    return 0

# ---------- finalize ----------
def thumb(src, tmpdir, idx):
    from PIL import Image
    im = Image.open(src).convert("RGB")
    im.thumbnail((220, 280))
    p = Path(tmpdir) / f"t{idx}.png"; im.save(p); return p, im.size

def cmd_finalize(a):
    batch = Path(a.batch).resolve(); st = load_state(batch)
    d = st.get("date") or batch.name
    xlsx = batch / f"{d}-小红书养号素材.xlsx"
    assert xlsx.parent == batch, "Excel 必须在日期总文件夹根目录内"
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font
    import tempfile
    items = sorted(st["items"].values(), key=lambda x: (x["分类"], x["序号"]))
    wb = Workbook(); ws = wb.active; ws.title = "素材汇总"
    head = ["序号", "分类", "类型", "图片预览（视频为封面）", "真人性争议话题", "二创标题", "二创文案", "图片文件夹"]
    ws.append(head)
    for c in ws[1]: c.font = Font(bold=True)
    widths = [8, 10, 8, 34, 34, 28, 52, 18]
    for i, w in enumerate(widths, 1): ws.column_dimensions[chr(64 + i)].width = w
    with tempfile.TemporaryDirectory() as td:
        row = 2; n = 0
        for it in items:
            if it["status"] != "done": continue
            ws.cell(row, 1, it["序号"]); ws.cell(row, 2, it["分类"])
            ws.cell(row, 3, it.get("类型") or it.get("作品类型") or "图文")
            ws.cell(row, 5, it.get("话题", "")); ws.cell(row, 6, it.get("二创标题", ""))
            ws.cell(row, 7, it.get("二创文案", "")); ws.cell(row, 8, it["folder"])
            for c in range(1, 9):
                ws.cell(row, c).alignment = Alignment(wrap_text=True, vertical="top")
            y, total_h = 0, 0
            for f in it.get("files", []):
                src = batch / it["folder"] / f
                if src.suffix.lower() not in IMG_EXT or not src.exists(): continue
                n += 1; tp, (w, h) = thumb(src, td, n)
                xi = XLImage(str(tp)); xi.width, xi.height = w // 2, h // 2
                from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
                from openpyxl.drawing.xdr import XDRPositiveSize2D
                xi.anchor = OneCellAnchor(_from=AnchorMarker(col=3, colOff=0, row=row - 1,
                                                            rowOff=int(y * 9525)),
                                          ext=XDRPositiveSize2D(cx=int(xi.width * 9525),
                                                                cy=int(xi.height * 9525)))
                ws.add_image(xi); y += h // 2 + 4; total_h = y
            ws.row_dimensions[row].height = max(90, total_h * 0.75)
            row += 1
        ws2 = wb.create_sheet("内部信息")
        ws2.append(["序号", "分类", "类型", "原标题", "原文案", "原标签", "链接", "发布时间", "作者", "文件", "状态"])
        for it in items:
            ws2.append([it["序号"], it["分类"], it.get("类型") or it.get("作品类型") or "图文",
                        it.get("原标题", ""), it.get("原文案", ""),
                        it.get("原标签", ""), it.get("链接", ""), it.get("发布时间", ""),
                        it.get("作者", ""), " ".join(it.get("files", [])), it["status"]])
        ws3 = wb.create_sheet("待补抓")
        ws3.append(["序号", "分类", "真人性争议话题", "链接", "原因"])
        for it in items:
            if it["status"] != "done":
                ws3.append([it["序号"], it["分类"], it.get("话题", ""), it.get("链接", ""),
                            it.get("error", it["status"])])
        wb.save(xlsx)
    print(f"Excel 已生成（日期总文件夹根目录内）：{xlsx}")
    if not a.no_zip:
        zpath = batch.parent / f"{d}.zip"
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for p in sorted(batch.rglob("*")):
                if p.is_file() and "_xhs_tmp" not in p.parts:
                    z.write(p, Path(d) / p.relative_to(batch))
        print(f"整包 zip：{zpath}")
    return 0

# ---------- validate / ledger ----------
def ledger_rows(path):
    p = Path(path)
    if not p.exists(): return []
    with p.open(encoding="utf-8-sig", newline="") as f: return list(csv.DictReader(f))

def cmd_ledger(a):
    rows = ledger_rows(a.ledger)
    topics = {r.get("话题", "").strip() for r in rows}
    if a.action == "check":
        if a.topic.strip() in topics:
            print(f"拒绝：一模一样的话题已用过：{a.topic}"); return 2
        print("可用：账本里没有一模一样的话题（同主题换说法可以）"); return 0
    if a.topic.strip() in topics:
        print(f"拒绝写入：一模一样的话题已存在：{a.topic}"); return 2
    new = not Path(a.ledger).exists()
    with Path(a.ledger).open("a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if new: w.writerow(["日期", "分类", "话题"])
        w.writerow([a.date or date.today().strftime("%Y%m%d"), norm_group(a.group), a.topic.strip()])
    print(f"已记入话题账本：{a.topic}"); return 0

def _parse_pub_date(v):
    v = str(v or "").strip()
    if not v: return None
    if re.fullmatch(r"\d{10}", v) or re.fullmatch(r"\d{13}", v):
        ts = int(v) / (1000 if len(v) == 13 else 1)
        try: return datetime.fromtimestamp(ts).date()
        except (OverflowError, OSError, ValueError): return None
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", v)
    if m:
        try: return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError: return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", v)
    if m:
        try: return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError: return None
    return None

def cmd_validate(a):
    batch = Path(a.batch).resolve(); st = load_state(batch); d = st.get("date") or batch.name
    problems, warnings = [], []
    xlsx = batch / f"{d}-小红书养号素材.xlsx"
    if xlsx.parent != batch or not xlsx.exists():
        problems.append(f"Excel 不在日期总文件夹根目录内或不存在：{xlsx}")
    items = list(st["items"].values())
    plan = st.get("plan") or {}
    for g in ("青年组", "中年组"):
        done = [i for i in items if i["分类"] == g and i["status"] == "done"]
        target = plan.get(g)
        print(f"{g}：完成 {len(done)} 条" + (f" / 计划 {target} 条" if target else ""))
        if target and len(done) < target:
            problems.append(f"{g} 只完成 {len(done)} 条，计划 {target} 条，缺 {target - len(done)} 条")
        if target and len(done) > target:
            warnings.append(f"{g} 完成 {len(done)} 条，比计划 {target} 条多")
    # Excel 嵌图数量必须和完成条目的图片文件数对上
    expected_imgs = sum(1 for it in items if it["status"] == "done"
                        for f in it.get("files", []) if Path(f).suffix.lower() in IMG_EXT)
    if xlsx.exists():
        try:
            from openpyxl import load_workbook
            wb = load_workbook(xlsx)
            ws = wb["素材汇总"] if "素材汇总" in wb.sheetnames else wb.active
            if len(ws._images) != expected_imgs:
                problems.append(f"Excel 嵌图 {len(ws._images)} 张，完成条目图片共 {expected_imgs} 张，对不上")
        except Exception as e:
            problems.append(f"Excel 打不开或嵌图读不了：{e}")
    # zip 必须存在且含 Excel
    zpath = batch.parent / f"{d}.zip"
    if not zpath.exists():
        problems.append(f"整包 zip 不存在：{zpath}")
    else:
        try:
            names = zipfile.ZipFile(zpath).namelist()
            if f"{d}/{xlsx.name}" not in names:
                problems.append("zip 里没有日期总文件夹根目录下的 Excel")
        except Exception as e:
            problems.append(f"zip 打不开：{e}")
    # 账本里往日用过的一模一样话题不许再用（本批当天记的除外）
    ledger_old = {}
    if a.ledger:
        for r in ledger_rows(a.ledger):
            t = (r.get("话题") or "").strip()
            rd = re.sub(r"\D", "", str(r.get("日期") or ""))
            if t and rd and rd != re.sub(r"\D", "", str(d)):
                ledger_old[t] = rd
    batch_date = _parse_pub_date(d)
    seen = {}
    for it in items:
        key = f"{it['分类']}-{it['序号']:02d}"
        if not it.get("话题"): problems.append(f"{key} 缺真人性争议话题（必填，要贴图）")
        t = (it.get("话题") or "").strip()
        if t and t in seen: problems.append(f"{key} 话题与 {seen[t]} 一模一样：{t}")
        if t: seen[t] = key
        if t and t in ledger_old:
            problems.append(f"{key} 话题 {ledger_old[t]} 已用过，一模一样不许重复：{t}")
        if it["status"] == "done":
            imgs = [f for f in it.get("files", []) if Path(f).suffix.lower() in IMG_EXT]
            is_video = it.get("类型") == "视频" or it.get("作品类型") == "视频"
            if is_video:
                vids = [f for f in it.get("files", [])
                        if Path(f).stem.startswith("video") and Path(f).suffix.lower() in (".mp4", ".mov")]
                if not vids: problems.append(f"{key} 是视频条目但没有 mp4 文件")
                if not imgs: problems.append(f"{key} 是视频条目但没有封面图")
            elif not imgs:
                problems.append(f"{key} 没有图片")
            for f in it.get("files", []):
                if f.endswith(".MOV") and f"{Path(f).stem}.jpg" not in it.get("files", []):
                    problems.append(f"{key} 实况 {f} 缺同名 jpg 配对（爱思助手认 xxx.jpg+xxx.MOV）")
                if Path(f).suffix.lower() in IMG_EXT and not f.endswith(".jpg"):
                    problems.append(f"{key} 图片 {f} 不是 JPG（图片统一 JPG，不要 WEBP 等格式）")
                if "_live" in f:
                    problems.append(f"{key} 实况命名还是旧格式 {f}，应为同名 xxx.jpg+xxx.MOV")
            for f in it.get("files", []):
                if not (batch / it["folder"] / f).exists(): problems.append(f"{key} 文件缺失 {f}")
            if not (it.get("二创标题") or "").strip(): problems.append(f"{key} 缺二创标题")
            if not (it.get("二创文案") or "").strip(): problems.append(f"{key} 缺二创文案")
            pub = _parse_pub_date(it.get("发布时间"))
            if pub is None:
                warnings.append(f"{key} 发布时间拿不到，7天内没法自动核对，靠选图时人工确认")
            elif batch_date and (pub < batch_date - timedelta(days=7) or pub > batch_date + timedelta(days=1)):
                problems.append(f"{key} 发布时间 {pub} 不在批次日期 {batch_date} 的7天内")
        else:
            print(f"待补抓/跳过 {key}：{it.get('error', it['status'])}")
    vid_done = sum(1 for i in items if i["status"] == "done"
                   and (i.get("类型") == "视频" or i.get("作品类型") == "视频"))
    if vid_done: print(f"其中视频完成 {vid_done} 条（mp4+封面）")
    for w in warnings: print("提醒：", w)
    if problems:
        print("校验不通过："); [print(" -", p) for p in problems]; return 1
    print(f"校验通过。Excel 位置确认在日期总文件夹根目录：{xlsx}")
    return 0


def cmd_import_video(a):
    """浏览器插件（蜗牛/猫抓）手动嗅探下载的视频，导入批次对应编号文件夹。"""
    batch = Path(a.batch); st = load_state(batch)
    items = parse_items(read_rows(a.links))
    group = norm_group(a.group)
    item = next((it for it in items if it["分类"] == group and it["序号"] == a.index), None)
    if not item:
        sys.exit(f"链接表里没有 {group}-{a.index:02d}")
    src = Path(a.file)
    if not src.exists() or src.suffix.lower() != ".mp4":
        sys.exit(f"视频文件不存在或不是 mp4：{src}")
    folder = batch / group / f"{a.index:02d}"
    folder.mkdir(parents=True, exist_ok=True)
    if src.resolve() != (folder / "video01.mp4").resolve():
        shutil.copyfile(src, folder / "video01.mp4")
    files = ["video01.mp4"]
    if a.cover:
        cov = Path(a.cover)
        if not cov.exists(): sys.exit(f"封面文件不存在：{cov}")
        if cov.resolve() != (folder / "cover.jpg").resolve():
            shutil.copyfile(cov, folder / f"cover{cov.suffix.lower()}")
            ensure_jpg(folder / f"cover{cov.suffix.lower()}")
        files.append("cover.jpg")
    files = ensure_video_cover(folder, files)
    key = f"{group}-{a.index:02d}"
    old = st["items"].get(key, {})
    rec = {**old, **item, "folder": f"{group}/{a.index:02d}",
           "作品类型": "视频", "status": "done", "files": files}
    rec.pop("error", None)
    st["items"][key] = rec
    save_state(batch, st)
    print(f"已导入 {key}：video01.mp4 + 封面，接着跑 finalize + validate")
    return 0

# ---------- setup / run（AI 一键执行，用户只登录） ----------
XHS_ZIP_URL = "https://codeload.github.com/JoeanAmier/XHS-Downloader/zip/refs/heads/master"

def pip_install(req_file):
    print(f"安装依赖：{req_file}")
    subprocess.run([sys.executable, "-m", "pip", "install", "-r", str(req_file)], check=True)

def cmd_setup(a):
    """AI 自己装好一切：本工具依赖 + XHS-Downloader 发动机及其依赖。幂等，已装跳过。"""
    here = Path(__file__).parent
    if not a.skip_pip:
        pip_install(here / "requirements.txt")
    dest = here / "tools" / "xhs-downloader"
    if (dest / "source" / "__init__.py").exists():
        print(f"XHS-Downloader 已在 {dest}，跳过下载")
    else:
        print("从官方 GitHub 下载 XHS-Downloader ...")
        req = urllib.request.Request(XHS_ZIP_URL, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=120) as r:
            data = r.read()
        dest.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                parts = Path(info.filename).parts
                if len(parts) < 2: continue
                target = dest.joinpath(*parts[1:])
                if info.is_dir():
                    target.mkdir(parents=True, exist_ok=True)
                else:
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(z.read(info.filename))
        if not (dest / "source" / "__init__.py").exists():
            sys.exit("下载解压后没找到 source 文件夹，安装失败")
        print(f"XHS-Downloader 已装到 {dest}")
    wdest = here / "tools" / "wanyi-watermark"
    if (wdest / "wanyi_watermark" / "xiaohongshu_processor.py").exists():
        print(f"wanyi-watermark 已在 {wdest}，跳过下载")
    else:
        print("从官方 GitHub 下载 wanyi-watermark 去水印工具 ...")
        req = urllib.request.Request(WANYI_ZIP_URL, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=120) as r:
            data = r.read()
        wdest.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                parts = Path(info.filename).parts
                if len(parts) < 2: continue
                target = wdest.joinpath(*parts[1:])
                if info.is_dir():
                    target.mkdir(parents=True, exist_ok=True)
                else:
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(z.read(info.filename))
        print(f"wanyi-watermark 已装到 {wdest}")
    if not a.skip_pip:
        subprocess.run([sys.executable, "-m", "pip", "install", "requests"], check=True)
    if not a.skip_pip and (dest / "requirements.txt").exists():
        pip_install(dest / "requirements.txt")
    print("ffmpeg 已检测到，视频封面可抽帧" if shutil.which("ffmpeg")
          else "提醒：没检测到 ffmpeg，视频封面靠提取发动机返回，拿不到的视频会进待补抓")
    print(f"setup 完成（xhs-life-material {VERSION}）：AI 可以直接跑 run 了")
    return 0

def cmd_run(a):
    """一条命令跑完整批：setup -> init -> extract -> finalize -> validate -> 输出文件夹+zip。"""
    print(f"xhs-life-material {VERSION}")
    if not a.skip_setup:
        cmd_setup(a)
    d = a.date or date.today().strftime("%Y%m%d")
    batch = Path(a.out) / d
    if not (batch / ".batch-state.json").exists():
        cmd_init(a)
    elif a.young or a.middle:
        st = load_state(batch)
        st["plan"] = {"青年组": a.young, "中年组": a.middle}
        save_state(batch, st)
    links = a.links or str(batch / "links.csv")
    a.batch = str(batch); a.links = links
    # 本批话题自动记进账本（执行 AI 忘了记也不漏），账本随成品包一起交付
    ledger_path = Path(a.ledger)
    try:
        rows = ledger_rows(ledger_path)
        known = {(r.get("话题") or "").strip() for r in rows}
        new_rows = []
        for it in parse_items(read_rows(links)):
            t = (it.get("话题") or "").strip()
            if t and t not in known:
                new_rows.append([d, it["分类"], t]); known.add(t)
        if new_rows:
            with ledger_path.open("a", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                if not rows: w.writerow(["日期", "分类", "话题"])
                w.writerows(new_rows)
            print(f"话题账本新增 {len(new_rows)} 条：{ledger_path}")
    except FileNotFoundError:
        pass
    cmd_extract(a)
    if ledger_path.exists():
        target = batch / "topics-ledger.csv"
        if ledger_path.resolve() != target.resolve():
            shutil.copyfile(ledger_path, target)
    a.no_zip = False
    cmd_finalize(a)
    rc = cmd_validate(a)
    print(f"成品文件夹：{batch.resolve()}")
    print(f"成品 zip：{(batch.parent / (d + '.zip')).resolve()}")
    return rc

def main():
    ap = argparse.ArgumentParser(description="小红书生活素材 Skill+CLI")
    ap.add_argument("--version", action="version", version=f"xhs-life-material {VERSION}")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("init"); p.add_argument("--date"); p.add_argument("--out", default=".")
    p.add_argument("--young", type=int); p.add_argument("--middle", type=int); p.set_defaults(fn=cmd_init)
    p = sub.add_parser("extract"); p.add_argument("--batch", required=True)
    p.add_argument("--links", required=True); p.add_argument("--mock", action="store_true")
    p.add_argument("--allow-video", action="store_true"); p.add_argument("--xhs-path")
    p.add_argument("--engine", choices=["auto", "toolpro", "xhs"], default="auto")
    p.set_defaults(fn=cmd_extract)
    p = sub.add_parser("finalize"); p.add_argument("--batch", required=True)
    p.add_argument("--no-zip", action="store_true"); p.set_defaults(fn=cmd_finalize)
    p = sub.add_parser("validate"); p.add_argument("--batch", required=True)
    p.add_argument("--ledger"); p.set_defaults(fn=cmd_validate)
    p = sub.add_parser("ledger"); p.add_argument("action", choices=["check", "add"])
    p.add_argument("--ledger", default="topics-ledger.csv"); p.add_argument("--topic", required=True)
    p.add_argument("--group", default="青年组"); p.add_argument("--date"); p.set_defaults(fn=cmd_ledger)
    p = sub.add_parser("import-video"); p.add_argument("--batch", required=True)
    p.add_argument("--links", required=True); p.add_argument("--group", required=True)
    p.add_argument("--index", type=int, required=True); p.add_argument("--file", required=True)
    p.add_argument("--cover"); p.set_defaults(fn=cmd_import_video)
    p = sub.add_parser("setup"); p.add_argument("--skip-pip", action="store_true")
    p.set_defaults(fn=cmd_setup)
    p = sub.add_parser("run"); p.add_argument("--date"); p.add_argument("--out", default=".")
    p.add_argument("--young", type=int); p.add_argument("--middle", type=int)
    p.add_argument("--links"); p.add_argument("--mock", action="store_true")
    p.add_argument("--allow-video", action="store_true"); p.add_argument("--xhs-path")
    p.add_argument("--engine", choices=["auto", "toolpro", "xhs"], default="auto")
    p.add_argument("--skip-setup", action="store_true"); p.add_argument("--skip-pip", action="store_true")
    p.add_argument("--ledger", default="topics-ledger.csv"); p.set_defaults(fn=cmd_run)
    a = ap.parse_args()
    return a.fn(a)

if __name__ == "__main__":
    sys.exit(main())
