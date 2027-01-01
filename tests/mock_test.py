#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模拟端到端测试：init -> extract --mock -> finalize -> validate + 账本去重 + 断点续跑。"""
import subprocess, sys, tempfile, zipfile
from pathlib import Path

KIT = Path(__file__).resolve().parent.parent
CLI = [sys.executable, str(KIT / "xhs_material.py")]

def run(*args, expect=0):
    r = subprocess.run(CLI + list(args), capture_output=True, text=True)
    print("$", " ".join(args)); print(r.stdout.strip())
    assert r.returncode == expect, f"exit {r.returncode} != {expect}\n{r.stderr}"
    return r.stdout

with tempfile.TemporaryDirectory() as td:
    td = Path(td)
    run("init", "--date", "20261226", "--out", str(td), "--young", "2", "--middle", "1")
    batch = td / "20261226"
    (batch / "links.csv").write_text(
        "分类,序号,真人性争议话题,场景词,链接,二创标题,二创文案\n"
        "青年组,1,跨年回老家陪爸妈，还是跟朋友出去玩？,跨年,https://www.xiaohongshu.com/explore/mock1?xsec_token=t,二创标题一,二创文案一 #生活\n"
        "青年组,2,工资到手先存起来，还是先犒劳自己？,工资,https://www.xiaohongshu.com/explore/mock2?xsec_token=t,二创标题二,二创文案二\n"
        "青年组,3,模拟失败话题,场景,https://www.xiaohongshu.com/explore/fail1,,\n"
        "中年组,1,退休金自己花，还是贴补儿女？,退休,https://www.xiaohongshu.com/explore/mock3?xsec_token=t,二创标题三,二创文案三\n",
        encoding="utf-8-sig")
    run("extract", "--batch", str(batch), "--links", str(batch / "links.csv"), "--mock")
    # 断点续跑：再跑一次，已完成应跳过
    out = run("extract", "--batch", str(batch), "--links", str(batch / "links.csv"), "--mock")
    assert out.count("跳过已完成") == 3, out
    run("finalize", "--batch", str(batch))
    # Excel 必须在日期总文件夹根目录内，与青年组/中年组并排
    xlsx = batch / "20261226-小红书养号素材.xlsx"
    assert xlsx.exists() and xlsx.parent == batch, xlsx
    assert (batch / "青年组" / "01").is_dir() and (batch / "中年组" / "01").is_dir()
    assert (batch / "青年组" / "01" / "02.jpg").exists() and not list(batch.rglob("*.webp")), "图片未全转JPG"
    assert (batch / "青年组" / "01" / "01.jpg").exists() and (batch / "青年组" / "01" / "01.MOV").exists(), "实况同名jpg+MOV配对缺失"
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    ws = wb["素材汇总"]
    print(f"Excel嵌图数量：{len(ws._images)}（3条完成 x 3张 = 9）")
    assert len(ws._images) == 9
    assert wb["待补抓"].max_row == 2, "待补抓应有1条失败"
    z = td / "20261226.zip"
    assert z.exists()
    names = zipfile.ZipFile(z).namelist()
    assert "20261226/20261226-小红书养号素材.xlsx" in names, names
    run("validate", "--batch", str(batch), "--ledger", str(td / "ledger.csv"))
    # 话题账本：一模一样拒绝，同主题换说法放行
    led = str(td / "ledger.csv")
    run("ledger", "add", "--ledger", led, "--group", "中年组", "--topic", "借钱给亲戚，要不要写借条？")
    run("ledger", "check", "--ledger", led, "--topic", "借钱给亲戚，要不要写借条？", expect=2)
    run("ledger", "check", "--ledger", led, "--topic", "亲戚开口借钱，不写借条敢借吗？", expect=0)
    # 换备选链接：同一序号链接变了必须清旧图重提，不许断点跳过
    links_text=(batch/"links.csv").read_text(encoding="utf-8-sig").replace("mock1?","mock1b?")
    (batch/"links.csv").write_text(links_text,encoding="utf-8-sig")
    out=run("extract","--batch",str(batch),"--links",str(batch/"links.csv"),"--mock")
    assert "链接已变更 青年组-01" in out, out
    assert out.count("跳过已完成")==2, out
    run("finalize","--batch",str(batch))
    run("validate","--batch",str(batch),"--ledger",str(td/"ledger.csv"))
    # run 整批：自动记账本、账本随包、版本号
    out=run("--version"); assert "2027.01.01.1" in out, out
    td2=td/"run-case"; td2.mkdir()
    (td2/"links.csv").write_text(
        "分类,序号,类型,真人性争议话题,场景词,链接,二创标题,二创文案\n"
        "青年组,1,图文,周末躺平还是出门？,周末,https://www.xiaohongshu.com/explore/mockA?xsec_token=t,标题A,文案A\n"
        "青年组,2,视频,下班先做饭还是先躺会儿？,下班,https://www.xiaohongshu.com/explore/mockV?xsec_token=t,标题V,文案V\n"
        "中年组,1,图文,老房子卖掉还是留着？,老房子,https://www.xiaohongshu.com/explore/mockB?xsec_token=t,标题B,文案B\n",
        encoding="utf-8-sig")
    out=run("run","--skip-setup","--mock","--date","20261227","--out",str(td2),
        "--young","2","--middle","1","--links",str(td2/"links.csv"),
        "--ledger",str(td2/"ledger.csv"))
    assert "其中视频完成 1 条" in out, out
    vdir=td2/"20261227"/"青年组"/"02"
    assert (vdir/"video01.mp4").exists() and (vdir/"cover.jpg").exists(), list(vdir.iterdir())
    led=(td2/"ledger.csv").read_text(encoding="utf-8-sig")
    assert "周末躺平还是出门？" in led and "老房子卖掉还是留着？" in led and "下班先做饭还是先躺会儿？" in led, led
    names=zipfile.ZipFile(td2/"20261227.zip").namelist()
    assert "20261227/topics-ledger.csv" in names, names
    # 插件兜底导入：蜗牛/猫抓下的 mp4 进批次
    dummy=td2/"plugin-download.mp4"; dummy.write_bytes(b"\x00\x00\x00\x18ftypmp42plugin")
    out=run("import-video","--batch",str(td2/"20261227"),"--links",str(td2/"links.csv"),
            "--group","青年组","--index","2","--file",str(dummy),
            "--cover",str(vdir/"cover.jpg"))
    assert "已导入 青年组-02" in out, out
    run("finalize","--batch",str(td2/"20261227"))
    run("validate","--batch",str(td2/"20261227"),"--ledger",str(td2/"ledger.csv"))
    print("\n全部模拟测试通过：结构/Excel位置/嵌图/待补抓/续跑/换备选重提/账本自动记账随包/视频mp4+封面/版本 OK")
