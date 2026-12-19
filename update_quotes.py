# -*- coding: utf-8 -*-
"""
物理AI产业链分析报告 —— “代表公司”Sheet 行情自动更新脚本
数据源：腾讯证券行情接口 qt.gtimg.cn（A股/港股/美股）
更新内容：收盘价、总市值 两列 + 副标题数据时间标注
特性：直接改写 xlsx 内部 XML，完整保留原格式/公式/条件格式/AIGC 标识
用法：python update_quotes.py
"""
import os
import re
import sys
import time
import zipfile
import urllib.request
from datetime import datetime

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(BASE, "物理AI产业链上下游分析报告.xlsx")
LOG = os.path.join(BASE, "update_quotes.log")
SHEET_XML = "xl/worksheets/sheet6.xml"  # “代表公司”

# (行号, 腾讯代码, 名称) —— 与“代表公司”Sheet 严格对应
A_SHARE = [
    (4,  "sh688836", "宇树科技-W"), (5,  "sh688017", "绿的谐波"),
    (6,  "sz002472", "双环传动"),   (7,  "sz002050", "三花智控"),
    (8,  "sh601689", "拓普集团"),   (9,  "sh601100", "恒立液压"),
    (10, "sh603667", "五洲新春"),   (11, "sh603009", "北特科技"),
    (12, "sz300124", "汇川技术"),   (13, "sh603728", "鸣志电器"),
    (14, "sz002979", "雷赛智能"),   (15, "sh688322", "奥比中光-W"),
    (16, "sh603662", "柯力传感"),   (17, "sh688507", "索辰科技"),
    (18, "sh688083", "中望软件"),   (19, "sh688787", "海天瑞声"),
    (20, "sh688256", "寒武纪"),     (21, "sh603893", "瑞芯微"),
    (22, "sh688777", "中控技术"),   (23, "sz300296", "利亚德"),
]
HK_SHARE = [
    (27, "r_hk09880", "优必选"),    (28, "r_hk02432", "越疆"),
    (29, "r_hk06600", "卧安机器人"),(30, "r_hk00068", "群核科技"),
    (31, "r_hk02590", "极智嘉-W"),  (32, "r_hk09868", "小鹏集团-W"),
    (33, "r_hk09660", "地平线机器人-W"),(34, "r_hk02525", "禾赛-W"),
    (35, "r_hk02498", "速腾聚创"),  (36, "r_hk03952", "来福谐波"),
    (37, "r_hk02692", "兆威机电"),  (38, "r_hk01211", "比亚迪股份"),
    (39, "r_hk06106", "仙工智能"),  (40, "r_hk03231", "优地机器人"),
]
US_SHARE = [
    (43, "usNVDA", "英伟达"),       (44, "usTSLA", "特斯拉"),
    (45, "usSYM",  "Symbotic"),     (46, "usSERV", "Serve Robotics"),
    (47, "usMBLY", "Mobileye"),     (48, "usOUST", "Ouster"),
    (49, "usAGLT", "Agility Robotics"),
]

# 收盘价/市值所在列：A股 E/F，港股 D/E，美股 D/E
GROUPS = [
    ("A股", A_SHARE, "E", "F"),
    ("港股", HK_SHARE, "D", "E"),
    ("美股", US_SHARE, "D", "E"),
]


def log(msg):
    line = "[%s] %s" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg)
    print(line)
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def fetch_quotes(codes):
    """批量拉取行情，返回 {code: fields[]}"""
    out = {}
    # 分批，避免 URL 过长
    for i in range(0, len(codes), 60):
        batch = codes[i:i + 60]
        url = "https://qt.gtimg.cn/q=" + ",".join(batch)
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        txt = urllib.request.urlopen(req, timeout=30).read().decode("gbk", "ignore")
        for m in re.finditer(r'v_(\w+)="([^"]*)"', txt):
            out[m.group(1)] = m.group(2).split("~")
    return out


def to_num(fields, idx):
    try:
        v = float(fields[idx])
        return v if v > 0 else None
    except (ValueError, IndexError, TypeError):
        return None


def set_numeric(xml, ref, value):
    """把单元格写成数值（去掉可能存在的文本类型标记）"""
    pat = re.compile(r'(<c r="' + ref + r'"[^>]*?)(?:/>|>.*?</c>)', re.S)

    def repl(m):
        attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1))
        return attrs + '><v>' + str(value) + '</v></c>'

    return pat.sub(repl, xml, count=1)


def set_text(xml, ref, text):
    """把单元格写成 inlineStr 文本"""
    text = (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
    pat = re.compile(r'(<c r="' + ref + r'"[^>]*?)(?:/>|>.*?</c>)', re.S)

    def repl(m):
        attrs = re.sub(r'\s+t="[^"]*"', "", m.group(1))
        return attrs + ' t="inlineStr"><is><t>' + text + '</t></is></c>'

    return pat.sub(repl, xml, count=1)


def fmt_data_time(raw):
    """把接口时间戳统一成 YYYY-MM-DD HH:MM"""
    if not raw:
        return ""
    digits = re.sub(r"\D", "", raw)
    if len(digits) >= 12:
        return "%s-%s-%s %s:%s" % (digits[0:4], digits[4:6], digits[6:8], digits[8:10], digits[10:12])
    return raw


def repack(new_sheet_xml):
    """用新 sheet6.xml 重建 xlsx；成功后替换原文件"""
    tmp = XLSX + ".updating.xlsx"
    with zipfile.ZipFile(XLSX, "r") as zin, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == SHEET_XML:
                data = new_sheet_xml.encode("utf-8")
            zout.writestr(item, data)
    # 目标文件被预览/Excel 锁定时重试
    last = None
    for _ in range(4):
        try:
            os.replace(tmp, XLSX)
            return True
        except OSError as e:
            last = e
            time.sleep(1.5)
    # 仍失败则保留带时间戳副本，绝不破坏原文件
    alt = XLSX.replace(".xlsx", "_%s.xlsx" % datetime.now().strftime("%Y%m%d_%H%M%S"))
    try:
        os.replace(tmp, alt)
        log("原文件被占用，已写入副本：%s" % os.path.basename(alt))
    except OSError:
        log("写入失败（原文件被占用）：%s" % last)
    return False


def main():
    if not os.path.exists(XLSX):
        log("错误：找不到 %s" % XLSX)
        return 1

    targets = []
    for _, rows, _, _ in GROUPS:
        targets.extend(rows)
    codes = [c for _, c, _ in targets]

    log("开始更新，共 %d 只标的" % len(codes))
    try:
        quotes = fetch_quotes(codes)
    except Exception as e:
        log("行情拉取失败：%s（本次不改动文件）" % e)
        return 1

    with zipfile.ZipFile(XLSX, "r") as z:
        xml = z.read(SHEET_XML).decode("utf-8")

    updated = 0
    missing = []
    data_time_raw = ""
    for label, rows, price_col, cap_col in GROUPS:
        for row, code, name in rows:
            f = quotes.get(code)
            if not f or len(f) < 46:
                missing.append(name)
                continue
            price = to_num(f, 3)      # 收盘价
            cap = to_num(f, 45)       # 总市值（亿元/亿港元/亿美元）
            if not data_time_raw and len(f) > 30:
                data_time_raw = f[30]
            if price is not None:
                xml = set_numeric(xml, "%s%d" % (price_col, row), round(price, 3))
            if cap is not None:
                xml = set_numeric(xml, "%s%d" % (cap_col, row), round(cap, 2))
            if price is not None and cap is not None:
                updated += 1

    # 更新副标题：数据时间 + 口径说明
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    dtime = fmt_data_time(data_time_raw)
    subtitle = ("数据更新 %s｜数据源：腾讯行情（行情时间 %s）｜涨红跌绿｜估值分档按PE(TTM)判定"
                % (now, dtime or "—"))
    xml = set_text(xml, "A2", subtitle)

    ok = repack(xml)
    log("更新完成：成功 %d/%d，缺失 %d；写入%s" % (
        updated, len(targets), len(missing), "成功" if ok else "未替换原文件"))
    if missing:
        log("未取到行情：%s" % "、".join(missing))
    return 0 if ok else 2


if __name__ == "__main__":
    sys.exit(main())
