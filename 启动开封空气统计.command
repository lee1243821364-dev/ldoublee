#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
长智镇空气质量统计报告（端口 8088）
================================================================
单文件 Python + 内置 ThreadingHTTPServer + 网页
数据范围：通许县 11 个乡镇，本站 = 通许长智镇（MN=853）
功能：
  1. 按日统计：11 乡镇 24 小时逐时 PM2.5 / PM10（底部均值行 + 每小时及日均后四名标红标注）
  2. 长智镇 24 小时逐时数据（横向两段 00:00~11:00 / 12:00~23:00，不标注倒数、不高亮）
  3. 支持「今日」「昨日」快捷切换，支持导出 11 乡镇小时统计 Excel 与长智镇 24 小时 Excel
================================================================
"""
import concurrent.futures
import datetime
import html as html_lib
import json
import os
import re
import socket
import subprocess
import time
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from socketserver import ThreadingMixIn
from urllib.parse import parse_qs, quote, urlparse

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None


class ThreadingHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


# ================= 基础配置 =================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HOURLY_CACHE_DIR = os.path.join(BASE_DIR, "小时数据缓存")
CHANGZHI_HOURLY_OUT_DIR = os.path.join(BASE_DIR, "长智镇小时数据")
DAILY_EXCEL_OUT_DIR = os.path.join(BASE_DIR, "按日统计Excel")

for _d in (HOURLY_CACHE_DIR, CHANGZHI_HOURLY_OUT_DIR, DAILY_EXCEL_OUT_DIR):
    os.makedirs(_d, exist_ok=True)

SOAP_URL = "http://211.142.110.42:9874/AirData.asmx"
SOAP_USER = "comleader"
SOAP_PASS = "11"
PREFERRED_PORT = int(os.environ.get("AIR_STATS_PORT", "8088"))
SELF_MN = "853"

# 通许县 11 个乡镇（固定顺序）
TONGXU_STATIONS = [
    {"mn": "849", "name": "通许竖岗镇",   "short": "竖岗镇",   "is_self": False},
    {"mn": "850", "name": "通许玉皇庙镇", "short": "玉皇庙镇", "is_self": False},
    {"mn": "851", "name": "通许四所楼镇", "short": "四所楼镇", "is_self": False},
    {"mn": "852", "name": "通许朱砂镇",   "short": "朱砂镇",   "is_self": False},
    {"mn": "853", "name": "通许长智镇",   "short": "长智镇",   "is_self": True},
    {"mn": "854", "name": "通许冯庄乡",   "short": "冯庄乡",   "is_self": False},
    {"mn": "855", "name": "通许孙营乡",   "short": "孙营乡",   "is_self": False},
    {"mn": "856", "name": "通许大岗李乡", "short": "大岗李乡", "is_self": False},
    {"mn": "857", "name": "通许邸阁乡",   "short": "邸阁乡",   "is_self": False},
    {"mn": "858", "name": "通许练城乡",   "short": "练城乡",   "is_self": False},
    {"mn": "859", "name": "通许厉庄乡",   "short": "厉庄乡",   "is_self": False},
]


# ================= 工具函数 =================
def to_pos_int(value):
    """0 / 空 / 非正数 一律视为无数据（返回 None）。"""
    if value is None or value == "":
        return None
    try:
        num = float(value)
        if num > 0:
            return int(round(num))
        return None
    except Exception:
        return None


def parse_soap_head(xml_text, result_tag):
    match = re.search(
        rf"<(?:\w+:)?{result_tag}[^>]*>(.*?)</(?:\w+:)?{result_tag}>",
        xml_text,
        flags=re.S,
    )
    if not match or not match.group(1).strip():
        return []
    raw = html_lib.unescape(match.group(1).strip())
    payload = json.loads(raw)
    if isinstance(payload, list):
        head = payload
    elif isinstance(payload, dict):
        head = payload.get("Head", [])
        if isinstance(head, str):
            head = json.loads(html_lib.unescape(head))
        if isinstance(head, dict):
            head = head.get("Head", [head])
    else:
        head = []
    if isinstance(head, str):
        head = json.loads(html_lib.unescape(head))
    return [r for r in head if isinstance(r, dict)] if isinstance(head, list) else []


# ================= SOAP 小时接口 =================
def fetch_hour_from_server(datetime_str):
    """WebGetPublishLatestData，timetype=hour，pointtype=all，timeout=30。"""
    soap_body = (
        '<v:Envelope xmlns:i="http://www.w3.org/2001/XMLSchema-instance" '
        'xmlns:d="http://www.w3.org/2001/XMLSchema" '
        'xmlns:c="http://schemas.xmlsoap.org/soap/encoding/" '
        'xmlns:v="http://schemas.xmlsoap.org/soap/envelope/">'
        '<v:Header><n0:AirSoapHeader xmlns:n0="http://www.comleader.com/">'
        f'<n0:UserName>{SOAP_USER}</n0:UserName><n0:Password>{SOAP_PASS}</n0:Password>'
        '</n0:AirSoapHeader></v:Header>'
        '<v:Body><WebGetPublishLatestData xmlns="http://www.comleader.com/" id="o0" c:root="1">'
        '<MN i:type="d:string"></MN>'
        f'<UserName i:type="d:string">{SOAP_USER}</UserName>'
        f'<Password i:type="d:string">{SOAP_PASS}</Password>'
        '<pointtype i:type="d:string">all</pointtype>'
        '<timetype i:type="d:string">hour</timetype>'
        f'<datetime i:type="d:string">{datetime_str}</datetime>'
        '</WebGetPublishLatestData></v:Body></v:Envelope>'
    )
    req = urllib.request.Request(
        SOAP_URL,
        data=soap_body.encode("utf-8"),
        headers={
            "User-Agent": "kSOAP/2.0",
            "SOAPAction": "http://www.comleader.com/WebGetPublishLatestData",
            "Content-Type": "text/xml; charset=utf-8",
        },
        method="POST",
    )
    for attempt in range(2):
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                xml_text = resp.read().decode("utf-8", errors="replace")
            records = parse_soap_head(xml_text, "WebGetPublishLatestDataResult")
            if records:
                return records
        except Exception as e:
            print(f"  [小时接口] {datetime_str} 第{attempt+1}次异常: {e}", flush=True)
        if attempt == 0:
            time.sleep(0.5)
    return []


# ================= 小时本地缓存 =================
def hourly_cache_path(date_str):
    return os.path.join(HOURLY_CACHE_DIR, f"{date_str}.json")


def load_hourly_cache(date_str):
    p = hourly_cache_path(date_str)
    if not os.path.exists(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def save_hourly_cache(date_str, data):
    p = hourly_cache_path(date_str)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


def fetch_24h_tongxu(date_str, force=False):
    """拉取通许 11 乡镇全天 24 小时逐时 PM2.5 / PM10（3 并发）。"""
    if not force:
        cached = load_hourly_cache(date_str)
        if cached and cached.get("date") == date_str:
            return cached, True

    print(f">>> 开始拉取 {date_str} 24小时逐时数据（3 并发）...", flush=True)
    target_mns = {s["mn"] for s in TONGXU_STATIONS}
    hourly = {s["mn"]: {"pm25": [None] * 24, "pm10": [None] * 24} for s in TONGXU_STATIONS}

    def task(hour):
        recs = fetch_hour_from_server(f"{date_str} {hour:02d}:00:00")
        found = {}
        for r in recs:
            mn = str(r.get("MN", "")).strip()
            if mn in target_mns:
                found[mn] = (to_pos_int(r.get("PM25_1H")), to_pos_int(r.get("PM10_1H")))
        return hour, found

    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as executor:
        futures = [executor.submit(task, h) for h in range(24)]
        for fut in concurrent.futures.as_completed(futures):
            h, found = fut.result()
            for mn, (p25, p10) in found.items():
                hourly[mn]["pm25"][h] = p25
                hourly[mn]["pm10"][h] = p10

    payload = {
        "date": date_str,
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "hourly": hourly,
    }
    has_any = any(
        v is not None
        for st in hourly.values()
        for v in (st["pm25"] + st["pm10"])
    )
    if has_any:
        save_hourly_cache(date_str, payload)
    print(f">>> 完成 {date_str} 24小时拉取。", flush=True)
    return payload, False


# ================= 按日统计组装 & Excel 导出 =================
def calc_worst_n_ranks(value_map, top_n=4):
    """按数值从高到低计算倒数前 N 名（1=倒数第1，即最高值）。None 不参与。"""
    valid = [(k, v) for k, v in value_map.items() if v is not None]
    valid.sort(key=lambda x: x[1], reverse=True)
    ranks = {}
    prev_val = None
    prev_rank = 0
    for idx, (k, v) in enumerate(valid, start=1):
        if prev_val is not None and abs(v - prev_val) < 1e-9:
            r = prev_rank
        else:
            r = idx
            prev_rank = idx
            prev_val = v
        if r <= top_n:
            ranks[k] = r
        else:
            break
    return ranks


def build_daily_response(date_str, force=False):
    payload, from_cache = fetch_24h_tongxu(date_str, force=force)
    hourly = payload["hourly"]
    rows = []
    for idx, st in enumerate(TONGXU_STATIONS, start=1):
        mn = st["mn"]
        p25 = hourly.get(mn, {}).get("pm25", [None] * 24)
        p10 = hourly.get(mn, {}).get("pm10", [None] * 24)
        valid25 = [v for v in p25 if v is not None]
        valid10 = [v for v in p10 if v is not None]
        avg25 = round(sum(valid25) / len(valid25), 1) if valid25 else None
        avg10 = round(sum(valid10) / len(valid10), 1) if valid10 else None
        rows.append({
            "idx": idx,
            "mn": mn,
            "name": st["name"],
            "short": st["short"],
            "is_self": st["is_self"],
            "pm25": p25,
            "pm10": p10,
            "avg_pm25": avg25,
            "avg_pm10": avg10,
            "valid_hours": max(len(valid25), len(valid10)),
            "worst_pm25": [None] * 24,
            "worst_pm10": [None] * 24,
            "worst_avg_pm25": None,
            "worst_avg_pm10": None,
        })

    avg_hourly_25 = []
    avg_hourly_10 = []
    for h in range(24):
        vals25 = [r["pm25"][h] for r in rows if r["pm25"][h] is not None]
        vals10 = [r["pm10"][h] for r in rows if r["pm10"][h] is not None]
        avg_hourly_25.append(round(sum(vals25) / len(vals25), 1) if vals25 else None)
        avg_hourly_10.append(round(sum(vals10) / len(vals10), 1) if vals10 else None)

        w25 = calc_worst_n_ranks({r["mn"]: r["pm25"][h] for r in rows}, 4)
        w10 = calc_worst_n_ranks({r["mn"]: r["pm10"][h] for r in rows}, 4)
        for r in rows:
            r["worst_pm25"][h] = w25.get(r["mn"])
            r["worst_pm10"][h] = w10.get(r["mn"])

    valid_daily_25 = [r["avg_pm25"] for r in rows if r["avg_pm25"] is not None]
    valid_daily_10 = [r["avg_pm10"] for r in rows if r["avg_pm10"] is not None]
    overall_avg_25 = round(sum(valid_daily_25) / len(valid_daily_25), 1) if valid_daily_25 else None
    overall_avg_10 = round(sum(valid_daily_10) / len(valid_daily_10), 1) if valid_daily_10 else None

    w_daily_25 = calc_worst_n_ranks({r["mn"]: r["avg_pm25"] for r in rows}, 4)
    w_daily_10 = calc_worst_n_ranks({r["mn"]: r["avg_pm10"] for r in rows}, 4)
    for r in rows:
        r["worst_avg_pm25"] = w_daily_25.get(r["mn"])
        r["worst_avg_pm10"] = w_daily_10.get(r["mn"])

    cz_p25 = hourly.get(SELF_MN, {}).get("pm25", [None] * 24)
    cz_p10 = hourly.get(SELF_MN, {}).get("pm10", [None] * 24)
    changzhi_segments = {
        "seg1": [{"hour": f"{h:02d}:00", "pm25": cz_p25[h], "pm10": cz_p10[h]} for h in range(0, 12)],
        "seg2": [{"hour": f"{h:02d}:00", "pm25": cz_p25[h], "pm10": cz_p10[h]} for h in range(12, 24)],
    }
    return {
        "date": date_str,
        "from_cache": from_cache,
        "updated_at": payload.get("updated_at", ""),
        "rows": rows,
        "avg_row": {
            "pm25": avg_hourly_25,
            "pm10": avg_hourly_10,
            "avg_pm25": overall_avg_25,
            "avg_pm10": overall_avg_10,
        },
        "changzhi": changzhi_segments,
    }


def export_daily_11towns_excel(date_str):
    """导出通许县 11 乡镇逐时 PM2.5 / PM10 统计 Excel（含均值行与后四名标红），保存到本地目录。"""
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    data = build_daily_response(date_str, force=False)
    dt = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()

    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")

    hdr_fill = PatternFill("solid", fgColor="1F3A5F")
    hdr_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
    self_fill = PatternFill("solid", fgColor="FFF3CD")
    self_font = Font(name="Microsoft YaHei", bold=True, color="8A4B00", size=10)
    worst_fill = PatternFill("solid", fgColor="FDE8E8")
    worst_font = Font(name="Microsoft YaHei", bold=True, color="B91C1C", size=10)
    avg_fill = PatternFill("solid", fgColor="E8EEF5")
    avg_font = Font(name="Microsoft YaHei", bold=True, color="1B365D", size=10)
    norm_font = Font(name="Microsoft YaHei", size=10)

    specs = [
        ("PM2.5逐时统计", "PM2.5", "pm25", "avg_pm25", "worst_pm25", "worst_avg_pm25"),
        ("PM10逐时统计", "PM10", "pm10", "avg_pm10", "worst_pm10", "worst_avg_pm10"),
    ]
    for s_idx, (sheet_name, label, key, avg_key, w_key, w_avg_key) in enumerate(specs):
        ws = wb.active if s_idx == 0 else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name

        ncols = 27
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        t = ws.cell(row=1, column=1, value=f"通许县11乡镇 {dt.year}年{dt.month}月{dt.day}日 {label} 逐时统计（μg/m³）")
        t.font = Font(name="Microsoft YaHei", bold=True, size=14)
        t.alignment = center
        ws.row_dimensions[1].height = 28

        headers = ["序号", "乡镇"] + [f"{h:02d}时" for h in range(24)] + ["日均"]
        for ci, h in enumerate(headers, start=1):
            c = ws.cell(row=2, column=ci, value=h)
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = center
            c.border = border
        ws.row_dimensions[2].height = 22

        for ri, row in enumerate(data["rows"], start=3):
            ws.row_dimensions[ri].height = 21
            c_idx = ws.cell(row=ri, column=1, value=row["idx"])
            c_name = ws.cell(row=ri, column=2, value=row["short"])
            for c, al in ((c_idx, center), (c_name, left)):
                c.alignment = al
                c.border = border
                c.font = self_font if row["is_self"] else norm_font
                if row["is_self"]:
                    c.fill = self_fill

            for h in range(24):
                val = row[key][h]
                wr = row[w_key][h]
                cell = ws.cell(row=ri, column=3 + h)
                cell.alignment = center
                cell.border = border
                if val is None:
                    cell.value = ""
                    cell.font = self_font if row["is_self"] else norm_font
                    if row["is_self"]:
                        cell.fill = self_fill
                elif wr is not None:
                    cell.value = f"{val}(倒{wr})"
                    cell.font = worst_font
                    cell.fill = worst_fill
                else:
                    cell.value = val
                    cell.font = self_font if row["is_self"] else norm_font
                    if row["is_self"]:
                        cell.fill = self_fill

            avg_val = row[avg_key]
            w_avg = row[w_avg_key]
            c_avg = ws.cell(row=ri, column=27)
            c_avg.alignment = center
            c_avg.border = border
            if avg_val is None:
                c_avg.value = ""
                c_avg.font = self_font if row["is_self"] else norm_font
                if row["is_self"]:
                    c_avg.fill = self_fill
            elif w_avg is not None:
                c_avg.value = f"{avg_val}(倒{w_avg})"
                c_avg.font = worst_font
                c_avg.fill = worst_fill
            else:
                c_avg.value = avg_val
                c_avg.font = self_font if row["is_self"] else norm_font
                if row["is_self"]:
                    c_avg.fill = self_fill

        avg_r = 3 + len(data["rows"])
        ws.row_dimensions[avg_r].height = 22
        ws.cell(row=avg_r, column=1, value="-")
        ws.cell(row=avg_r, column=2, value="均值")
        for h in range(24):
            v = data["avg_row"][key][h]
            ws.cell(row=avg_r, column=3 + h, value=v if v is not None else "")
        ov = data["avg_row"][avg_key]
        ws.cell(row=avg_r, column=27, value=ov if ov is not None else "")
        for ci in range(1, ncols + 1):
            c = ws.cell(row=avg_r, column=ci)
            c.font = avg_font
            c.fill = avg_fill
            c.alignment = left if ci == 2 else center
            c.border = border

        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 11
        for ci in range(3, 27):
            ws.column_dimensions[get_column_letter(ci)].width = 9.5
        ws.column_dimensions[get_column_letter(27)].width = 11
        ws.freeze_panes = "C3"

    filename = f"通许县11乡镇_{dt.year}年{dt.month}月{dt.day}日小时统计.xlsx"
    out_path = os.path.join(DAILY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)
    return out_path, filename


def export_changzhi_24h_excel(date_str):
    """生成长智镇 24 小时 Excel（横向两段 00:00~11:00 / 12:00~23:00，不标注倒数、不高亮），直接保存到本地目录。"""
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    payload, _ = fetch_24h_tongxu(date_str, force=False)
    cz = payload["hourly"].get(SELF_MN, {"pm25": [None] * 24, "pm10": [None] * 24})
    p25 = cz["pm25"]
    p10 = cz["pm10"]

    dt = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{dt.month}月{dt.day}日24小时数据"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    seg_fill = PatternFill("solid", fgColor="E8EEF5")
    hdr_fill = PatternFill("solid", fgColor="F2F4F8")

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = f"长智镇 {dt.year}年{dt.month}月{dt.day}日 24小时空气质量数据"
    c.font = Font(name="Microsoft YaHei", bold=True, size=14)
    c.alignment = center
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:C2")
    ws.merge_cells("D2:F2")
    for cell_ref, label in (("A2", "00:00 ~ 11:00"), ("D2", "12:00 ~ 23:00")):
        cell = ws[cell_ref]
        cell.value = label
        cell.font = Font(name="Microsoft YaHei", bold=True, size=11)
        cell.alignment = center
        cell.fill = seg_fill
    ws.row_dimensions[2].height = 22

    headers = ["时段", "PM2.5", "PM10", "时段", "PM2.5", "PM10"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        cell.font = Font(name="Microsoft YaHei", bold=True, size=10)
        cell.alignment = center
        cell.fill = hdr_fill
    ws.row_dimensions[3].height = 22

    for i in range(12):
        r = 4 + i
        ws.row_dimensions[r].height = 20
        h1 = i
        h2 = i + 12
        vals = [
            f"{h1:02d}:00",
            p25[h1] if p25[h1] is not None else "",
            p10[h1] if p10[h1] is not None else "",
            f"{h2:02d}:00",
            p25[h2] if p25[h2] is not None else "",
            p10[h2] if p10[h2] is not None else "",
        ]
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.font = Font(name="Microsoft YaHei", size=10)
            cell.alignment = center

    for r in range(2, 16):
        for col_idx in range(1, 7):
            ws.cell(row=r, column=col_idx).border = border

    for col_idx, width in enumerate([12, 11, 11, 12, 11, 11], start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    filename = f"长智镇{dt.year}年{dt.month}月{dt.day}日24小时数据.xlsx"
    out_path = os.path.join(CHANGZHI_HOURLY_OUT_DIR, filename)
    wb.save(out_path)
    return out_path, filename


# ================= 前端 HTML =================
PAGE_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>长智镇空气质量统计报告</title>
<style>
:root{
  --primary:#1d4ed8;
  --primary-dark:#1e3a8a;
  --navy:#0f2942;
  --bg:#f1f5f9;
  --card:#ffffff;
  --border:#e2e8f0;
  --text:#0f172a;
  --muted:#64748b;
  --self-bg:#fef9c3;
  --self-text:#854d0e;
  --good:#15803d;
  --bad:#be123c;
  --radius:14px;
}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","SF Pro Text","Microsoft YaHei",sans-serif;background:var(--bg);color:var(--text);font-size:13px;line-height:1.5}
header{background:linear-gradient(135deg,#0f2942 0%,#1d4b7a 58%,#2563eb 100%);color:#fff;padding:18px 24px;box-shadow:0 4px 18px rgba(15,41,66,.16)}
header h1{margin:0;font-size:20px;font-weight:700;letter-spacing:.4px;display:flex;align-items:center;gap:10px}
header h1::before{content:"";display:inline-block;width:6px;height:20px;border-radius:3px;background:#38bdf8}
.container{max-width:1480px;margin:0 auto;padding:20px 20px 44px}
.toolbar{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:14px 18px;margin-bottom:18px;display:flex;flex-wrap:wrap;align-items:center;gap:10px;box-shadow:0 2px 10px rgba(15,23,42,.04)}
.toolbar label{font-weight:600;color:#334155;font-size:13px}
.toolbar input[type=date]{border:1px solid #cbd5e1;border-radius:8px;padding:7px 11px;font-size:13px;background:#f8fafc;color:var(--text);transition:border-color .15s,box-shadow .15s}
.toolbar input[type=date]:focus{outline:none;border-color:var(--primary);background:#fff;box-shadow:0 0 0 3px rgba(37,99,235,.14)}
.btn{border:none;border-radius:8px;padding:8px 15px;font-size:13px;font-weight:600;cursor:pointer;background:linear-gradient(135deg,#1e40af,#2563eb);color:#fff;box-shadow:0 1px 3px rgba(37,99,235,.25);transition:transform .12s,box-shadow .15s,opacity .15s}
.btn:hover{box-shadow:0 4px 10px rgba(37,99,235,.28);transform:translateY(-1px)}
.btn:active{transform:translateY(0)}
.btn:disabled{opacity:.55;cursor:not-allowed;transform:none;box-shadow:none}
.btn.sec{background:#f8fafc;color:#1e3a8a;border:1px solid #cbd5e1;box-shadow:none}
.btn.sec:hover{background:#eff6ff;border-color:#93c5fd;box-shadow:none}
.btn.green{background:linear-gradient(135deg,#0f766e,#10b981);box-shadow:0 1px 3px rgba(16,185,129,.25)}
.btn.green:hover{box-shadow:0 4px 10px rgba(16,185,129,.3)}
.status-bar{width:100%;font-size:12.5px;color:var(--muted);padding-top:2px;min-height:18px}
.status-bar.ok{color:var(--good);font-weight:600}
.status-bar.err{color:var(--bad);font-weight:600}
.card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:18px;margin-bottom:18px;box-shadow:0 2px 10px rgba(15,23,42,.04)}
.card h2{margin:0 0 14px;font-size:15.5px;font-weight:700;color:var(--navy);display:flex;align-items:center;gap:8px}
.card h2::before{content:"";width:4px;height:15px;border-radius:2px;background:var(--primary)}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--border);border-radius:10px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:12.5px;font-variant-numeric:tabular-nums}
th,td{border-right:1px solid #e2e8f0;border-bottom:1px solid #e2e8f0;padding:7px 8px;text-align:center;white-space:nowrap}
th:last-child,td:last-child{border-right:none}
tbody tr:last-child td{border-bottom:none}
th{background:#f1f5f9;color:#1e293b;font-weight:600;position:sticky;top:0;z-index:2}
td.left,th.left{text-align:left;padding-left:10px}
.hourly-table th:nth-child(1),.hourly-table td:nth-child(1){position:sticky;left:0;z-index:3;min-width:44px;background:#fff}
.hourly-table th:nth-child(2),.hourly-table td:nth-child(2){position:sticky;left:44px;z-index:3;min-width:98px;background:#fff;box-shadow:2px 0 6px rgba(15,23,42,.06)}
.hourly-table thead th:nth-child(1),.hourly-table thead th:nth-child(2){z-index:5;background:#f1f5f9}
tbody tr:nth-child(even) td{background:#fafcff}
tbody tr:hover td{background:#eff6ff}
tr.self-row td{background:var(--self-bg)!important;color:var(--self-text);font-weight:700}
tr.avg-row td{background:#e2e8f0!important;color:#0f2942;font-weight:700}
td.worst-cell,tr.self-row td.worst-cell{background:#fff1f2!important;color:#be123c!important;font-weight:700}
.worst-rank{display:inline-block;font-size:10px;font-weight:700;color:#be123c;background:#ffe4e6;border:1px solid #fecdd3;border-radius:4px;padding:0 4px;margin-left:3px;line-height:1.4}
.tag-self{display:inline-block;background:linear-gradient(135deg,#d97706,#f59e0b);color:#fff;font-size:10px;font-weight:600;padding:1px 6px;border-radius:999px;margin-left:5px;vertical-align:middle}
.cz-table{max-width:780px}
.cz-table th.seg{background:#e0ecff;color:#1e3a8a;font-size:12.5px}
.empty{text-align:center;color:var(--muted);padding:32px 0}
@media (max-width:768px){
  header{padding:14px 16px}
  header h1{font-size:17px}
  .container{padding:12px 10px 32px}
  .toolbar{padding:12px;gap:8px}
  .btn,.toolbar input[type=date]{min-height:38px;font-size:13px;padding:7px 12px}
  .card{padding:12px;border-radius:12px}
  .card h2{font-size:14.5px;margin-bottom:10px}
  th,td{padding:6px 6px;font-size:12px}
}
</style>
</head>
<body>
<header>
  <h1>长智镇空气质量统计报告</h1>
</header>

<div class="container">
  <div class="toolbar">
    <button class="btn sec" onclick="selectQuickDate(0)">今日</button>
    <button class="btn sec" onclick="selectQuickDate(-1)">昨日</button>
    <label for="daily-date">选择日期：</label>
    <input type="date" id="daily-date">
    <button class="btn" id="btn-daily-load" onclick="loadDaily(false)">查询</button>
    <button class="btn sec" id="btn-daily-force" onclick="loadDaily(true)">强制重拉</button>
    <button class="btn green" id="btn-daily-excel" onclick="exportDailyExcel()">导出小时统计Excel</button>
    <button class="btn green" id="btn-cz-excel" onclick="exportChangzhiExcel()">生成长智镇24小时Excel</button>
    <div class="status-bar" id="daily-status"></div>
  </div>

  <div class="card">
    <h2>长智镇 24 小时逐时数据</h2>
    <div class="table-wrap" id="cz-hourly-wrap"><div class="empty">暂无数据</div></div>
  </div>

  <div class="card">
    <h2>通许县 11 乡镇逐时 PM2.5</h2>
    <div class="table-wrap" id="tx-pm25-wrap"><div class="empty">暂无数据</div></div>
  </div>

  <div class="card">
    <h2>通许县 11 乡镇逐时 PM10</h2>
    <div class="table-wrap" id="tx-pm10-wrap"><div class="empty">暂无数据</div></div>
  </div>
</div>

<script>
const $ = id => document.getElementById(id);
function fmtVal(v){ return (v===null || v===undefined || v==='') ? '' : v; }

function formatDateOffset(offsetDays){
  const d = new Date();
  d.setDate(d.getDate() + offsetDays);
  const y = d.getFullYear(), m = String(d.getMonth()+1).padStart(2,'0'), dd = String(d.getDate()).padStart(2,'0');
  return `${y}-${m}-${dd}`;
}

function initDailyDate(){
  $('daily-date').value = formatDateOffset(-1);
}

function selectQuickDate(offsetDays){
  $('daily-date').value = formatDateOffset(offsetDays);
  loadDaily(false);
}

function setDailyStatus(msg, cls=''){
  const el = $('daily-status');
  el.textContent = msg;
  el.className = 'status-bar' + (cls ? ' '+cls : '');
}

function loadDaily(force){
  const dateStr = $('daily-date').value;
  if(!dateStr){ setDailyStatus('请先选择日期', 'err'); return; }
  $('btn-daily-load').disabled = true;
  $('btn-daily-force').disabled = true;
  setDailyStatus(force ? `正在联网重拉 ${dateStr} 24小时数据...` : `正在加载 ${dateStr} 24小时数据...`);
  fetch(`/api/daily?date=${encodeURIComponent(dateStr)}&force=${force?1:0}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setDailyStatus('加载失败：'+d.error, 'err'); return; }
      setDailyStatus(`${d.date} 加载完成（${d.from_cache ? '本机缓存' : '联网拉取'}）`, 'ok');
      renderChangzhiHourly(d);
      renderTongxuHourly('tx-pm25-wrap', d.rows, d.avg_row, 'pm25', 'avg_pm25', 'worst_pm25', 'worst_avg_pm25');
      renderTongxuHourly('tx-pm10-wrap', d.rows, d.avg_row, 'pm10', 'avg_pm10', 'worst_pm10', 'worst_avg_pm10');
    })
    .catch(e=> setDailyStatus('请求异常：'+e, 'err'))
    .finally(()=>{
      $('btn-daily-load').disabled = false;
      $('btn-daily-force').disabled = false;
    });
}

function renderChangzhiHourly(d){
  const s1 = d.changzhi.seg1, s2 = d.changzhi.seg2;
  let html = '<table class="cz-table"><thead>';
  html += '<tr><th class="seg" colspan="3">00:00 ~ 11:00</th><th class="seg" colspan="3">12:00 ~ 23:00</th></tr>';
  html += '<tr><th>时段</th><th>PM2.5</th><th>PM10</th><th>时段</th><th>PM2.5</th><th>PM10</th></tr>';
  html += '</thead><tbody>';
  for(let i=0;i<12;i++){
    html += `<tr>
      <td>${s1[i].hour}</td><td>${fmtVal(s1[i].pm25)}</td><td>${fmtVal(s1[i].pm10)}</td>
      <td>${s2[i].hour}</td><td>${fmtVal(s2[i].pm25)}</td><td>${fmtVal(s2[i].pm10)}</td>
    </tr>`;
  }
  html += '</tbody></table>';
  $('cz-hourly-wrap').innerHTML = html;
}

function renderTongxuHourly(elId, rows, avgRow, key, avgKey, worstKey, worstAvgKey){
  let html = '<table class="hourly-table"><thead><tr><th>序号</th><th class="left">乡镇</th>';
  for(let h=0;h<24;h++) html += `<th>${String(h).padStart(2,'0')}时</th>`;
  html += '<th>日均</th></tr></thead><tbody>';
  rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    const badge = r.is_self ? '<span class="tag-self">本站</span>' : '';
    html += `<tr${cls}><td>${r.idx}</td><td class="left">${r.short}${badge}</td>`;
    r[key].forEach((v, h)=>{
      const wr = r[worstKey] ? r[worstKey][h] : null;
      if(v !== null && v !== undefined && wr){
        html += `<td class="worst-cell">${v}<span class="worst-rank">倒${wr}</span></td>`;
      }else{
        html += `<td>${fmtVal(v)}</td>`;
      }
    });
    const avgVal = r[avgKey];
    const wAvg = r[worstAvgKey];
    if(avgVal !== null && avgVal !== undefined && wAvg){
      html += `<td class="worst-cell">${avgVal}<span class="worst-rank">倒${wAvg}</span></td></tr>`;
    }else{
      html += `<td><strong>${fmtVal(avgVal)}</strong></td></tr>`;
    }
  });
  if(avgRow){
    html += '<tr class="avg-row"><td>-</td><td class="left">均值</td>';
    avgRow[key].forEach(v=>{ html += `<td>${fmtVal(v)}</td>`; });
    html += `<td>${fmtVal(avgRow[avgKey])}</td></tr>`;
  }
  html += '</tbody></table>';
  $(elId).innerHTML = html;
}

function triggerDownload(url, filename){
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(()=>a.remove(), 500);
}

function showDownloadStatus(url, filename){
  const el = $('daily-status');
  el.className = 'status-bar ok';
  el.innerHTML = `已生成文件！<a href="${url}" download="${filename}" style="margin-left:8px;color:#1d4ed8;text-decoration:underline;font-weight:700">点击下载：${filename}</a>`;
}

function exportDailyExcel(){
  const dateStr = $('daily-date').value;
  if(!dateStr){ setDailyStatus('请先选择日期', 'err'); return; }
  $('btn-daily-excel').disabled = true;
  setDailyStatus(`正在生成 ${dateStr} 11乡镇小时统计 Excel...`);
  fetch(`/api/export_daily_excel?date=${encodeURIComponent(dateStr)}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setDailyStatus('导出失败：'+d.error, 'err'); return; }
      const dlUrl = `/api/download_daily_excel?date=${encodeURIComponent(dateStr)}`;
      showDownloadStatus(dlUrl, d.filename);
      triggerDownload(dlUrl, d.filename);
    })
    .catch(e=> setDailyStatus('导出异常：'+e, 'err'))
    .finally(()=>{ $('btn-daily-excel').disabled = false; });
}

function exportChangzhiExcel(){
  const dateStr = $('daily-date').value;
  if(!dateStr){ setDailyStatus('请先选择日期', 'err'); return; }
  $('btn-cz-excel').disabled = true;
  setDailyStatus(`正在生成长智镇 ${dateStr} 24小时 Excel...`);
  fetch(`/api/export_changzhi_hourly?date=${encodeURIComponent(dateStr)}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setDailyStatus('生成失败：'+d.error, 'err'); return; }
      const dlUrl = `/api/download_changzhi_hourly?date=${encodeURIComponent(dateStr)}`;
      showDownloadStatus(dlUrl, d.filename);
      triggerDownload(dlUrl, d.filename);
    })
    .catch(e=> setDailyStatus('生成异常：'+e, 'err'))
    .finally(()=>{ $('btn-cz-excel').disabled = false; });
}

initDailyDate();
</script>
</body>
</html>
"""


# ================= HTTP 处理 =================
class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send(self, body, ctype="text/html; charset=utf-8", status=200, headers=None):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        if headers:
            for k, v in headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _send_xlsx_file(self, filepath, filename):
        with open(filepath, "rb") as f:
            content = f.read()
        fn_enc = quote(filename)
        self._send(
            content,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename=\"{fn_enc}\"; filename*=UTF-8''{fn_enc}"},
        )

    def _send_json(self, obj, status=200):
        self._send(json.dumps(obj, ensure_ascii=False), "application/json; charset=utf-8", status=status)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            self._send(PAGE_HTML)
            return

        if path == "/api/whoami":
            self._send_json({"service": "changzhi_daily"})
            return

        if path == "/api/daily":
            date_str = qs.get("date", [""])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send_json({"error": "日期格式错误，应为 YYYY-MM-DD"}, 400)
                return
            force = qs.get("force", ["0"])[0] in ("1", "true", "True")
            try:
                self._send_json(build_daily_response(date_str, force=force))
            except Exception as e:
                self._send_json({"error": str(e)}, 500)
            return

        if path == "/api/export_changzhi_hourly":
            self._handle_export_changzhi(qs)
            return

        if path == "/api/export_daily_excel":
            self._handle_export_daily(qs)
            return

        if path == "/api/download_daily_excel":
            date_str = qs.get("date", [""])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_daily_11towns_excel(date_str)
                self._send_xlsx_file(out_path, filename)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        if path == "/api/download_changzhi_hourly":
            date_str = qs.get("date", [""])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_changzhi_24h_excel(date_str)
                self._send_xlsx_file(out_path, filename)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/api/export_changzhi_hourly":
            self._handle_export_changzhi(qs)
            return

        if path == "/api/export_daily_excel":
            self._handle_export_daily(qs)
            return

        if path == "/api/download_daily_excel":
            date_str = qs.get("date", [""])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_daily_11towns_excel(date_str)
                self._send_xlsx_file(out_path, filename)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        if path == "/api/download_changzhi_hourly":
            date_str = qs.get("date", [""])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_changzhi_24h_excel(date_str)
                self._send_xlsx_file(out_path, filename)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)

    def _handle_export_changzhi(self, qs):
        date_str = qs.get("date", [""])[0].strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
            self._send_json({"error": "日期格式错误，应为 YYYY-MM-DD"}, 400)
            return
        try:
            out_path, filename = export_changzhi_24h_excel(date_str)
            self._send_json({"ok": True, "path": out_path, "filename": filename, "dir": CHANGZHI_HOURLY_OUT_DIR})
        except Exception as e:
            self._send_json({"error": str(e)}, 500)

    def _handle_export_daily(self, qs):
        date_str = qs.get("date", [""])[0].strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
            self._send_json({"error": "日期格式错误，应为 YYYY-MM-DD"}, 400)
            return
        try:
            out_path, filename = export_daily_11towns_excel(date_str)
            self._send_json({"ok": True, "path": out_path, "filename": filename, "dir": DAILY_EXCEL_OUT_DIR})
        except Exception as e:
            self._send_json({"error": str(e)}, 500)


# ================= 启动入口 =================
def _is_own_service(port):
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/whoami", timeout=1) as resp:
            info = json.loads(resp.read().decode("utf-8", errors="replace"))
            return info.get("service") == "changzhi_daily"
    except Exception:
        return False


def find_free_port(preferred):
    for p in (preferred, preferred + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("0.0.0.0", p))
                return p
            except OSError:
                continue
    return 0


def get_lan_ip():
    try:
        for iface in ("en0", "en1"):
            out = subprocess.check_output(["ipconfig", "getifaddr", iface], stderr=subprocess.DEVNULL).decode().strip()
            if out and not out.startswith("169.254"):
                return out
    except Exception:
        pass
    return None


def main():
    if openpyxl is None:
        print("【警告】未检测到 openpyxl，Excel 导出功能将不可用。")
        print("请运行：/Library/Frameworks/Python.framework/Versions/3.15/bin/python3 -m pip install --user openpyxl")

    for p in (PREFERRED_PORT, PREFERRED_PORT + 1):
        if _is_own_service(p):
            url = f"http://127.0.0.1:{p}/"
            print(f"长智镇空气质量统计服务已在运行，直接打开：{url}")
            webbrowser.open(url)
            return

    port = find_free_port(PREFERRED_PORT)
    if port == 0:
        print("错误：无法找到可用端口")
        return

    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    url = f"http://127.0.0.1:{port}/"
    print("=" * 56)
    print(f"长智镇空气质量统计报告已启动：{url}")
    lan_ip = get_lan_ip()
    if lan_ip:
        print(f"局域网访问地址：http://{lan_ip}:{port}/")
    print(f"小时统计 Excel 保存目录：{DAILY_EXCEL_OUT_DIR}")
    print(f"长智镇小时 Excel 保存目录：{CHANGZHI_HOURLY_OUT_DIR}")
    print("关闭此终端窗口即停止服务。")
    print("=" * 56, flush=True)

    if os.environ.get("NO_BROWSER") != "1":
        webbrowser.open(url)

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止服务。")


if __name__ == "__main__":
    main()
