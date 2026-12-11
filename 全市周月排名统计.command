#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
开封市乡镇空气日报数据 · 按月导出与周月排名（端口 8090）
================================================================
单文件 Python + 内置 ThreadingHTTPServer + 网页
数据范围：开封市 71 个乡镇（固定顺序，按县区分组）
功能：
  1. 按月日报：选某年某月，展示 71 乡镇每日 PM2.5 / PM10 日报整数（缺数据填 0），支持补全与导出 Excel
  2. 月排名（71乡镇）：PM2.5绝对值排名×0.4 + PM10绝对值排名×0.4 + PM2.5改善率排名×0.2，支持导出 Excel
  3. 周排名（71乡镇）：按今年自然周（周日~周六）对比去年同月同日，PM2.5绝对值排名×0.6 + PM2.5改善率排名×0.4，支持导出 Excel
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
import threading
import time
import urllib.request
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from io import BytesIO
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
CITY_DAILY_DIR = os.path.join(BASE_DIR, "全市日报数据")
CITY_EXCEL_OUT_DIR = os.path.join(BASE_DIR, "全市月报Excel")

for _d in (CITY_DAILY_DIR, CITY_EXCEL_OUT_DIR):
    os.makedirs(_d, exist_ok=True)

SOAP_URL = "http://211.142.110.42:9874/AirData.asmx"
SOAP_USER = "comleader"
SOAP_PASS = "11"
PREFERRED_PORT = int(os.environ.get("AIR_STATS_PORT", "8090"))
MIN_YEAR = 2019
SELF_MN = "853"

# ================= 71 乡镇固定顺序（不可变更） =================
ALL_STATIONS = [
    # 杞县 (21)
    {"mn": "827", "county": "杞县", "name": "杞县城郊乡"},
    {"mn": "828", "county": "杞县", "name": "杞县五里河镇"},
    {"mn": "829", "county": "杞县", "name": "杞县葛岗镇"},
    {"mn": "830", "county": "杞县", "name": "杞县平城乡"},
    {"mn": "831", "county": "杞县", "name": "杞县泥沟乡"},
    {"mn": "832", "county": "杞县", "name": "杞县阳堌镇"},
    {"mn": "833", "county": "杞县", "name": "杞县西寨乡"},
    {"mn": "834", "county": "杞县", "name": "杞县柿园乡"},
    {"mn": "835", "county": "杞县", "name": "杞县裴村店乡"},
    {"mn": "836", "county": "杞县", "name": "杞县邢口镇"},
    {"mn": "837", "county": "杞县", "name": "杞县付集镇"},
    {"mn": "838", "county": "杞县", "name": "杞县宗店乡"},
    {"mn": "839", "county": "杞县", "name": "杞县板木乡"},
    {"mn": "840", "county": "杞县", "name": "杞县竹林乡"},
    {"mn": "841", "county": "杞县", "name": "杞县圉镇镇"},
    {"mn": "842", "county": "杞县", "name": "杞县官庄乡"},
    {"mn": "843", "county": "杞县", "name": "杞县湖岗乡"},
    {"mn": "844", "county": "杞县", "name": "杞县苏木乡"},
    {"mn": "845", "county": "杞县", "name": "杞县沙沃乡"},
    {"mn": "846", "county": "杞县", "name": "杞县高阳镇"},
    {"mn": "847", "county": "杞县", "name": "杞县西寨林场"},
    # 通许 (11)
    {"mn": "849", "county": "通许县", "name": "通许竖岗镇"},
    {"mn": "850", "county": "通许县", "name": "通许玉皇庙镇"},
    {"mn": "851", "county": "通许县", "name": "通许四所楼镇"},
    {"mn": "852", "county": "通许县", "name": "通许朱砂镇"},
    {"mn": "853", "county": "通许县", "name": "通许长智镇"},
    {"mn": "854", "county": "通许县", "name": "通许冯庄乡"},
    {"mn": "855", "county": "通许县", "name": "通许孙营乡"},
    {"mn": "856", "county": "通许县", "name": "通许大岗李乡"},
    {"mn": "857", "county": "通许县", "name": "通许邸阁乡"},
    {"mn": "858", "county": "通许县", "name": "通许练城乡"},
    {"mn": "859", "county": "通许县", "name": "通许厉庄乡"},
    # 尉氏 (12)
    {"mn": "811", "county": "尉氏县", "name": "尉氏朱曲镇"},
    {"mn": "812", "county": "尉氏县", "name": "尉氏张市镇"},
    {"mn": "813", "county": "尉氏县", "name": "尉氏庄头镇"},
    {"mn": "814", "county": "尉氏县", "name": "尉氏永兴镇"},
    {"mn": "816", "county": "尉氏县", "name": "尉氏十八里镇"},
    {"mn": "817", "county": "尉氏县", "name": "尉氏水坡镇"},
    {"mn": "818", "county": "尉氏县", "name": "尉氏蔡庄镇"},
    {"mn": "822", "county": "尉氏县", "name": "尉氏南曹乡"},
    {"mn": "823", "county": "尉氏县", "name": "尉氏小陈乡"},
    {"mn": "824", "county": "尉氏县", "name": "尉氏门楼任乡"},
    {"mn": "825", "county": "尉氏县", "name": "尉氏大桥乡"},
    {"mn": "891", "county": "尉氏县", "name": "尉氏县邢庄乡"},
    # 祥符 (14)
    {"mn": "862", "county": "祥符区", "name": "祥符朱仙镇"},
    {"mn": "863", "county": "祥符区", "name": "祥符半坡店乡"},
    {"mn": "864", "county": "祥符区", "name": "祥符陈留镇"},
    {"mn": "865", "county": "祥符区", "name": "祥符仇楼镇"},
    {"mn": "866", "county": "祥符区", "name": "祥符八里湾镇"},
    {"mn": "867", "county": "祥符区", "name": "祥符罗王乡"},
    {"mn": "868", "county": "祥符区", "name": "祥符刘店镇"},
    {"mn": "869", "county": "祥符区", "name": "祥符袁坊乡"},
    {"mn": "870", "county": "祥符区", "name": "祥符杜良乡"},
    {"mn": "871", "county": "祥符区", "name": "祥符曲兴镇"},
    {"mn": "872", "county": "祥符区", "name": "祥符兴隆乡"},
    {"mn": "873", "county": "祥符区", "name": "祥符万隆乡"},
    {"mn": "874", "county": "祥符区", "name": "祥符范村乡"},
    {"mn": "875", "county": "祥符区", "name": "祥符西姜寨乡"},
    # 兰考 (13)
    {"mn": "880", "county": "兰考县", "name": "兰考南彰镇"},
    {"mn": "887", "county": "兰考县", "name": "兰考许河乡"},
    {"mn": "876", "county": "兰考县", "name": "兰考堌阳镇"},
    {"mn": "888", "county": "兰考县", "name": "兰考仪封乡"},
    {"mn": "878", "county": "兰考县", "name": "兰考谷营镇"},
    {"mn": "877", "county": "兰考县", "name": "兰考红庙镇"},
    {"mn": "885", "county": "兰考县", "name": "兰考孟寨乡"},
    {"mn": "879", "county": "兰考县", "name": "兰考考城镇"},
    {"mn": "883", "county": "兰考县", "name": "兰考三义寨乡"},
    {"mn": "881", "county": "兰考县", "name": "兰考小宋乡"},
    {"mn": "882", "county": "兰考县", "name": "兰考坝头乡"},
    {"mn": "886", "county": "兰考县", "name": "兰考闫楼乡"},
    {"mn": "884", "county": "兰考县", "name": "兰考葡萄架乡"},
]

assert len(ALL_STATIONS) == 71

SYNC_JOBS = {}
SYNC_LOCK = threading.Lock()


# ================= 工具函数 =================
def to_int_zero(value):
    """转整数；0 / 空 / 非正数 一律视为无数据，日报矩阵填 0。"""
    if value is None or value == "":
        return 0
    try:
        num = float(value)
        return int(round(num)) if num > 0 else 0
    except Exception:
        return 0


def to_pos_int(value):
    """排名计算用：0 / 空 / 非正数 视为无数据（返回 None）。"""
    v = to_int_zero(value)
    return v if v > 0 else None


def days_in_month(year, month):
    if month == 12:
        return 31
    return (datetime.date(year, month + 1, 1) - datetime.date(year, month, 1)).days


def month_dates(year, month):
    nd = days_in_month(year, month)
    return [f"{year:04d}-{month:02d}-{d:02d}" for d in range(1, nd + 1)]


def same_md_last_year(dt):
    """去年同月同日（非自然周）；若为闰年 2/29 且去年无 2/29 则返回 None。"""
    try:
        return datetime.date(dt.year - 1, dt.month, dt.day)
    except ValueError:
        return None


def list_year_weeks(year):
    """返回某年所有自然周（周日为第一天，周日~周六）。"""
    jan1 = datetime.date(year, 1, 1)
    dec31 = datetime.date(year, 12, 31)
    # weekday(): Mon=0..Sat=5, Sun=6 -> 距本周日的天数 = (weekday + 1) % 7
    cur_sun = jan1 - datetime.timedelta(days=(jan1.weekday() + 1) % 7)
    weeks = []
    w = 1
    while cur_sun <= dec31:
        cur_sat = cur_sun + datetime.timedelta(days=6)
        weeks.append({
            "week": w,
            "start": cur_sun.strftime("%Y-%m-%d"),
            "end": cur_sat.strftime("%Y-%m-%d"),
            "label": f"第{w:02d}周 ({cur_sun.strftime('%m/%d')}~{cur_sat.strftime('%m/%d')})",
        })
        cur_sun += datetime.timedelta(days=7)
        w += 1
    return weeks


def week_dates_from_start(start_str):
    """给定某周起始日期 YYYY-MM-DD，对齐到该自然周周日，返回周日~周六共 7 个 datetime.date。"""
    dt = datetime.datetime.strptime(start_str, "%Y-%m-%d").date()
    sun = dt - datetime.timedelta(days=(dt.weekday() + 1) % 7)
    return [sun + datetime.timedelta(days=i) for i in range(7)]


def calc_comp_rank(value_map, ascending=True):
    """标准竞争排名（1, 1, 3...），None 不参与排名。"""
    valid = [(k, v) for k, v in value_map.items() if v is not None]
    valid.sort(key=lambda x: x[1], reverse=not ascending)
    ranks = {}
    prev_val = None
    prev_rank = 0
    for idx, (k, v) in enumerate(valid, start=1):
        if prev_val is not None and abs(v - prev_val) < 1e-9:
            ranks[k] = prev_rank
        else:
            ranks[k] = idx
            prev_rank = idx
            prev_val = v
    return ranks


def calc_improve_rate(cur_val, prev_val):
    """改善率 = (今年 - 去年) / 去年；去年缺失或为 0 返回 None。"""
    if cur_val is None or prev_val is None or prev_val <= 0:
        return None
    return (cur_val - prev_val) / prev_val


def avg_valid(vals):
    valid = [v for v in vals if v is not None]
    if not valid:
        return None
    return round(sum(valid) / len(valid), 2)


# ================= SOAP 日报接口 =================
def fetch_day_report_from_server(date_str, retries=2):
    """WebGetPublishDayData，timetype=day，pointtype=all，timeout=60。"""
    soap_body = (
        '<v:Envelope xmlns:i="http://www.w3.org/2001/XMLSchema-instance" '
        'xmlns:d="http://www.w3.org/2001/XMLSchema" '
        'xmlns:c="http://schemas.xmlsoap.org/soap/encoding/" '
        'xmlns:v="http://schemas.xmlsoap.org/soap/envelope/">'
        '<v:Header><n0:AirSoapHeader xmlns:n0="http://www.comleader.com/">'
        f'<n0:UserName>{SOAP_USER}</n0:UserName><n0:Password>{SOAP_PASS}</n0:Password>'
        '</n0:AirSoapHeader></v:Header>'
        '<v:Body><WebGetPublishDayData xmlns="http://www.comleader.com/" id="o0" c:root="1">'
        '<MN i:type="d:string"></MN>'
        f'<UserName i:type="d:string">{SOAP_USER}</UserName>'
        f'<Password i:type="d:string">{SOAP_PASS}</Password>'
        '<pointtype i:type="d:string">all</pointtype>'
        '<timetype i:type="d:string">day</timetype>'
        f'<datetime i:type="d:string">{date_str}</datetime>'
        '</WebGetPublishDayData></v:Body></v:Envelope>'
    )
    req = urllib.request.Request(
        SOAP_URL,
        data=soap_body.encode("utf-8"),
        headers={
            "User-Agent": "kSOAP/2.0",
            "SOAPAction": "http://www.comleader.com/WebGetPublishDayData",
            "Content-Type": "text/xml; charset=utf-8",
        },
        method="POST",
    )
    for attempt in range(max(1, retries)):
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                xml_text = resp.read().decode("utf-8", errors="replace")
            match = re.search(
                r"<(?:\w+:)?WebGetPublishDayDataResult[^>]*>(.*?)</(?:\w+:)?WebGetPublishDayDataResult>",
                xml_text,
                flags=re.S,
            )
            if match and match.group(1).strip():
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
                records = [r for r in head if isinstance(r, dict)] if isinstance(head, list) else []
                if records:
                    return records
        except Exception as e:
            print(f"  [日报接口] {date_str} 第{attempt+1}次异常: {e}", flush=True)
        if attempt < retries - 1:
            time.sleep(0.8 * (attempt + 1))
    return []


# ================= 本地日报缓存 =================
def day_file_path(date_str):
    y, m, d = date_str.split("-")
    return os.path.join(CITY_DAILY_DIR, f"{y}年{m}月", f"{m}月{d}日.json")


def load_day(date_str):
    p = day_file_path(date_str)
    if not os.path.exists(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def save_day(date_str, data):
    p = day_file_path(date_str)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


def fetch_and_save_day(date_str, force=False):
    if not force:
        cached = load_day(date_str)
        if cached:
            return cached
    records = fetch_day_report_from_server(date_str, retries=2)
    if not records:
        return None
    by_mn = {str(r.get("MN", "")).strip(): r for r in records if str(r.get("MN", "")).strip()}
    result = {}
    valid = 0
    for st in ALL_STATIONS:
        mn = st["mn"]
        rec = by_mn.get(mn)
        p25 = to_int_zero(rec.get("PM25_24H")) if rec else 0
        p10 = to_int_zero(rec.get("PM10_24H")) if rec else 0
        if p25 > 0 or p10 > 0:
            valid += 1
        result[mn] = {"pm25": p25, "pm10": p10}
    if valid > 0:
        save_day(date_str, result)
        return result
    return None


# ================= 1. 按月日报矩阵 =================
def build_month_data(year, month):
    dates = month_dates(year, month)
    today = datetime.date.today()
    nd = len(dates)
    max_day = min(nd, today.day) if (year == today.year and month == today.month) else (0 if datetime.date(year, month, 1) > today else nd)

    day_map = {}
    missing_dates = []
    for idx, d in enumerate(dates, start=1):
        cached = load_day(d)
        if cached:
            day_map[d] = cached
        elif idx <= max_day:
            missing_dates.append(d)

    day_labels = [int(d.split("-")[2]) for d in dates]
    rows = []
    seq = 0
    last_county = None
    for st in ALL_STATIONS:
        county = st["county"]
        if county != last_county:
            rows.append({"name": county, "isCountyHead": True})
            last_county = county
        seq += 1
        mn = st["mn"]
        pm25 = [to_int_zero(day_map[d].get(mn, {}).get("pm25")) if d in day_map else 0 for d in dates]
        pm10 = [to_int_zero(day_map[d].get(mn, {}).get("pm10")) if d in day_map else 0 for d in dates]
        rows.append({
            "idx": seq,
            "mn": mn,
            "name": st["name"],
            "pm25": pm25,
            "pm10": pm10,
            "isCountyHead": False,
        })

    return {
        "year": year,
        "month": month,
        "title": f"开封市乡镇空气日报数据（{year}年{month}月）",
        "days": day_labels,
        "rows": rows,
        "fetched_days": len(day_map),
        "total_days": len(dates),
        "missing_days": len(missing_dates),
        "missing_dates": missing_dates,
    }


def build_month_daily_xlsx(month_data):
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    days = month_data["days"]
    title = month_data["title"]
    rows = month_data["rows"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "按月日报"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")

    head_fill = PatternFill("solid", fgColor="1F3A5F")
    head_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
    pm25_fill = PatternFill("solid", fgColor="DDEBF7")
    pm10_fill = PatternFill("solid", fgColor="FCE4D6")
    county_fill = PatternFill("solid", fgColor="DFE7F0")
    county_font = Font(name="Microsoft YaHei", bold=True, size=10)
    bold_font = Font(name="Microsoft YaHei", bold=True, size=10)
    norm_font = Font(name="Microsoft YaHei", size=10)

    ncols = 2 + len(days) * 2
    pm25_start = 3
    pm10_start = 3 + len(days)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name="Microsoft YaHei", bold=True, size=14)
    c.alignment = center
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)
    ws.merge_cells(start_row=2, start_column=2, end_row=3, end_column=2)
    for col_i, label in ((1, "序号"), (2, "乡镇")):
        cell = ws.cell(row=2, column=col_i, value=label)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = center
        ws.cell(row=2, column=col_i).border = border
        ws.cell(row=3, column=col_i).border = border

    ws.merge_cells(start_row=2, start_column=pm25_start, end_row=2, end_column=pm25_start + len(days) - 1)
    ws.merge_cells(start_row=2, start_column=pm10_start, end_row=2, end_column=pm10_start + len(days) - 1)

    cp25 = ws.cell(row=2, column=pm25_start, value="PM2.5（μg/m³）")
    cp25.font = bold_font
    cp25.fill = pm25_fill
    cp25.alignment = center
    cp10 = ws.cell(row=2, column=pm10_start, value="PM10（μg/m³）")
    cp10.font = bold_font
    cp10.fill = pm10_fill
    cp10.alignment = center

    for i, d in enumerate(days):
        ws.cell(row=2, column=pm25_start + i).border = border
        ws.cell(row=2, column=pm25_start + i).fill = pm25_fill
        c25 = ws.cell(row=3, column=pm25_start + i, value=d)
        c25.font = bold_font
        c25.fill = pm25_fill
        c25.alignment = center
        c25.border = border

        ws.cell(row=2, column=pm10_start + i).border = border
        ws.cell(row=2, column=pm10_start + i).fill = pm10_fill
        c10 = ws.cell(row=3, column=pm10_start + i, value=d)
        c10.font = bold_font
        c10.fill = pm10_fill
        c10.alignment = center
        c10.border = border

    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 20

    r = 4
    for row in rows:
        ws.row_dimensions[r].height = 19
        if row.get("isCountyHead"):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
            cell = ws.cell(row=r, column=1, value=row["name"])
            cell.font = county_font
            cell.alignment = left
            for col_i in range(1, ncols + 1):
                c_bg = ws.cell(row=r, column=col_i)
                c_bg.fill = county_fill
                c_bg.border = border
            r += 1
            continue

        c_idx = ws.cell(row=r, column=1, value=row["idx"])
        c_idx.font = norm_font
        c_idx.alignment = center
        c_idx.border = border

        c_name = ws.cell(row=r, column=2, value=row["name"])
        c_name.font = norm_font
        c_name.alignment = left
        c_name.border = border

        for i, v in enumerate(row["pm25"]):
            cell = ws.cell(row=r, column=pm25_start + i, value=v)
            cell.font = norm_font
            cell.alignment = center
            cell.border = border
        for i, v in enumerate(row["pm10"]):
            cell = ws.cell(row=r, column=pm10_start + i, value=v)
            cell.font = norm_font
            cell.alignment = center
            cell.border = border
        r += 1

    ws.column_dimensions["A"].width = 5.5
    ws.column_dimensions["B"].width = 14
    for col_i in range(3, ncols + 1):
        ws.column_dimensions[get_column_letter(col_i)].width = 4.6

    ws.freeze_panes = "C4"

    filename = f"开封市乡镇空气日报数据_{month_data['year']}年{month_data['month']}月.xlsx"
    out_path = os.path.join(CITY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)

    buf = BytesIO()
    wb.save(buf)
    return out_path, filename, buf.getvalue()


# ================= 2. 全市 71 乡镇月排名 =================
def build_month_ranking_data(year, month):
    """
    月排名公式（71 乡镇）：
      综合分 = PM2.5绝对值排名 × 0.4 + PM10绝对值排名 × 0.4 + PM2.5改善率排名 × 0.2
    以按月日报数据为准，整月按有效天数求日均；对比去年同月同口径日号。
    """
    today = datetime.date.today()
    nd = days_in_month(year, month)
    max_day = min(nd, today.day) if (year == today.year and month == today.month) else (0 if datetime.date(year, month, 1) > today else nd)

    cur_map = {}
    missing_cur = []
    for d in range(1, nd + 1):
        ds = f"{year:04d}-{month:02d}-{d:02d}"
        cached = load_day(ds)
        if cached:
            cur_map[d] = cached
        elif d <= max_day:
            missing_cur.append(ds)

    prev_year = year - 1
    prev_nd = days_in_month(prev_year, month)
    # 若本月未结束，去年只取今年已有数据的相同日号（保证同口径）；若本月已结束则整月对比
    if year == today.year and month == today.month:
        compare_days = [d for d in sorted(cur_map.keys()) if d <= prev_nd]
        prev_target_days = list(range(1, min(max_day, prev_nd) + 1))
    else:
        compare_days = list(range(1, prev_nd + 1))
        prev_target_days = compare_days

    prev_map = {}
    missing_prev = []
    for d in prev_target_days:
        pds = f"{prev_year:04d}-{month:02d}-{d:02d}"
        cached = load_day(pds)
        if cached:
            prev_map[d] = cached
        else:
            missing_prev.append(pds)

    cur_pm25 = {}
    cur_pm10 = {}
    prev_pm25 = {}
    imp_pm25 = {}

    for st in ALL_STATIONS:
        mn = st["mn"]
        c25 = avg_valid([to_pos_int(cur_map[d].get(mn, {}).get("pm25")) for d in cur_map])
        c10 = avg_valid([to_pos_int(cur_map[d].get(mn, {}).get("pm10")) for d in cur_map])
        p25 = avg_valid([to_pos_int(prev_map[d].get(mn, {}).get("pm25")) for d in compare_days if d in prev_map])
        cur_pm25[mn] = c25
        cur_pm10[mn] = c10
        prev_pm25[mn] = p25
        imp_pm25[mn] = calc_improve_rate(c25, p25)

    r_pm25 = calc_comp_rank(cur_pm25, ascending=True)
    r_pm10 = calc_comp_rank(cur_pm10, ascending=True)
    r_imp25 = calc_comp_rank(imp_pm25, ascending=True)

    scores = {}
    for st in ALL_STATIONS:
        mn = st["mn"]
        a25 = r_pm25.get(mn)
        a10 = r_pm10.get(mn)
        ai25 = r_imp25.get(mn)
        if a25 is not None and a10 is not None and ai25 is not None:
            scores[mn] = round(a25 * 0.4 + a10 * 0.4 + ai25 * 0.2, 2)
        elif a25 is not None and a10 is not None:
            scores[mn] = round((a25 * 0.4 + a10 * 0.4) / 0.8, 2)
        else:
            scores[mn] = None

    r_final = calc_comp_rank(scores, ascending=True)

    rows = []
    for st in ALL_STATIONS:
        mn = st["mn"]
        rows.append({
            "mn": mn,
            "county": st["county"],
            "name": st["name"],
            "is_self": mn == SELF_MN,
            "final_rank": r_final.get(mn),
            "score": scores[mn],
            "pm25": cur_pm25[mn],
            "rank_pm25": r_pm25.get(mn),
            "prev_pm25": prev_pm25[mn],
            "imp_pm25": round(imp_pm25[mn] * 100, 2) if imp_pm25[mn] is not None else None,
            "rank_imp_pm25": r_imp25.get(mn),
            "pm10": cur_pm10[mn],
            "rank_pm10": r_pm10.get(mn),
        })
    rows.sort(key=lambda x: (x["final_rank"] if x["final_rank"] is not None else 999, x["mn"]))

    return {
        "year": year,
        "month": month,
        "prev_year": prev_year,
        "title": f"开封市71乡镇 {year}年{month}月 空气质量月排名",
        "cur_days": len(cur_map),
        "total_days": nd,
        "prev_days": len([d for d in compare_days if d in prev_map]),
        "prev_target_days": len(compare_days),
        "missing_cur": missing_cur,
        "missing_prev": missing_prev,
        "rows": rows,
    }


def build_month_ranking_xlsx(data):
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "月排名"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    hdr_fill = PatternFill("solid", fgColor="1F3A5F")
    hdr_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
    self_fill = PatternFill("solid", fgColor="FFF3CD")
    self_font = Font(name="Microsoft YaHei", bold=True, color="8A4B00", size=10)
    norm_font = Font(name="Microsoft YaHei", size=10)

    headers = [
        "最终排名", "县区", "乡镇", "综合分",
        "PM2.5均值", "PM2.5绝对名次",
        "PM10均值", "PM10绝对名次",
        "去年同月PM2.5", "PM2.5改善率", "PM2.5改善名次",
    ]
    ncols = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    t = ws.cell(row=1, column=1, value=data["title"])
    t.font = Font(name="Microsoft YaHei", bold=True, size=14)
    t.alignment = center
    ws.row_dimensions[1].height = 28

    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        c.border = border
    ws.row_dimensions[2].height = 22

    for ri, row in enumerate(data["rows"], start=3):
        vals = [
            row["final_rank"] if row["final_rank"] is not None else "",
            row["county"],
            row["name"],
            row["score"] if row["score"] is not None else "",
            row["pm25"] if row["pm25"] is not None else "",
            row["rank_pm25"] if row["rank_pm25"] is not None else "",
            row["pm10"] if row["pm10"] is not None else "",
            row["rank_pm10"] if row["rank_pm10"] is not None else "",
            row["prev_pm25"] if row["prev_pm25"] is not None else "",
            f"{row['imp_pm25']:+.2f}%" if row["imp_pm25"] is not None else "",
            row["rank_imp_pm25"] if row["rank_imp_pm25"] is not None else "",
        ]
        ws.row_dimensions[ri].height = 20
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.alignment = left if ci == 3 else center
            c.border = border
            c.font = self_font if row["is_self"] else norm_font
            if row["is_self"]:
                c.fill = self_fill

    for ci, w in enumerate([10, 9, 15, 9, 11, 13, 11, 13, 14, 12, 13], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "D3"

    filename = f"开封市71乡镇月排名_{data['year']}年{data['month']}月.xlsx"
    out_path = os.path.join(CITY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)
    buf = BytesIO()
    wb.save(buf)
    return out_path, filename, buf.getvalue()


# ================= 3. 全市 71 乡镇周排名 =================
def build_week_ranking_data(start_str):
    """
    2.5 周排名公式（71 乡镇）：
      综合分 = PM2.5绝对值排名 × 0.6 + PM2.5改善率排名 × 0.4
    周定义：今年自然周（周日为第一天，周日~周六共 7 天）。
    去年同期：去年同月同日的对应每一天（而非去年自然周）。
    """
    today = datetime.date.today()
    week_dts = week_dates_from_start(start_str)
    mon_str = week_dts[0].strftime("%Y-%m-%d")
    sun_str = week_dts[-1].strftime("%Y-%m-%d")

    cur_map = {}
    missing_cur = []
    for dt in week_dts:
        ds = dt.strftime("%Y-%m-%d")
        cached = load_day(ds)
        if cached:
            cur_map[dt] = cached
        elif dt <= today:
            missing_cur.append(ds)

    # 去年同月同日：若本周未结束，只对比今年已有数据（或 <= 今天）的对应同月同日
    if week_dts[-1] >= today:
        active_dts = [dt for dt in week_dts if dt in cur_map]
        target_prev_dts = [same_md_last_year(dt) for dt in week_dts if dt <= today]
    else:
        active_dts = list(week_dts)
        target_prev_dts = [same_md_last_year(dt) for dt in week_dts]

    prev_dts_for_calc = [same_md_last_year(dt) for dt in active_dts]
    prev_dts_for_calc = [p for p in prev_dts_for_calc if p is not None]
    target_prev_dts = [p for p in target_prev_dts if p is not None]

    prev_map = {}
    missing_prev = []
    for pdt in target_prev_dts:
        pds = pdt.strftime("%Y-%m-%d")
        cached = load_day(pds)
        if cached:
            prev_map[pdt] = cached
        else:
            missing_prev.append(pds)

    cur_pm25 = {}
    prev_pm25 = {}
    imp_pm25 = {}
    for st in ALL_STATIONS:
        mn = st["mn"]
        c25 = avg_valid([to_pos_int(cur_map[dt].get(mn, {}).get("pm25")) for dt in cur_map])
        p25 = avg_valid([to_pos_int(prev_map[pdt].get(mn, {}).get("pm25")) for pdt in prev_dts_for_calc if pdt in prev_map])
        cur_pm25[mn] = c25
        prev_pm25[mn] = p25
        imp_pm25[mn] = calc_improve_rate(c25, p25)

    r_pm25 = calc_comp_rank(cur_pm25, ascending=True)
    r_imp25 = calc_comp_rank(imp_pm25, ascending=True)

    scores = {}
    for st in ALL_STATIONS:
        mn = st["mn"]
        a25 = r_pm25.get(mn)
        ai25 = r_imp25.get(mn)
        if a25 is not None and ai25 is not None:
            scores[mn] = round(a25 * 0.6 + ai25 * 0.4, 2)
        elif a25 is not None:
            scores[mn] = round(float(a25), 2)
        else:
            scores[mn] = None

    r_final = calc_comp_rank(scores, ascending=True)

    rows = []
    for st in ALL_STATIONS:
        mn = st["mn"]
        rows.append({
            "mn": mn,
            "county": st["county"],
            "name": st["name"],
            "is_self": mn == SELF_MN,
            "final_rank": r_final.get(mn),
            "score": scores[mn],
            "pm25": cur_pm25[mn],
            "rank_pm25": r_pm25.get(mn),
            "prev_pm25": prev_pm25[mn],
            "imp_pm25": round(imp_pm25[mn] * 100, 2) if imp_pm25[mn] is not None else None,
            "rank_imp_pm25": r_imp25.get(mn),
        })
    rows.sort(key=lambda x: (x["final_rank"] if x["final_rank"] is not None else 999, x["mn"]))

    prev_start_str = same_md_last_year(week_dts[0])
    prev_end_str = same_md_last_year(week_dts[-1])
    prev_range = f"{prev_start_str.strftime('%Y-%m-%d') if prev_start_str else ''} ~ {prev_end_str.strftime('%Y-%m-%d') if prev_end_str else ''}"

    return {
        "start": mon_str,
        "end": sun_str,
        "prev_range": prev_range,
        "title": f"开封市71乡镇 PM2.5 周排名（{mon_str} ~ {sun_str}）",
        "cur_days": len(cur_map),
        "prev_days": len([p for p in prev_dts_for_calc if p in prev_map]),
        "prev_target_days": len(prev_dts_for_calc),
        "missing_cur": missing_cur,
        "missing_prev": missing_prev,
        "rows": rows,
    }


def build_week_ranking_xlsx(data):
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PM2.5周排名"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    hdr_fill = PatternFill("solid", fgColor="1F3A5F")
    hdr_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
    self_fill = PatternFill("solid", fgColor="FFF3CD")
    self_font = Font(name="Microsoft YaHei", bold=True, color="8A4B00", size=10)
    norm_font = Font(name="Microsoft YaHei", size=10)

    headers = [
        "最终排名", "县区", "乡镇", "综合分",
        "本周PM2.5均值", "PM2.5绝对名次",
        "去年同日PM2.5", "PM2.5改善率", "PM2.5改善名次",
    ]
    ncols = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    t = ws.cell(row=1, column=1, value=f"{data['title']}（对比去年同日：{data['prev_range']}）")
    t.font = Font(name="Microsoft YaHei", bold=True, size=13)
    t.alignment = center
    ws.row_dimensions[1].height = 28

    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        c.border = border
    ws.row_dimensions[2].height = 22

    for ri, row in enumerate(data["rows"], start=3):
        vals = [
            row["final_rank"] if row["final_rank"] is not None else "",
            row["county"],
            row["name"],
            row["score"] if row["score"] is not None else "",
            row["pm25"] if row["pm25"] is not None else "",
            row["rank_pm25"] if row["rank_pm25"] is not None else "",
            row["prev_pm25"] if row["prev_pm25"] is not None else "",
            f"{row['imp_pm25']:+.2f}%" if row["imp_pm25"] is not None else "",
            row["rank_imp_pm25"] if row["rank_imp_pm25"] is not None else "",
        ]
        ws.row_dimensions[ri].height = 20
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.alignment = left if ci == 3 else center
            c.border = border
            c.font = self_font if row["is_self"] else norm_font
            if row["is_self"]:
                c.fill = self_fill

    for ci, w in enumerate([10, 9, 15, 9, 14, 13, 14, 12, 13], start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "D3"

    filename = f"开封市71乡镇周排名_{data['start']}至{data['end']}.xlsx"
    out_path = os.path.join(CITY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)
    buf = BytesIO()
    wb.save(buf)
    return out_path, filename, buf.getvalue()


# ================= 后台联网同步 =================
def start_sync_dates(targets, force=False):
    # 去重保序
    seen = set()
    uniq = []
    for d in targets:
        if d not in seen:
            seen.add(d)
            uniq.append(d)

    job_id = uuid.uuid4().hex[:10]
    job = {
        "job_id": job_id,
        "total": len(uniq),
        "done": 0,
        "fetched": 0,
        "failed": 0,
        "current": "",
        "finished": len(uniq) == 0,
    }
    with SYNC_LOCK:
        SYNC_JOBS[job_id] = job

    if not uniq:
        return job

    def worker():
        def fetch_one(ds):
            with SYNC_LOCK:
                job["current"] = ds
            res = fetch_and_save_day(ds, force=force)
            with SYNC_LOCK:
                job["done"] += 1
                if res is not None:
                    job["fetched"] += 1
                else:
                    job["failed"] += 1

        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as ex:
            list(ex.map(fetch_one, uniq))
        with SYNC_LOCK:
            job["finished"] = True
            job["current"] = ""

    threading.Thread(target=worker, daemon=True).start()
    return job


# ================= 前端 HTML =================
PAGE_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>开封市乡镇空气日报数据 · 按月导出</title>
<style>
:root{
  --primary:#1d4ed8;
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
header{background:linear-gradient(135deg,#0f2942 0%,#1d4b7a 58%,#2563eb 100%);color:#fff;padding:18px 24px 0;box-shadow:0 4px 18px rgba(15,41,66,.16)}
header h1{margin:0;font-size:20px;font-weight:700;letter-spacing:.4px;display:flex;align-items:center;gap:10px}
header h1::before{content:"";display:inline-block;width:6px;height:20px;border-radius:3px;background:#38bdf8}
.tabs{display:flex;gap:8px;margin-top:16px;overflow-x:auto;-webkit-overflow-scrolling:touch}
.tab-btn{border:none;background:rgba(255,255,255,.14);color:rgba(255,255,255,.92);padding:10px 22px;border-radius:10px 10px 0 0;font-size:14px;font-weight:600;cursor:pointer;white-space:nowrap;transition:background .15s,color .15s}
.tab-btn:hover{background:rgba(255,255,255,.24);color:#fff}
.tab-btn.active{background:var(--bg);color:var(--navy);box-shadow:0 -2px 8px rgba(15,23,42,.08)}
.wrap{max-width:1520px;margin:0 auto;padding:20px 20px 44px}
.panel{display:none}
.panel.active{display:block}
.toolbar{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:14px 18px;margin-bottom:18px;display:flex;flex-wrap:wrap;align-items:center;gap:10px;box-shadow:0 2px 10px rgba(15,23,42,.04)}
.toolbar label{font-weight:600;color:#334155;font-size:13px}
.toolbar select,.toolbar input[type=date]{border:1px solid #cbd5e1;border-radius:8px;padding:7px 11px;font-size:13px;background:#f8fafc;color:var(--text);transition:border-color .15s,box-shadow .15s}
.toolbar select:focus,.toolbar input[type=date]:focus{outline:none;border-color:var(--primary);background:#fff;box-shadow:0 0 0 3px rgba(37,99,235,.14)}
.btn{border:none;border-radius:8px;padding:8px 15px;font-size:13px;font-weight:600;cursor:pointer;background:linear-gradient(135deg,#1e40af,#2563eb);color:#fff;box-shadow:0 1px 3px rgba(37,99,235,.25);transition:transform .12s,box-shadow .15s,opacity .15s}
.btn:hover{box-shadow:0 4px 10px rgba(37,99,235,.28);transform:translateY(-1px)}
.btn:active{transform:translateY(0)}
.btn:disabled{opacity:.55;cursor:not-allowed;transform:none;box-shadow:none}
.btn.sec{background:#f8fafc;color:#1e3a8a;border:1px solid #cbd5e1;box-shadow:none}
.btn.sec:hover{background:#eff6ff;border-color:#93c5fd}
.btn.green{background:linear-gradient(135deg,#0f766e,#10b981);box-shadow:0 1px 3px rgba(16,185,129,.25)}
.btn.green:hover{box-shadow:0 4px 10px rgba(16,185,129,.3)}
.tip{width:100%;font-size:12.5px;color:var(--muted);padding-top:2px;min-height:18px}
.tip.ok{color:var(--good);font-weight:600}
.tip.err{color:var(--bad);font-weight:600}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;background:var(--card);border:1px solid var(--border);border-radius:var(--radius);box-shadow:0 2px 10px rgba(15,23,42,.04);padding:16px}
.table-title{margin:0 0 12px;font-size:15.5px;font-weight:700;color:var(--navy);display:flex;align-items:center;gap:8px}
.table-title::before{content:"";width:4px;height:15px;border-radius:2px;background:var(--primary)}
.table-scroll{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--border);border-radius:10px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:12.5px;font-variant-numeric:tabular-nums}
th,td{border-right:1px solid #e2e8f0;border-bottom:1px solid #e2e8f0;padding:7px 7px;text-align:center;white-space:nowrap}
th:last-child,td:last-child{border-right:none}
tbody tr:last-child td{border-bottom:none}
th{background:#f1f5f9;font-weight:600;color:#1e293b}
th.pm25-h{background:#dbeafe;color:#1e3a8a}
th.pm10-h{background:#ffedd5;color:#9a3412}
.daily-matrix th:nth-child(1),.daily-matrix td:nth-child(1){position:sticky;left:0;z-index:3;min-width:44px;background:#fff}
.daily-matrix th:nth-child(2),.daily-matrix td:nth-child(2){position:sticky;left:44px;z-index:3;min-width:112px;background:#fff;box-shadow:2px 0 6px rgba(15,23,42,.06)}
.daily-matrix thead th:nth-child(1),.daily-matrix thead th:nth-child(2){z-index:5;background:#f1f5f9}
.daily-matrix tr.county-h td{position:static;box-shadow:none;background:#e2e8f0!important;font-weight:700;text-align:left;padding-left:12px;color:#0f2942}
tbody tr:nth-child(even) td{background:#fafcff}
tbody tr:hover td{background:#eff6ff}
tr.self-row td{background:var(--self-bg)!important;color:var(--self-text);font-weight:700}
td.left,th.left{text-align:left;padding-left:10px}
.zero{color:#cbd5e1}
.good{display:inline-block;color:#15803d;background:#dcfce7;border-radius:999px;padding:1px 8px;font-weight:600;font-size:12px}
.bad{display:inline-block;color:#be123c;background:#ffe4e6;border-radius:999px;padding:1px 8px;font-weight:600;font-size:12px}
.rank-badge{display:inline-flex;align-items:center;justify-content:center;min-width:24px;height:24px;border-radius:999px;font-weight:700;font-size:12px}
.rank-1{background:linear-gradient(135deg,#f59e0b,#fbbf24);color:#fff;box-shadow:0 1px 4px rgba(245,158,11,.35)}
.rank-2{background:linear-gradient(135deg,#64748b,#94a3b8);color:#fff}
.rank-3{background:linear-gradient(135deg,#b45309,#d97706);color:#fff}
.empty{text-align:center;color:var(--muted);padding:32px 0}
@media (max-width:768px){
  header{padding:14px 14px 0}
  header h1{font-size:17px}
  .tab-btn{padding:8px 16px;font-size:13px}
  .wrap{padding:12px 10px 32px}
  .toolbar{padding:12px;gap:8px}
  .btn,.toolbar select,.toolbar input[type=date]{min-height:38px;font-size:13px;padding:7px 10px}
  .table-wrap{padding:12px;border-radius:12px}
  th,td{padding:6px 5px;font-size:12px}
}
</style>
</head>
<body>
<header>
  <h1>开封市乡镇空气日报数据 · 按月导出</h1>
  <div class="tabs">
    <button class="tab-btn active" id="tab-btn-daily" onclick="switchTab('daily')">按月日报</button>
    <button class="tab-btn" id="tab-btn-mrank" onclick="switchTab('mrank')">月排名</button>
    <button class="tab-btn" id="tab-btn-wrank" onclick="switchTab('wrank')">周排名</button>
  </div>
</header>

<div class="wrap">
  <!-- ============ 标签页 1：按月日报 ============ -->
  <div id="panel-daily" class="panel active">
    <div class="toolbar">
      <label for="year-select">年份：</label>
      <select id="year-select"></select>
      <label for="month-select">月份：</label>
      <select id="month-select"></select>
      <button class="btn" onclick="loadMonth()">查询</button>
      <button class="btn sec" id="btn-fill" onclick="syncMonth(false)">补全缺失日期</button>
      <button class="btn sec" id="btn-force" onclick="syncMonth(true)">联网重拉该月</button>
      <button class="btn green" id="btn-export" onclick="exportMonth()">导出该月Excel</button>
      <div class="tip" id="tip"></div>
    </div>
    <div class="table-wrap" id="result"></div>
  </div>

  <!-- ============ 标签页 2：月排名（71乡镇） ============ -->
  <div id="panel-mrank" class="panel">
    <div class="toolbar">
      <label for="mr-year">年份：</label>
      <select id="mr-year"></select>
      <label for="mr-month">月份：</label>
      <select id="mr-month"></select>
      <label for="mr-county">县区筛选：</label>
      <select id="mr-county" onchange="renderMonthRanking()">
        <option value="">全市71乡镇</option>
        <option value="杞县">杞县</option>
        <option value="通许县">通许县</option>
        <option value="尉氏县">尉氏县</option>
        <option value="祥符区">祥符区</option>
        <option value="兰考县">兰考县</option>
      </select>
      <button class="btn" onclick="loadMonthRanking()">查询</button>
      <button class="btn sec" id="btn-mr-sync" onclick="syncMonthRanking()">补全缺失数据（含去年同期）</button>
      <button class="btn green" id="btn-mr-export" onclick="exportMonthRanking()">导出月排名Excel</button>
      <div class="tip" id="mr-tip"></div>
    </div>
    <div class="table-wrap" id="mr-result"><div class="empty">请选择年月并点击「查询」</div></div>
  </div>

  <!-- ============ 标签页 3：周排名（71乡镇） ============ -->
  <div id="panel-wrank" class="panel">
    <div class="toolbar">
      <button class="btn sec" onclick="selectQuickWeek(0)">本周</button>
      <button class="btn sec" onclick="selectQuickWeek(-1)">上周</button>
      <label for="wr-year">年份：</label>
      <select id="wr-year" onchange="loadYearWeeks(true)"></select>
      <label for="wr-week">自然周（周日~周六）：</label>
      <select id="wr-week" onchange="loadWeekRanking()"></select>
      <label for="wr-county">县区筛选：</label>
      <select id="wr-county" onchange="renderWeekRanking()">
        <option value="">全市71乡镇</option>
        <option value="杞县">杞县</option>
        <option value="通许县">通许县</option>
        <option value="尉氏县">尉氏县</option>
        <option value="祥符区">祥符区</option>
        <option value="兰考县">兰考县</option>
      </select>
      <button class="btn" onclick="loadWeekRanking()">查询</button>
      <button class="btn sec" id="btn-wr-sync" onclick="syncWeekRanking()">补全缺失数据（含去年同日）</button>
      <button class="btn green" id="btn-wr-export" onclick="exportWeekRanking()">导出周排名Excel</button>
      <div class="tip" id="wr-tip"></div>
    </div>
    <div class="table-wrap" id="wr-result"><div class="empty">请选择自然周并点击「查询」</div></div>
  </div>
</div>

<script>
const $ = id => document.getElementById(id);
function fmtVal(v){ return (v===null || v===undefined || v==='') ? '' : v; }
function fmtImp(v){
  if(v===null || v===undefined) return '';
  const cls = v <= 0 ? 'good' : 'bad';
  const sign = v > 0 ? '+' : '';
  return `<span class="${cls}">${sign}${v.toFixed(2)}%</span>`;
}
function setTip(elId, msg, cls=''){
  const el = $(elId);
  el.textContent = msg;
  el.className = 'tip' + (cls ? ' '+cls : '');
}
function showDownloadTip(elId, url, filename){
  const el = $(elId);
  el.className = 'tip ok';
  el.innerHTML = `已生成文件！<a href="${url}" download="${filename}" style="margin-left:8px;color:#1d4ed8;text-decoration:underline;font-weight:700">点击下载：${filename}</a>`;
}

function switchTab(name){
  ['daily','mrank','wrank'].forEach(t=>{
    $('tab-btn-'+t).classList.toggle('active', t===name);
    $('panel-'+t).classList.toggle('active', t===name);
  });
  if(name==='mrank' && !lastMRData) loadMonthRanking();
  if(name==='wrank' && !lastWRData) loadWeekRanking();
}

function fillYearMonth(yId, mId){
  const now = new Date();
  const ySel = $(yId), mSel = $(mId);
  for(let y=now.getFullYear(); y>=2019; y--){
    const o = document.createElement('option'); o.value=y; o.textContent=y+'年'; ySel.appendChild(o);
  }
  for(let m=1; m<=12; m++){
    const o = document.createElement('option'); o.value=m; o.textContent=m+'月'; mSel.appendChild(o);
  }
  ySel.value = now.getFullYear();
  mSel.value = now.getMonth()+1;
}

// ---------------- 通用同步进度轮询 ----------------
function pollJob(jobId, tipId, onDone){
  fetch(`/api/sync_status?job_id=${encodeURIComponent(jobId)}`)
    .then(r=>r.json())
    .then(st=>{
      if(st.error){ setTip(tipId, '查询进度失败：'+st.error, 'err'); onDone(false); return; }
      if(!st.finished){
        setTip(tipId, `正在联网拉取日报：${st.done}/${st.total}（成功 ${st.fetched}，失败 ${st.failed}，当前：${st.current || '...'}）...`);
        setTimeout(()=>pollJob(jobId, tipId, onDone), 1500);
      }else{
        setTip(tipId, `拉取完成：共 ${st.total} 天，成功 ${st.fetched} 天，失败 ${st.failed} 天。`, 'ok');
        onDone(true);
      }
    })
    .catch(e=>{ setTip(tipId, '进度查询异常：'+e, 'err'); onDone(false); });
}

// ================= Tab 1: 按月日报 =================
function loadMonth(){
  const y = $('year-select').value, m = $('month-select').value;
  setTip('tip', `正在查询 ${y}年${m}月 本地日报缓存...`);
  fetch(`/api/month?year=${y}&month=${m}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('tip', '错误：'+d.error, 'err'); return; }
      const missTxt = d.missing_days > 0 ? `，缺失 ${d.missing_days} 天` : '，数据完整';
      setTip('tip', `${y}年${m}月：本机已缓存 ${d.fetched_days}/${d.total_days} 天${missTxt}`, d.fetched_days>0 ? 'ok' : '');
      renderMonthDaily(d);
    })
    .catch(e=> setTip('tip', '请求失败：'+e, 'err'));
}

function fmtRank(r){
  if(r===null || r===undefined || r==='') return '';
  if(r>=1 && r<=3) return `<span class="rank-badge rank-${r}">${r}</span>`;
  return `<strong>${r}</strong>`;
}

function renderMonthDaily(d){
  const days = d.days;
  let html = `<h3 class="table-title">${d.title}</h3>`;
  html += '<div class="table-scroll"><table class="daily-matrix"><thead><tr><th rowspan="2">序号</th><th rowspan="2">乡镇</th>';
  html += `<th class="pm25-h" colspan="${days.length}">PM2.5（μg/m³）</th>`;
  html += `<th class="pm10-h" colspan="${days.length}">PM10（μg/m³）</th></tr><tr>`;
  days.forEach(dd=>{ html += `<th class="pm25-h">${dd}</th>`; });
  days.forEach(dd=>{ html += `<th class="pm10-h">${dd}</th>`; });
  html += '</tr></thead><tbody>';
  d.rows.forEach(r=>{
    if(r.isCountyHead){
      html += `<tr class="county-h"><td colspan="${2 + days.length*2}">${r.name}</td></tr>`;
      return;
    }
    html += `<tr><td>${r.idx}</td><td class="left">${r.name}</td>`;
    r.pm25.forEach(v=>{ html += `<td>${v===0 ? '<span class="zero">0</span>' : v}</td>`; });
    r.pm10.forEach(v=>{ html += `<td>${v===0 ? '<span class="zero">0</span>' : v}</td>`; });
    html += '</tr>';
  });
  html += '</tbody></table></div>';
  $('result').innerHTML = html;
}

function syncMonth(force){
  const y = $('year-select').value, m = $('month-select').value;
  $('btn-fill').disabled = true;
  $('btn-force').disabled = true;
  setTip('tip', force ? `正在联网重拉 ${y}年${m}月...` : `正在补全 ${y}年${m}月 缺失日报...`);
  fetch(`/api/sync?year=${y}&month=${m}&force=${force?1:0}`, {method:'POST'})
    .then(r=>r.json())
    .then(job=>{
      if(job.error){ setTip('tip', '失败：'+job.error, 'err'); $('btn-fill').disabled=false; $('btn-force').disabled=false; return; }
      if(job.total === 0){ setTip('tip', `${y}年${m}月 无缺失日期需要拉取。`, 'ok'); $('btn-fill').disabled=false; $('btn-force').disabled=false; loadMonth(); return; }
      pollJob(job.job_id, 'tip', ()=>{ $('btn-fill').disabled=false; $('btn-force').disabled=false; loadMonth(); });
    })
    .catch(e=>{ setTip('tip', '请求异常：'+e, 'err'); $('btn-fill').disabled=false; $('btn-force').disabled=false; });
}

function triggerDownload(url, filename){
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(()=>a.remove(), 500);
}

function exportMonth(){
  const y = $('year-select').value, m = $('month-select').value;
  $('btn-export').disabled = true;
  setTip('tip', `正在生成 ${y}年${m}月 Excel...`);
  fetch(`/api/month_excel_save?year=${y}&month=${m}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('tip', '导出失败：'+d.error, 'err'); return; }
      const url = `/api/month_excel?year=${y}&month=${m}`;
      showDownloadTip('tip', url, d.filename);
      triggerDownload(url, d.filename);
    })
    .catch(e=> setTip('tip', '导出失败：'+e, 'err'))
    .finally(()=>{ $('btn-export').disabled = false; });
}

// ================= Tab 2: 月排名 =================
let lastMRData = null;

function loadMonthRanking(){
  const y = $('mr-year').value, m = $('mr-month').value;
  setTip('mr-tip', `正在计算 ${y}年${m}月 71乡镇月排名...`);
  fetch(`/api/month_ranking?year=${y}&month=${m}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('mr-tip', '错误：'+d.error, 'err'); return; }
      lastMRData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const missTxt = miss > 0 ? `（本月缺 ${d.missing_cur.length} 天，去年同月缺 ${d.missing_prev.length} 天）` : '（数据完整）';
      setTip('mr-tip', `${y}年${m}月：今年已统计 ${d.cur_days} 天，去年同月已统计 ${d.prev_days}/${d.prev_target_days} 天 ${missTxt}`, d.cur_days>0 ? 'ok' : '');
      renderMonthRanking();
    })
    .catch(e=> setTip('mr-tip', '请求失败：'+e, 'err'));
}

function renderMonthRanking(){
  if(!lastMRData) return;
  const d = lastMRData;
  const county = $('mr-county').value;
  const rows = county ? d.rows.filter(r=>r.county===county) : d.rows;
  let html = `<h3 class="table-title">${d.title}</h3>`;
  html += `<div class="table-scroll"><table><thead><tr>
    <th>最终排名</th><th>县区</th><th class="left">乡镇</th><th>综合分</th>
    <th>PM2.5均值</th><th>PM2.5绝对名次</th>
    <th>PM10均值</th><th>PM10绝对名次</th>
    <th>去年同月PM2.5</th><th>PM2.5改善率</th><th>PM2.5改善名次</th>
  </tr></thead><tbody>`;
  rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    html += `<tr${cls}>
      <td>${fmtRank(r.final_rank)}</td>
      <td>${r.county}</td>
      <td class="left">${r.name}</td>
      <td><strong>${fmtVal(r.score)}</strong></td>
      <td>${fmtVal(r.pm25)}</td><td>${fmtVal(r.rank_pm25)}</td>
      <td>${fmtVal(r.pm10)}</td><td>${fmtVal(r.rank_pm10)}</td>
      <td>${fmtVal(r.prev_pm25)}</td><td>${fmtImp(r.imp_pm25)}</td><td>${fmtVal(r.rank_imp_pm25)}</td>
    </tr>`;
  });
  html += '</tbody></table></div>';
  $('mr-result').innerHTML = html;
}

function syncMonthRanking(){
  const y = $('mr-year').value, m = $('mr-month').value;
  $('btn-mr-sync').disabled = true;
  setTip('mr-tip', `正在补全 ${y}年${m}月 及去年同月缺失日报...`);
  fetch(`/api/sync_month_ranking?year=${y}&month=${m}`, {method:'POST'})
    .then(r=>r.json())
    .then(job=>{
      if(job.error){ setTip('mr-tip', '失败：'+job.error, 'err'); $('btn-mr-sync').disabled=false; return; }
      if(job.total === 0){ setTip('mr-tip', '今年当月及去年同月数据均已完整。', 'ok'); $('btn-mr-sync').disabled=false; loadMonthRanking(); return; }
      pollJob(job.job_id, 'mr-tip', ()=>{ $('btn-mr-sync').disabled=false; loadMonthRanking(); });
    })
    .catch(e=>{ setTip('mr-tip', '请求异常：'+e, 'err'); $('btn-mr-sync').disabled=false; });
}

function exportMonthRanking(){
  const y = $('mr-year').value, m = $('mr-month').value;
  $('btn-mr-export').disabled = true;
  setTip('mr-tip', `正在生成 ${y}年${m}月 月排名 Excel...`);
  fetch(`/api/month_ranking_excel_save?year=${y}&month=${m}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('mr-tip', '导出失败：'+d.error, 'err'); return; }
      const url = `/api/month_ranking_excel?year=${y}&month=${m}`;
      showDownloadTip('mr-tip', url, d.filename);
      triggerDownload(url, d.filename);
    })
    .catch(e=> setTip('mr-tip', '导出失败：'+e, 'err'))
    .finally(()=>{ $('btn-mr-export').disabled = false; });
}

// ================= Tab 3: 周排名 =================
let lastWRData = null;

function initWeekYear(){
  const now = new Date();
  const ySel = $('wr-year');
  for(let y=now.getFullYear(); y>=2019; y--){
    const o = document.createElement('option'); o.value=y; o.textContent=y+'年'; ySel.appendChild(o);
  }
  ySel.value = now.getFullYear();
  loadYearWeeks(false);
}

function getSundayStr(offsetWeeks){
  const d = new Date();
  const day = d.getDay(); // 0=Sun, 1=Mon ... 6=Sat
  d.setDate(d.getDate() - day + offsetWeeks * 7);
  const y = d.getFullYear(), m = String(d.getMonth()+1).padStart(2,'0'), dd = String(d.getDate()).padStart(2,'0');
  return `${y}-${m}-${dd}`;
}

function loadYearWeeks(triggerLoad, targetSunday){
  const y = $('wr-year').value;
  fetch(`/api/year_weeks?year=${y}`)
    .then(r=>r.json())
    .then(weeks=>{
      const sel = $('wr-week');
      sel.innerHTML = '';
      const defSun = targetSunday || getSundayStr(-1);
      let matched = false;
      weeks.forEach(w=>{
        const o = document.createElement('option');
        o.value = w.start;
        o.textContent = w.label;
        if(w.start === defSun){ o.selected = true; matched = true; }
        sel.appendChild(o);
      });
      if(!matched && sel.options.length){
        sel.selectedIndex = sel.options.length - 1;
      }
      if(triggerLoad) loadWeekRanking();
    });
}

function selectQuickWeek(offsetWeeks){
  const sun = getSundayStr(offsetWeeks);
  const d = new Date(sun + 'T00:00:00');
  d.setDate(d.getDate() + 6);
  $('wr-year').value = d.getFullYear();
  loadYearWeeks(true, sun);
}

function loadWeekRanking(){
  const start = $('wr-week').value;
  if(!start) return;
  setTip('wr-tip', `正在计算 ${start} 所在自然周 71乡镇 PM2.5 周排名...`);
  fetch(`/api/week_ranking?start=${encodeURIComponent(start)}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('wr-tip', '错误：'+d.error, 'err'); return; }
      lastWRData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const missTxt = miss > 0 ? `（本周缺 ${d.missing_cur.length} 天，去年同日缺 ${d.missing_prev.length} 天）` : '（数据完整）';
      setTip('wr-tip', `${d.start} ~ ${d.end}（对比去年同日 ${d.prev_range}）：今年已统计 ${d.cur_days} 天，去年同日已统计 ${d.prev_days}/${d.prev_target_days} 天 ${missTxt}`, d.cur_days>0 ? 'ok' : '');
      renderWeekRanking();
    })
    .catch(e=> setTip('wr-tip', '请求失败：'+e, 'err'));
}

function renderWeekRanking(){
  if(!lastWRData) return;
  const d = lastWRData;
  const county = $('wr-county').value;
  const rows = county ? d.rows.filter(r=>r.county===county) : d.rows;
  let html = `<h3 class="table-title">${d.title}（对比去年同日：${d.prev_range}）</h3>`;
  html += `<div class="table-scroll"><table><thead><tr>
    <th>最终排名</th><th>县区</th><th class="left">乡镇</th><th>综合分</th>
    <th>本周PM2.5均值</th><th>PM2.5绝对名次</th>
    <th>去年同日PM2.5</th><th>PM2.5改善率</th><th>PM2.5改善名次</th>
  </tr></thead><tbody>`;
  rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    html += `<tr${cls}>
      <td>${fmtRank(r.final_rank)}</td>
      <td>${r.county}</td>
      <td class="left">${r.name}</td>
      <td><strong>${fmtVal(r.score)}</strong></td>
      <td>${fmtVal(r.pm25)}</td><td>${fmtVal(r.rank_pm25)}</td>
      <td>${fmtVal(r.prev_pm25)}</td><td>${fmtImp(r.imp_pm25)}</td><td>${fmtVal(r.rank_imp_pm25)}</td>
    </tr>`;
  });
  html += '</tbody></table></div>';
  $('wr-result').innerHTML = html;
}

function syncWeekRanking(){
  const start = $('wr-week').value;
  if(!start) return;
  $('btn-wr-sync').disabled = true;
  setTip('wr-tip', `正在补全 ${start} 所在周及去年同日缺失日报...`);
  fetch(`/api/sync_week_ranking?start=${encodeURIComponent(start)}`, {method:'POST'})
    .then(r=>r.json())
    .then(job=>{
      if(job.error){ setTip('wr-tip', '失败：'+job.error, 'err'); $('btn-wr-sync').disabled=false; return; }
      if(job.total === 0){ setTip('wr-tip', '该周及去年同日数据均已完整。', 'ok'); $('btn-wr-sync').disabled=false; loadWeekRanking(); return; }
      pollJob(job.job_id, 'wr-tip', ()=>{ $('btn-wr-sync').disabled=false; loadWeekRanking(); });
    })
    .catch(e=>{ setTip('wr-tip', '请求异常：'+e, 'err'); $('btn-wr-sync').disabled=false; });
}

function exportWeekRanking(){
  const start = $('wr-week').value;
  if(!start) return;
  $('btn-wr-export').disabled = true;
  setTip('wr-tip', `正在生成周排名 Excel...`);
  fetch(`/api/week_ranking_excel_save?start=${encodeURIComponent(start)}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('wr-tip', '导出失败：'+d.error, 'err'); return; }
      const url = `/api/week_ranking_excel?start=${encodeURIComponent(start)}`;
      showDownloadTip('wr-tip', url, d.filename);
      triggerDownload(url, d.filename);
    })
    .catch(e=> setTip('wr-tip', '导出失败：'+e, 'err'))
    .finally(()=>{ $('btn-wr-export').disabled = false; });
}

fillYearMonth('year-select', 'month-select');
fillYearMonth('mr-year', 'mr-month');
initWeekYear();
loadMonth();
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

    def _send_json(self, obj, status=200):
        self._send(json.dumps(obj, ensure_ascii=False), "application/json; charset=utf-8", status=status)

    def _send_xlsx(self, filename, content):
        fn_enc = quote(filename)
        self._send(
            content,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename=\"{fn_enc}\"; filename*=UTF-8''{fn_enc}"},
        )

    def _parse_ym(self, qs):
        try:
            y = int(qs.get("year", [""])[0])
            m = int(qs.get("month", [""])[0])
            if y < MIN_YEAR or y > datetime.date.today().year + 1 or m < 1 or m > 12:
                return None, None
            return y, m
        except Exception:
            return None, None

    def _parse_start(self, qs):
        s = qs.get("start", [""])[0].strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", s):
            return None
        try:
            datetime.datetime.strptime(s, "%Y-%m-%d")
            return s
        except Exception:
            return None

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            self._send(PAGE_HTML)
            return

        if path == "/api/whoami":
            self._send_json({"service": "city_ranking"})
            return

        if path == "/api/month":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            self._send_json(build_month_data(y, m))
            return

        if path == "/api/month_ranking":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            self._send_json(build_month_ranking_data(y, m))
            return

        if path == "/api/year_weeks":
            try:
                y = int(qs.get("year", [str(datetime.date.today().year)])[0])
                if y < MIN_YEAR or y > datetime.date.today().year + 1:
                    raise ValueError
            except Exception:
                self._send_json({"error": "年份参数错误"}, 400)
                return
            self._send_json(list_year_weeks(y))
            return

        if path == "/api/week_ranking":
            s = self._parse_start(qs)
            if not s:
                self._send_json({"error": "起始日期参数错误"}, 400)
                return
            self._send_json(build_week_ranking_data(s))
            return

        if path == "/api/sync_status":
            job_id = qs.get("job_id", [""])[0]
            with SYNC_LOCK:
                job = SYNC_JOBS.get(job_id)
                snap = dict(job) if job else None
            if not snap:
                self._send_json({"error": "任务不存在"}, 404)
                return
            self._send_json(snap)
            return

        if path == "/api/month_excel":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send("年月参数错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                _, filename, content = build_month_daily_xlsx(build_month_data(y, m))
                self._send_xlsx(filename, content)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        if path == "/api/month_ranking_excel":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send("年月参数错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                _, filename, content = build_month_ranking_xlsx(build_month_ranking_data(y, m))
                self._send_xlsx(filename, content)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        if path == "/api/week_ranking_excel":
            s = self._parse_start(qs)
            if not s:
                self._send("日期参数错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                _, filename, content = build_week_ranking_xlsx(build_week_ranking_data(s))
                self._send_xlsx(filename, content)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/api/sync":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            force = qs.get("force", ["0"])[0] in ("1", "true", "True")
            today = datetime.date.today()
            dates = month_dates(y, m)
            nd = len(dates)
            max_day = min(nd, today.day) if (y == today.year and m == today.month) else (0 if datetime.date(y, m, 1) > today else nd)
            targets = dates[:max_day] if force else [d for d in dates[:max_day] if load_day(d) is None]
            self._send_json(start_sync_dates(targets, force=force))
            return

        if path == "/api/sync_month_ranking":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            data = build_month_ranking_data(y, m)
            targets = list(data["missing_cur"]) + list(data["missing_prev"])
            self._send_json(start_sync_dates(targets, force=False))
            return

        if path == "/api/sync_week_ranking":
            s = self._parse_start(qs)
            if not s:
                self._send_json({"error": "日期参数错误"}, 400)
                return
            data = build_week_ranking_data(s)
            targets = list(data["missing_cur"]) + list(data["missing_prev"])
            self._send_json(start_sync_dates(targets, force=False))
            return

        if path == "/api/month_excel_save":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            try:
                out_path, filename, _ = build_month_daily_xlsx(build_month_data(y, m))
                self._send_json({"ok": True, "path": out_path, "filename": filename, "dir": CITY_EXCEL_OUT_DIR})
            except Exception as e:
                self._send_json({"error": str(e)}, 500)
            return

        if path == "/api/month_ranking_excel_save":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            try:
                out_path, filename, _ = build_month_ranking_xlsx(build_month_ranking_data(y, m))
                self._send_json({"ok": True, "path": out_path, "filename": filename, "dir": CITY_EXCEL_OUT_DIR})
            except Exception as e:
                self._send_json({"error": str(e)}, 500)
            return

        if path == "/api/week_ranking_excel_save":
            s = self._parse_start(qs)
            if not s:
                self._send_json({"error": "日期参数错误"}, 400)
                return
            try:
                out_path, filename, _ = build_week_ranking_xlsx(build_week_ranking_data(s))
                self._send_json({"ok": True, "path": out_path, "filename": filename, "dir": CITY_EXCEL_OUT_DIR})
            except Exception as e:
                self._send_json({"error": str(e)}, 500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)


# ================= 启动入口 =================
def _is_own_service(port):
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/whoami", timeout=1) as resp:
            info = json.loads(resp.read().decode("utf-8", errors="replace"))
            return info.get("service") == "city_ranking"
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
            print(f"全市乡镇空气日报与周月排名服务已在运行，直接打开：{url}")
            webbrowser.open(url)
            return

    port = find_free_port(PREFERRED_PORT)
    if port == 0:
        print("错误：无法找到可用端口")
        return

    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    url = f"http://127.0.0.1:{port}/"
    print("=" * 56)
    print(f"开封市乡镇空气日报数据 · 按月导出与周月排名已启动：{url}")
    print(f"覆盖 {len(ALL_STATIONS)} 个乡镇（固定顺序），可选 {MIN_YEAR} 年至今")
    lan_ip = get_lan_ip()
    if lan_ip:
        print(f"局域网访问地址：http://{lan_ip}:{port}/")
    print(f"Excel 保存目录：{CITY_EXCEL_OUT_DIR}")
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
