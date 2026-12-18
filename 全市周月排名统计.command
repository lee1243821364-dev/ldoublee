#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
开封市乡镇空气日报数据 · 按月导出与周月排名（端口 8090）
================================================================
单文件 Python + 内置 ThreadingHTTPServer + 网页
数据范围：开封市 71 个乡镇（固定顺序）
功能：
  1. 按月日报：选某年某月，展示去年与今年每日 PM2.5（含两年均值）与今年每日 PM10（含均值），支持补全与导出 3-Sheet Excel
  2. 月排名（71乡镇）：PM10绝对值排名×0.4 + PM2.5绝对值排名×0.4 + 同期PM2.5变化率(今年/去年)排名×0.2，支持导出 3-Sheet Excel
  3. 周排名（71乡镇）：按今年自然周（周日~周六）对比去年同月同日，同一公式计算并支持导出 3-Sheet Excel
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
import sys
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
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)
from access_guard import AccessGuard
CITY_DAILY_DIR = os.path.join(BASE_DIR, "全市日报数据")
CITY_EXCEL_OUT_DIR = os.path.join(BASE_DIR, "全市月报Excel")

for _d in (CITY_DAILY_DIR, CITY_EXCEL_OUT_DIR):
    os.makedirs(_d, exist_ok=True)

GUARD = AccessGuard(BASE_DIR, site_name="全市周月排名统计")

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
    """转整数；0 / 空 / 非正数 一律视为 0（缺测当天填 0）。"""
    if value is None or value == "":
        return 0
    try:
        num = float(value)
        return int(round(num)) if num > 0 else 0
    except Exception:
        return 0


def days_in_month(year, month):
    if month == 12:
        return 31
    return (datetime.date(year, month + 1, 1) - datetime.date(year, month, 1)).days


def month_date_objs(year, month):
    nd = days_in_month(year, month)
    return [datetime.date(year, month, d) for d in range(1, nd + 1)]


def same_md_last_year(dt):
    """去年同月同日；若为闰年 2/29 且去年无 2/29 则返回 None。"""
    try:
        return datetime.date(dt.year - 1, dt.month, dt.day)
    except ValueError:
        return None


def list_year_weeks(year):
    """返回某年所有自然周（周日为第一天，周日~周六）。"""
    jan1 = datetime.date(year, 1, 1)
    dec31 = datetime.date(year, 12, 31)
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


def calc_excel_avg(vals):
    """与 Excel =AVERAGE(...) 完全一致：跳过空白(None)，包含 0，保留完整浮点精度。"""
    valid = [v for v in vals if v is not None]
    if not valid:
        return None
    return sum(valid) / len(valid)


def calc_comp_rank(value_map, ascending=True):
    """与 Excel RANK(..., 1) 一致：标准竞争排名（1, 1, 3...），None 不参与排名。"""
    valid = [(k, v) for k, v in value_map.items() if v is not None]
    valid.sort(key=lambda x: x[1], reverse=not ascending)
    ranks = {}
    prev_val = None
    prev_rank = 0
    for idx, (k, v) in enumerate(valid, start=1):
        if prev_val is not None and abs(v - prev_val) < 1e-11:
            ranks[k] = prev_rank
        else:
            ranks[k] = idx
            prev_rank = idx
            prev_val = v
    return ranks


def calc_ratio(cur_val, prev_val):
    """同期对比变化率 = 今年均值 / 去年均值（如 20.2 / 61.57 ≈ 33%，越小越靠前）。"""
    if cur_val is None or prev_val is None or prev_val <= 0:
        return None
    return cur_val / prev_val


def excel_round_half_up(num):
    """按 Excel 常规整数显示四舍五入（0.5 向上取整）。"""
    if num is None:
        return None
    return int(num + 0.5) if num >= 0 else -int(-num + 0.5)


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


def latest_publishable_day(now=None):
    """日报于次日 09:00 后才发布前一日数据：09:00 前截止前天，09:00 及之后截止昨天。"""
    now = now or datetime.datetime.now()
    if now.hour >= 9:
        return now.date() - datetime.timedelta(days=1)
    return now.date() - datetime.timedelta(days=2)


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


def day_has_missing(day_dict):
    if not isinstance(day_dict, dict) or not day_dict:
        return True
    for st in ALL_STATIONS:
        item = day_dict.get(st["mn"]) or {}
        if to_int_zero(item.get("pm25")) <= 0 or to_int_zero(item.get("pm10")) <= 0:
            return True
    return False


def fetch_and_save_day(date_str, force=False):
    existing = load_day(date_str)
    if date_str > latest_publishable_day().strftime("%Y-%m-%d"):
        return existing
    if existing:
        if not force:
            return existing
        if not day_has_missing(existing):
            return existing
    records = fetch_day_report_from_server(date_str, retries=2)
    if not records:
        return existing
    by_mn = {str(r.get("MN", "")).strip(): r for r in records if str(r.get("MN", "")).strip()}
    result = {}
    valid = 0
    for st in ALL_STATIONS:
        mn = st["mn"]
        old_item = existing.get(mn, {}) if isinstance(existing, dict) else {}
        old_p25 = to_int_zero(old_item.get("pm25"))
        old_p10 = to_int_zero(old_item.get("pm10"))
        rec = by_mn.get(mn)
        p25 = old_p25 if old_p25 > 0 else (to_int_zero(rec.get("PM25_24H")) if rec else 0)
        p10 = old_p10 if old_p10 > 0 else (to_int_zero(rec.get("PM10_24H")) if rec else 0)
        if p25 > 0 or p10 > 0:
            valid += 1
        result[mn] = {"pm25": p25, "pm10": p10}
    if valid > 0:
        if existing is None or result != existing:
            save_day(date_str, result)
        return result
    return existing


# ================= 核心计算引擎（月/周完全统一） =================
def build_period_data(cur_dts, prev_dts, cur_year, prev_year, period_label, rank_sheet_name):
    """
    统一构造某个统计周期（整月或自然周）的全部数据：
      - pm25_daily: 去年每日 + 今年每日 + 今年均值 + 去年均值
      - pm10_daily: 今年每日 + 今年均值
      - ranking: 71 乡镇排名（PM10绝对值排序*0.4 + PM2.5绝对值排序*0.4 + 同期PM2.5对比[今年/去年]排序*0.2）
    """
    cutoff = latest_publishable_day()

    cur_map = {}
    missing_cur = []
    for dt in cur_dts:
        ds = dt.strftime("%Y-%m-%d")
        cached = load_day(ds)
        if cached:
            cur_map[ds] = cached
        elif dt <= cutoff:
            missing_cur.append(ds)

    prev_map = {}
    missing_prev = []
    for pdt in prev_dts:
        if pdt is None:
            continue
        pds = pdt.strftime("%Y-%m-%d")
        cached = load_day(pds)
        if cached:
            prev_map[pds] = cached
        elif pdt <= cutoff:
            missing_prev.append(pds)

    cur_date_strs = [dt.strftime("%Y-%m-%d") for dt in cur_dts]
    prev_date_strs = [pdt.strftime("%Y-%m-%d") if pdt else None for pdt in prev_dts]

    pm25_daily_rows = []
    pm10_daily_rows = []

    cur_pm25_raw = {}
    cur_pm10_raw = {}
    prev_pm25_raw = {}
    ratio_raw = {}

    for idx, st in enumerate(ALL_STATIONS, start=1):
        mn = st["mn"]
        is_self = mn == SELF_MN

        p25_prev_vals = [
            to_int_zero(prev_map[pds].get(mn, {}).get("pm25")) if (pds and pds in prev_map) else None
            for pds in prev_date_strs
        ]
        p25_cur_vals = [
            to_int_zero(cur_map[ds].get(mn, {}).get("pm25")) if ds in cur_map else None
            for ds in cur_date_strs
        ]
        p10_cur_vals = [
            to_int_zero(cur_map[ds].get(mn, {}).get("pm10")) if ds in cur_map else None
            for ds in cur_date_strs
        ]

        c25_avg = calc_excel_avg(p25_cur_vals)
        p25_avg = calc_excel_avg(p25_prev_vals)
        c10_avg = calc_excel_avg(p10_cur_vals)

        cur_pm25_raw[mn] = c25_avg
        cur_pm10_raw[mn] = c10_avg
        prev_pm25_raw[mn] = p25_avg
        ratio_raw[mn] = calc_ratio(c25_avg, p25_avg)

        pm25_daily_rows.append({
            "idx": idx,
            "mn": mn,
            "county": st["county"],
            "name": st["name"],
            "is_self": is_self,
            "prev_vals": p25_prev_vals,
            "cur_vals": p25_cur_vals,
            "cur_avg": round(c25_avg, 2) if c25_avg is not None else None,
            "cur_avg_int": excel_round_half_up(c25_avg),
            "prev_avg": round(p25_avg, 2) if p25_avg is not None else None,
            "prev_avg_int": excel_round_half_up(p25_avg),
        })

        pm10_daily_rows.append({
            "idx": idx,
            "mn": mn,
            "county": st["county"],
            "name": st["name"],
            "is_self": is_self,
            "cur_vals": p10_cur_vals,
            "cur_avg": round(c10_avg, 2) if c10_avg is not None else None,
            "cur_avg_int": excel_round_half_up(c10_avg),
        })

    # 竞争排名（升序：数值越小排第 1）
    r_pm10 = calc_comp_rank(cur_pm10_raw, ascending=True)
    r_pm25 = calc_comp_rank(cur_pm25_raw, ascending=True)
    r_ratio = calc_comp_rank(ratio_raw, ascending=True)

    scores = {}
    for st in ALL_STATIONS:
        mn = st["mn"]
        a10 = r_pm10.get(mn)
        a25 = r_pm25.get(mn)
        ar = r_ratio.get(mn)
        if a10 is not None and a25 is not None and ar is not None:
            scores[mn] = round(a10 * 0.4 + a25 * 0.4 + ar * 0.2, 2)
        elif a10 is not None and a25 is not None:
            scores[mn] = round((a10 * 0.4 + a25 * 0.4) / 0.8, 2)
        else:
            scores[mn] = None

    r_final = calc_comp_rank(scores, ascending=True)

    ranking_rows = []
    for idx, st in enumerate(ALL_STATIONS, start=1):
        mn = st["mn"]
        c10 = cur_pm10_raw[mn]
        c25 = cur_pm25_raw[mn]
        p25 = prev_pm25_raw[mn]
        rt = ratio_raw[mn]
        ranking_rows.append({
            "idx": idx,
            "mn": mn,
            "county": st["county"],
            "name": st["name"],
            "is_self": mn == SELF_MN,
            "pm10": round(c10, 2) if c10 is not None else None,
            "pm10_1dp": round(c10, 1) if c10 is not None else None,
            "rank_pm10": r_pm10.get(mn),
            "pm25": round(c25, 2) if c25 is not None else None,
            "pm25_1dp": round(c25, 1) if c25 is not None else None,
            "rank_pm25": r_pm25.get(mn),
            "prev_pm25": round(p25, 2) if p25 is not None else None,
            "prev_pm25_1dp": round(p25, 1) if p25 is not None else None,
            "ratio": rt,
            "ratio_pct": excel_round_half_up(rt * 100) if rt is not None else None,
            "rank_ratio": r_ratio.get(mn),
            "score": scores[mn],
            "final_rank": r_final.get(mn),
        })

    return {
        "cur_year": cur_year,
        "prev_year": prev_year,
        "cur_yy": f"{cur_year % 100:02d}",
        "prev_yy": f"{prev_year % 100:02d}",
        "period_label": period_label,
        "rank_sheet_name": rank_sheet_name,
        "cur_dates": cur_date_strs,
        "prev_dates": [d for d in prev_date_strs if d is not None],
        "cur_date_labels": [f"{dt.month}/{dt.day}" for dt in cur_dts],
        "prev_date_labels": [f"{pdt.month}/{pdt.day}" for pdt in prev_dts if pdt is not None],
        "cur_days": len(cur_map),
        "total_cur_days": len(cur_dts),
        "prev_days": len(prev_map),
        "total_prev_days": len([p for p in prev_dts if p is not None]),
        "missing_cur": missing_cur,
        "missing_prev": missing_prev,
        "latest_publishable_date": cutoff.strftime("%Y-%m-%d"),
        "pm25_daily": pm25_daily_rows,
        "pm10_daily": pm10_daily_rows,
        "ranking": ranking_rows,
    }


def build_month_period(year, month):
    cur_dts = month_date_objs(year, month)
    prev_dts = month_date_objs(year - 1, month)
    label = f"{year-1}/{year}年 {month}月"
    data = build_period_data(cur_dts, prev_dts, year, year - 1, label, "月排名")
    data["year"] = year
    data["month"] = month
    data["title"] = f"开封市71乡镇 {year}年{month}月 空气质量月报与月排名"
    return data


def build_week_period(start_str):
    cur_dts = week_dates_from_start(start_str)
    prev_dts = [same_md_last_year(dt) for dt in cur_dts]
    mon = cur_dts[0]
    sun = cur_dts[-1]
    prev_valid = [p for p in prev_dts if p is not None]
    label = f"{mon.year-1}/{mon.year}年 {mon.month}月{mon.day}日~{sun.month}月{sun.day}日"
    data = build_period_data(cur_dts, prev_valid, mon.year, mon.year - 1, label, "周排名")
    data["start"] = mon.strftime("%Y-%m-%d")
    data["end"] = sun.strftime("%Y-%m-%d")
    data["prev_range"] = f"{prev_valid[0].strftime('%Y-%m-%d')} ~ {prev_valid[-1].strftime('%Y-%m-%d')}" if prev_valid else ""
    data["title"] = f"开封市71乡镇 {mon.strftime('%Y-%m-%d')} ~ {sun.strftime('%Y-%m-%d')} 周报与周排名"
    return data


# ================= 3-Sheet 带动态公式 Excel 导出 =================
def build_period_workbook_xlsx(data, filename):
    """
    生成完全符合模板的三 Sheet 可编辑 Excel：
      Sheet 1: PM2.5日报（序号、县区、乡镇、去年日期、今年日期、今年均值、去年均值）
      Sheet 2: PM10日报（序号、县区、乡镇、今年日期、均值）
      Sheet 3: 月排名 / 周排名（VLOOKUP + RANK + 0% + E*0.4+G*0.4+J*0.2 + RANK）
    """
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")

    title_fill = PatternFill("solid", fgColor="2F5597")
    title_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=13)
    hdr_fill = PatternFill("solid", fgColor="4472C4")
    hdr_font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
    sub_fill = PatternFill("solid", fgColor="D9E2F3")
    sub_font = Font(name="Microsoft YaHei", bold=True, color="1F3864", size=10)
    self_fill = PatternFill("solid", fgColor="9BBB59")
    self_font = Font(name="Microsoft YaHei", bold=True, color="000000", size=10)
    norm_font = Font(name="Microsoft YaHei", size=10)

    prev_dates = [datetime.datetime.strptime(d, "%Y-%m-%d").date() for d in data["prev_dates"]]
    cur_dates = [datetime.datetime.strptime(d, "%Y-%m-%d").date() for d in data["cur_dates"]]
    n_prev = len(prev_dates)
    n_cur = len(cur_dates)

    # ---------- Sheet 1: PM2.5日报 ----------
    ws1 = wb.active
    ws1.title = "PM2.5日报"

    prev_start_col = 4
    prev_end_col = 3 + n_prev
    cur_start_col = prev_end_col + 1
    cur_end_col = prev_end_col + n_cur
    cur_avg_col = cur_end_col + 1
    prev_avg_col = cur_avg_col + 1

    prev_start_let = get_column_letter(prev_start_col)
    prev_end_let = get_column_letter(prev_end_col)
    cur_start_let = get_column_letter(cur_start_col)
    cur_end_let = get_column_letter(cur_end_col)
    cur_avg_let = get_column_letter(cur_avg_col)
    prev_avg_let = get_column_letter(prev_avg_col)

    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=prev_avg_col)
    t1 = ws1.cell(row=1, column=1, value=f"乡镇 PM2.5 日报数据（{data['period_label']}）")
    t1.font = title_font
    t1.fill = title_fill
    t1.alignment = center
    ws1.row_dimensions[1].height = 28

    for ci, label in ((1, "序号"), (2, "县区"), (3, "乡镇")):
        ws1.merge_cells(start_row=2, start_column=ci, end_row=3, end_column=ci)
        c = ws1.cell(row=2, column=ci, value=label)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        ws1.cell(row=2, column=ci).border = border
        ws1.cell(row=3, column=ci).border = border

    if n_prev > 0:
        ws1.merge_cells(start_row=2, start_column=prev_start_col, end_row=2, end_column=prev_end_col)
        c = ws1.cell(row=2, column=prev_start_col, value=f"{data['prev_year']}年")
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        for ci in range(prev_start_col, prev_end_col + 1):
            ws1.cell(row=2, column=ci).fill = hdr_fill
            ws1.cell(row=2, column=ci).border = border

    if n_cur > 0:
        ws1.merge_cells(start_row=2, start_column=cur_start_col, end_row=2, end_column=cur_end_col)
        c = ws1.cell(row=2, column=cur_start_col, value=f"{data['cur_year']}年")
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        for ci in range(cur_start_col, cur_end_col + 1):
            ws1.cell(row=2, column=ci).fill = hdr_fill
            ws1.cell(row=2, column=ci).border = border

    for ci, label in ((cur_avg_col, f"{data['cur_yy']}均值"), (prev_avg_col, f"{data['prev_yy']}均值")):
        c2 = ws1.cell(row=2, column=ci, value="")
        c2.fill = hdr_fill
        c2.border = border
        c3 = ws1.cell(row=3, column=ci, value=label)
        c3.font = sub_font
        c3.fill = sub_fill
        c3.alignment = center
        c3.border = border

    for i, dt in enumerate(prev_dates):
        c = ws1.cell(row=3, column=prev_start_col + i, value=dt)
        c.number_format = "m/d/yyyy"
        c.font = sub_font
        c.fill = sub_fill
        c.alignment = center
        c.border = border

    for i, dt in enumerate(cur_dates):
        c = ws1.cell(row=3, column=cur_start_col + i, value=dt)
        c.number_format = "m/d/yyyy"
        c.font = sub_font
        c.fill = sub_fill
        c.alignment = center
        c.border = border

    ws1.row_dimensions[2].height = 22
    ws1.row_dimensions[3].height = 22

    for ri, row in enumerate(data["pm25_daily"], start=4):
        ws1.row_dimensions[ri].height = 19
        is_self = row["is_self"]
        f_use = self_font if is_self else norm_font

        c1 = ws1.cell(row=ri, column=1, value=row["idx"])
        c2 = ws1.cell(row=ri, column=2, value=row["county"])
        c3 = ws1.cell(row=ri, column=3, value=row["name"])
        for c, al in ((c1, center), (c2, center), (c3, left)):
            c.font = f_use
            c.alignment = al
            c.border = border
            if is_self:
                c.fill = self_fill

        for i, v in enumerate(row["prev_vals"]):
            c = ws1.cell(row=ri, column=prev_start_col + i, value=v if v is not None else None)
            c.font = f_use
            c.alignment = center
            c.border = border
            if is_self:
                c.fill = self_fill

        for i, v in enumerate(row["cur_vals"]):
            c = ws1.cell(row=ri, column=cur_start_col + i, value=v if v is not None else None)
            c.font = f_use
            c.alignment = center
            c.border = border
            if is_self:
                c.fill = self_fill

        c_cavg = ws1.cell(row=ri, column=cur_avg_col, value=f'=IF(COUNT({cur_start_let}{ri}:{cur_end_let}{ri})=0,"",AVERAGE({cur_start_let}{ri}:{cur_end_let}{ri}))')
        c_cavg.number_format = "0_ "
        c_cavg.font = f_use
        c_cavg.alignment = center
        c_cavg.border = border
        if is_self:
            c_cavg.fill = self_fill

        c_pavg = ws1.cell(row=ri, column=prev_avg_col, value=f'=IF(COUNT({prev_start_let}{ri}:{prev_end_let}{ri})=0,"",AVERAGE({prev_start_let}{ri}:{prev_end_let}{ri}))' if n_prev > 0 else "")
        c_pavg.number_format = "0_ "
        c_pavg.font = f_use
        c_pavg.alignment = center
        c_pavg.border = border
        if is_self:
            c_pavg.fill = self_fill

    ws1.column_dimensions["A"].width = 6
    ws1.column_dimensions["B"].width = 9
    ws1.column_dimensions["C"].width = 14
    for ci in range(4, prev_avg_col + 1):
        ws1.column_dimensions[get_column_letter(ci)].width = 10.5 if ci < cur_avg_col else 8.5
    ws1.freeze_panes = "D4"

    # ---------- Sheet 2: PM10日报 ----------
    ws2 = wb.create_sheet(title="PM10日报")
    p10_start_col = 4
    p10_end_col = 3 + n_cur
    p10_avg_col = p10_end_col + 1
    p10_start_let = get_column_letter(p10_start_col)
    p10_end_let = get_column_letter(p10_end_col)
    p10_avg_let = get_column_letter(p10_avg_col)

    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=p10_avg_col)
    t2 = ws2.cell(row=1, column=1, value=f"乡镇 PM10 日报数据（{data['period_label']}）")
    t2.font = title_font
    t2.fill = title_fill
    t2.alignment = center
    ws2.row_dimensions[1].height = 28

    for ci, label in ((1, "序号"), (2, "县区"), (3, "乡镇")):
        ws2.merge_cells(start_row=2, start_column=ci, end_row=3, end_column=ci)
        c = ws2.cell(row=2, column=ci, value=label)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        ws2.cell(row=2, column=ci).border = border
        ws2.cell(row=3, column=ci).border = border

    ws2.merge_cells(start_row=2, start_column=p10_start_col, end_row=2, end_column=p10_end_col)
    c_yr = ws2.cell(row=2, column=p10_start_col, value=f"{data['cur_year']}年")
    c_yr.font = hdr_font
    c_yr.fill = hdr_fill
    c_yr.alignment = center
    for ci in range(p10_start_col, p10_end_col + 1):
        ws2.cell(row=2, column=ci).fill = hdr_fill
        ws2.cell(row=2, column=ci).border = border

    ws2.cell(row=2, column=p10_avg_col, value="").fill = hdr_fill
    ws2.cell(row=2, column=p10_avg_col).border = border
    c_mhdr = ws2.cell(row=3, column=p10_avg_col, value="均值")
    c_mhdr.font = sub_font
    c_mhdr.fill = sub_fill
    c_mhdr.alignment = center
    c_mhdr.border = border

    for i, dt in enumerate(cur_dates):
        c = ws2.cell(row=3, column=p10_start_col + i, value=dt)
        c.number_format = "m/d/yyyy"
        c.font = sub_font
        c.fill = sub_fill
        c.alignment = center
        c.border = border

    ws2.row_dimensions[2].height = 22
    ws2.row_dimensions[3].height = 22

    for ri, row in enumerate(data["pm10_daily"], start=4):
        ws2.row_dimensions[ri].height = 19
        is_self = row["is_self"]
        f_use = self_font if is_self else norm_font

        c1 = ws2.cell(row=ri, column=1, value=row["idx"])
        c2 = ws2.cell(row=ri, column=2, value=row["county"])
        c3 = ws2.cell(row=ri, column=3, value=row["name"])
        for c, al in ((c1, center), (c2, center), (c3, left)):
            c.font = f_use
            c.alignment = al
            c.border = border
            if is_self:
                c.fill = self_fill

        for i, v in enumerate(row["cur_vals"]):
            c = ws2.cell(row=ri, column=p10_start_col + i, value=v if v is not None else None)
            c.font = f_use
            c.alignment = center
            c.border = border
            if is_self:
                c.fill = self_fill

        c_avg = ws2.cell(row=ri, column=p10_avg_col, value=f'=IF(COUNT({p10_start_let}{ri}:{p10_end_let}{ri})=0,"",AVERAGE({p10_start_let}{ri}:{p10_end_let}{ri}))')
        c_avg.number_format = "0_ "
        c_avg.font = f_use
        c_avg.alignment = center
        c_avg.border = border
        if is_self:
            c_avg.fill = self_fill

    ws2.column_dimensions["A"].width = 6
    ws2.column_dimensions["B"].width = 9
    ws2.column_dimensions["C"].width = 14
    for ci in range(4, p10_avg_col + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 10.5 if ci < p10_avg_col else 8.5
    ws2.freeze_panes = "D4"

    # ---------- Sheet 3: 月排名 / 周排名 ----------
    ws3 = wb.create_sheet(title=data["rank_sheet_name"])
    for ci, label in ((1, "序号"), (2, "县区"), (3, "乡镇"), (11, "得分"), (12, "排名")):
        ws3.merge_cells(start_row=1, start_column=ci, end_row=2, end_column=ci)
        c = ws3.cell(row=1, column=ci, value=label)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        ws3.cell(row=1, column=ci).border = border
        ws3.cell(row=2, column=ci).border = border

    ws3.merge_cells("D1:E1")
    ws3.merge_cells("F1:G1")
    ws3.merge_cells("I1:J1")

    top_groups = [
        (4, f"{data['cur_year']}年PM10", "绝对值", "排序"),
        (6, f"{data['cur_year']}年PM2.5", "绝对值", "排序"),
        (9, "同期PM2.5对比", "变化率", "排序"),
    ]
    for start_c, top_title, sub1, sub2 in top_groups:
        ct = ws3.cell(row=1, column=start_c, value=top_title)
        ct.font = hdr_font
        ct.fill = hdr_fill
        ct.alignment = center
        ws3.cell(row=1, column=start_c).border = border
        ws3.cell(row=1, column=start_c + 1).fill = hdr_fill
        ws3.cell(row=1, column=start_c + 1).border = border
        for offset, sub_label in ((0, sub1), (1, sub2)):
            cs = ws3.cell(row=2, column=start_c + offset, value=sub_label)
            cs.font = sub_font
            cs.fill = sub_fill
            cs.alignment = center
            cs.border = border

    ch1 = ws3.cell(row=1, column=8, value=f"{data['prev_year']}年PM2.5")
    ch1.font = hdr_font
    ch1.fill = hdr_fill
    ch1.alignment = center
    ch1.border = border
    ch2 = ws3.cell(row=2, column=8, value="绝对值")
    ch2.font = sub_font
    ch2.fill = sub_fill
    ch2.alignment = center
    ch2.border = border

    ws3.row_dimensions[1].height = 24
    ws3.row_dimensions[2].height = 22

    # VLOOKUP 偏移量（从 C 列起算：C=1）
    pm10_vlookup_offset = p10_avg_col - 2
    pm25_cur_vlookup_offset = cur_avg_col - 2
    pm25_prev_vlookup_offset = prev_avg_col - 2

    for ri, row in enumerate(data["ranking"], start=3):
        ws3.row_dimensions[ri].height = 20
        is_self = row["is_self"]
        f_use = self_font if is_self else norm_font

        formulas_row = [
            row["idx"],
            row["county"],
            row["name"],
            f"=VLOOKUP(C{ri},'PM10日报'!C:{p10_avg_let},{pm10_vlookup_offset},0)",
            f'=IF(D{ri}="","",RANK(D{ri},$D$3:$D$73,1))',
            f"=VLOOKUP(C{ri},'PM2.5日报'!C:{cur_avg_let},{pm25_cur_vlookup_offset},0)",
            f'=IF(F{ri}="","",RANK(F{ri},$F$3:$F$73,1))',
            f"=VLOOKUP(C{ri},'PM2.5日报'!C:{prev_avg_let},{pm25_prev_vlookup_offset},0)" if n_prev > 0 else "",
            f'=IF(OR(F{ri}="",H{ri}="",H{ri}=0),"",F{ri}/H{ri})',
            f'=IF(I{ri}="","",RANK(I{ri},$I$3:$I$73,1))',
            f'=IF(OR(E{ri}="",G{ri}=""),"",IF(J{ri}="",(E{ri}*0.4+G{ri}*0.4)/0.8,E{ri}*0.4+G{ri}*0.4+J{ri}*0.2))',
            f'=IF(K{ri}="","",RANK(K{ri},$K$3:$K$73,1))',
        ]
        for ci, val in enumerate(formulas_row, start=1):
            c = ws3.cell(row=ri, column=ci, value=val)
            c.font = f_use
            c.alignment = left if ci == 3 else center
            c.border = border
            if is_self:
                c.fill = self_fill
            if ci in (4, 6, 8, 11):
                c.number_format = "0.0"
            elif ci == 9:
                c.number_format = "0%"

    for ci, w in enumerate([6, 9, 14, 10, 7, 10, 7, 12, 9, 7, 8, 8], start=1):
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.freeze_panes = "D3"

    out_path = os.path.join(CITY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)
    buf = BytesIO()
    wb.save(buf)
    return out_path, filename, buf.getvalue()


# ================= 后台联网同步 =================
def start_sync_dates(targets, force=False):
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
  --self-bg:#dcfce7;
  --self-text:#14532d;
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
.wrap{max-width:1540px;margin:0 auto;padding:20px 20px 44px}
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
.card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);box-shadow:0 2px 10px rgba(15,23,42,.04);padding:16px;margin-bottom:18px}
.table-title{margin:0 0 12px;font-size:15.5px;font-weight:700;color:var(--navy);display:flex;align-items:center;gap:8px}
.table-title::before{content:"";width:4px;height:15px;border-radius:2px;background:var(--primary)}
.table-scroll{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--border);border-radius:10px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:12.5px;font-variant-numeric:tabular-nums}
th,td{border-right:1px solid #e2e8f0;border-bottom:1px solid #e2e8f0;padding:7px 7px;text-align:center;white-space:nowrap}
th:last-child,td:last-child{border-right:none}
tbody tr:last-child td{border-bottom:none}
th{background:#f1f5f9;font-weight:600;color:#1e293b}
th.grp-h{background:#1e40af;color:#fff;font-weight:700}
th.sub-h{background:#dbeafe;color:#1e3a8a;font-weight:600}
.sticky-3 th:nth-child(1),.sticky-3 td:nth-child(1){position:sticky;left:0;z-index:3;min-width:44px;background:#fff}
.sticky-3 th:nth-child(2),.sticky-3 td:nth-child(2){position:sticky;left:44px;z-index:3;min-width:68px;background:#fff}
.sticky-3 th:nth-child(3),.sticky-3 td:nth-child(3){position:sticky;left:112px;z-index:3;min-width:112px;background:#fff;box-shadow:2px 0 6px rgba(15,23,42,.06)}
.sticky-3 thead th:nth-child(1),.sticky-3 thead th:nth-child(2),.sticky-3 thead th:nth-child(3){z-index:5;background:#1e40af;color:#fff}
.rank-tbl thead tr:first-child th:nth-child(1),.rank-tbl thead tr:first-child th:nth-child(2),.rank-tbl thead tr:first-child th:nth-child(3){z-index:5;background:#1e40af;color:#fff}
tbody tr:nth-child(even) td{background:#fafcff}
tbody tr:hover td{background:#eff6ff}
tr.self-row td{background:var(--self-bg)!important;color:var(--self-text);font-weight:700}
td.left,th.left{text-align:left;padding-left:10px}
.zero{color:#94a3b8}
.avg-col{background:#f8fafc!important;font-weight:700;color:#0f2942}
tr.self-row td.avg-col{background:#bbf7d0!important}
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
  .card{padding:12px;border-radius:12px}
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
      <label for="daily-county">县区筛选：</label>
      <select id="daily-county" onchange="renderMonthDaily()">
        <option value="">全市71乡镇</option>
        <option value="杞县">杞县</option>
        <option value="通许县">通许县</option>
        <option value="尉氏县">尉氏县</option>
        <option value="祥符区">祥符区</option>
        <option value="兰考县">兰考县</option>
      </select>
      <button class="btn" onclick="loadMonth()">查询</button>
      <button class="btn sec" id="btn-fill" onclick="syncMonth(false)">补全缺失日期（含去年同月）</button>
      <button class="btn sec" id="btn-force" onclick="syncMonth(true)">补拉缺测站点</button>
      <button class="btn green" id="btn-export" onclick="exportMonth()">导出该月Excel</button>
      <div class="tip" id="tip"></div>
    </div>
    <div id="result"></div>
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
      <label for="mr-sort">显示顺序：</label>
      <select id="mr-sort" onchange="renderMonthRanking()">
        <option value="idx">按乡镇顺序 (1~71)</option>
        <option value="rank">按最终排名 (第1名起)</option>
      </select>
      <button class="btn" onclick="loadMonthRanking()">查询</button>
      <button class="btn sec" id="btn-mr-sync" onclick="syncMonthRanking()">补全缺失数据（含去年同期）</button>
      <button class="btn green" id="btn-mr-export" onclick="exportMonthRanking()">导出月排名Excel</button>
      <div class="tip" id="mr-tip"></div>
    </div>
    <div id="mr-result"><div class="card"><div class="empty">请选择年月并点击「查询」</div></div></div>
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
      <label for="wr-sort">显示顺序：</label>
      <select id="wr-sort" onchange="renderWeekRanking()">
        <option value="idx">按乡镇顺序 (1~71)</option>
        <option value="rank">按最终排名 (第1名起)</option>
      </select>
      <button class="btn" onclick="loadWeekRanking()">查询</button>
      <button class="btn sec" id="btn-wr-sync" onclick="syncWeekRanking()">补全缺失数据（含去年同日）</button>
      <button class="btn green" id="btn-wr-export" onclick="exportWeekRanking()">导出周排名Excel</button>
      <div class="tip" id="wr-tip"></div>
    </div>
    <div id="wr-result"><div class="card"><div class="empty">请选择自然周并点击「查询」</div></div></div>
  </div>
</div>

<script>
const $ = id => document.getElementById(id);
function fmtVal(v){ return (v===null || v===undefined || v==='') ? '' : v; }
function fmtRank(r){
  if(r===null || r===undefined || r==='') return '';
  if(r>=1 && r<=3) return `<span class="rank-badge rank-${r}">${r}</span>`;
  return `<strong>${r}</strong>`;
}
function fmtRatio(pct){
  if(pct===null || pct===undefined) return '';
  const cls = pct <= 100 ? 'good' : 'bad';
  return `<span class="${cls}">${pct}%</span>`;
}
function setTip(elId, msg, cls=''){
  const el = $(elId);
  el.textContent = msg;
  el.className = 'tip' + (cls ? ' '+cls : '');
}
function triggerDownload(url, filename){
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(()=>a.remove(), 500);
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
let lastDailyData = null;

function loadMonth(){
  const y = $('year-select').value, m = $('month-select').value;
  setTip('tip', `正在查询 ${y}年${m}月 本地日报缓存...`);
  fetch(`/api/month?year=${y}&month=${m}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('tip', '错误：'+d.error, 'err'); return; }
      lastDailyData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0 ? `（${cutoffNote}今年缺 ${d.missing_cur.length} 天，去年同月缺 ${d.missing_prev.length} 天）` : `（${cutoffNote}数据完整）`;
      setTip('tip', `${y}年${m}月：今年已缓存 ${d.cur_days}/${d.total_cur_days} 天，去年同月 ${d.prev_days}/${d.total_prev_days} 天 ${missTxt}`, d.cur_days>0 ? 'ok' : '');
      renderMonthDaily();
    })
    .catch(e=> setTip('tip', '请求失败：'+e, 'err'));
}

function renderMonthDaily(){
  if(!lastDailyData) return;
  const d = lastDailyData;
  const county = $('daily-county').value;
  const p25Rows = county ? d.pm25_daily.filter(r=>r.county===county) : d.pm25_daily;
  const p10Rows = county ? d.pm10_daily.filter(r=>r.county===county) : d.pm10_daily;

  // Card 1: PM2.5日报（去年 + 今年 + 两年均值）
  let h1 = `<div class="card"><h3 class="table-title">乡镇 PM2.5 日报数据（${d.period_label}）</h3><div class="table-scroll"><table class="sticky-3"><thead>`;
  h1 += `<tr><th rowspan="2">序号</th><th rowspan="2">县区</th><th rowspan="2">乡镇</th>`;
  if(d.prev_date_labels.length) h1 += `<th class="grp-h" colspan="${d.prev_date_labels.length}">${d.prev_year}年</th>`;
  h1 += `<th class="grp-h" colspan="${d.cur_date_labels.length}">${d.cur_year}年</th>`;
  h1 += `<th class="grp-h" colspan="2">均值</th></tr><tr>`;
  d.prev_date_labels.forEach(lb=>{ h1 += `<th class="sub-h">${lb}</th>`; });
  d.cur_date_labels.forEach(lb=>{ h1 += `<th class="sub-h">${lb}</th>`; });
  h1 += `<th class="sub-h">${d.cur_yy}均值</th><th class="sub-h">${d.prev_yy}均值</th></tr></thead><tbody>`;
  p25Rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    h1 += `<tr${cls}><td>${r.idx}</td><td>${r.county}</td><td class="left">${r.name}</td>`;
    r.prev_vals.forEach(v=>{ h1 += `<td>${v===null ? '' : (v===0 ? '<span class="zero">0</span>' : v)}</td>`; });
    r.cur_vals.forEach(v=>{ h1 += `<td>${v===null ? '' : (v===0 ? '<span class="zero">0</span>' : v)}</td>`; });
    h1 += `<td class="avg-col">${fmtVal(r.cur_avg_int)}</td><td class="avg-col">${fmtVal(r.prev_avg_int)}</td></tr>`;
  });
  h1 += '</tbody></table></div></div>';

  // Card 2: PM10日报（今年 + 均值）
  let h2 = `<div class="card"><h3 class="table-title">乡镇 PM10 日报数据（${d.cur_year}年${d.month}月）</h3><div class="table-scroll"><table class="sticky-3"><thead>`;
  h2 += `<tr><th rowspan="2">序号</th><th rowspan="2">县区</th><th rowspan="2">乡镇</th>`;
  h2 += `<th class="grp-h" colspan="${d.cur_date_labels.length}">${d.cur_year}年</th><th class="grp-h">均值</th></tr><tr>`;
  d.cur_date_labels.forEach(lb=>{ h2 += `<th class="sub-h">${lb}</th>`; });
  h2 += `<th class="sub-h">均值</th></tr></thead><tbody>`;
  p10Rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    h2 += `<tr${cls}><td>${r.idx}</td><td>${r.county}</td><td class="left">${r.name}</td>`;
    r.cur_vals.forEach(v=>{ h2 += `<td>${v===null ? '' : (v===0 ? '<span class="zero">0</span>' : v)}</td>`; });
    h2 += `<td class="avg-col">${fmtVal(r.cur_avg_int)}</td></tr>`;
  });
  h2 += '</tbody></table></div></div>';

  $('result').innerHTML = h1 + h2;
}

function syncMonth(force){
  const y = $('year-select').value, m = $('month-select').value;
  $('btn-fill').disabled = true;
  $('btn-force').disabled = true;
  setTip('tip', force ? `正在补拉 ${y}年${m}月 缺测站点（已有数据保持不变）...` : `正在补全 ${y}年${m}月 及去年同月缺失日报...`);
  fetch(`/api/sync?year=${y}&month=${m}&force=${force?1:0}`, {method:'POST'})
    .then(r=>r.json())
    .then(job=>{
      if(job.error){ setTip('tip', '失败：'+job.error, 'err'); $('btn-fill').disabled=false; $('btn-force').disabled=false; return; }
      if(job.total === 0){ setTip('tip', `${y}年${m}月 及去年同月全部站点均已完整，无需拉取。`, 'ok'); $('btn-fill').disabled=false; $('btn-force').disabled=false; loadMonth(); return; }
      pollJob(job.job_id, 'tip', ()=>{ $('btn-fill').disabled=false; $('btn-force').disabled=false; loadMonth(); });
    })
    .catch(e=>{ setTip('tip', '请求异常：'+e, 'err'); $('btn-fill').disabled=false; $('btn-force').disabled=false; });
}

function exportMonth(){
  const y = $('year-select').value, m = $('month-select').value;
  $('btn-export').disabled = true;
  setTip('tip', `正在生成 ${y}年${m}月 3表合一 Excel...`);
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

// ================= Tab 2 & Tab 3 共用排名渲染 =================
function buildRankingHtml(d, county, sortMode){
  let rows = county ? d.ranking.filter(r=>r.county===county) : d.ranking.slice();
  if(sortMode === 'rank'){
    rows.sort((a,b)=>(a.final_rank ?? 999) - (b.final_rank ?? 999) || a.idx - b.idx);
  }else{
    rows.sort((a,b)=>a.idx - b.idx);
  }
  let html = `<div class="card"><h3 class="table-title">${d.title}</h3><div class="table-scroll"><table class="sticky-3 rank-tbl"><thead>`;
  html += `<tr>
    <th rowspan="2">序号</th><th rowspan="2">县区</th><th rowspan="2">乡镇</th>
    <th class="grp-h" colspan="2">${d.cur_year}年PM10</th>
    <th class="grp-h" colspan="2">${d.cur_year}年PM2.5</th>
    <th class="grp-h">${d.prev_year}年PM2.5</th>
    <th class="grp-h" colspan="2">同期PM2.5对比</th>
    <th rowspan="2">得分</th><th rowspan="2">排名</th>
  </tr><tr>
    <th class="sub-h">绝对值</th><th class="sub-h">排序</th>
    <th class="sub-h">绝对值</th><th class="sub-h">排序</th>
    <th class="sub-h">绝对值</th>
    <th class="sub-h">变化率</th><th class="sub-h">排序</th>
  </tr></thead><tbody>`;
  rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    html += `<tr${cls}>
      <td>${r.idx}</td>
      <td>${r.county}</td>
      <td class="left">${r.name}</td>
      <td>${fmtVal(r.pm10_1dp)}</td><td>${fmtVal(r.rank_pm10)}</td>
      <td>${fmtVal(r.pm25_1dp)}</td><td>${fmtVal(r.rank_pm25)}</td>
      <td>${fmtVal(r.prev_pm25_1dp)}</td>
      <td>${fmtRatio(r.ratio_pct)}</td><td>${fmtVal(r.rank_ratio)}</td>
      <td><strong>${fmtVal(r.score)}</strong></td>
      <td>${fmtRank(r.final_rank)}</td>
    </tr>`;
  });
  html += '</tbody></table></div></div>';
  return html;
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
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0 ? `（${cutoffNote}本月缺 ${d.missing_cur.length} 天，去年同月缺 ${d.missing_prev.length} 天）` : `（${cutoffNote}数据完整）`;
      setTip('mr-tip', `${y}年${m}月：今年已统计 ${d.cur_days} 天，去年同月已统计 ${d.prev_days} 天 ${missTxt}`, d.cur_days>0 ? 'ok' : '');
      renderMonthRanking();
    })
    .catch(e=> setTip('mr-tip', '请求失败：'+e, 'err'));
}

function renderMonthRanking(){
  if(!lastMRData) return;
  $('mr-result').innerHTML = buildRankingHtml(lastMRData, $('mr-county').value, $('mr-sort').value);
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
  setTip('mr-tip', `正在生成 ${y}年${m}月 3表合一月排名 Excel...`);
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
  const day = d.getDay();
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
  setTip('wr-tip', `正在计算 ${start} 所在自然周 71乡镇周排名...`);
  fetch(`/api/week_ranking?start=${encodeURIComponent(start)}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setTip('wr-tip', '错误：'+d.error, 'err'); return; }
      lastWRData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0 ? `（${cutoffNote}本周缺 ${d.missing_cur.length} 天，去年同日缺 ${d.missing_prev.length} 天）` : `（${cutoffNote}数据完整）`;
      setTip('wr-tip', `${d.start} ~ ${d.end}（对比去年同日 ${d.prev_range}）：今年已统计 ${d.cur_days} 天，去年同日已统计 ${d.prev_days} 天 ${missTxt}`, d.cur_days>0 ? 'ok' : '');
      renderWeekRanking();
    })
    .catch(e=> setTip('wr-tip', '请求失败：'+e, 'err'));
}

function renderWeekRanking(){
  if(!lastWRData) return;
  $('wr-result').innerHTML = buildRankingHtml(lastWRData, $('wr-county').value, $('wr-sort').value);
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
  setTip('wr-tip', `正在生成周排名 3表合一 Excel...`);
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
setInterval(()=>fetch('/api/heartbeat').then(r=>r.json()).then(d=>{if(d&&d.blocked)location.reload();}).catch(()=>{}), 60000);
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
        for c in getattr(self, "_guard_cookies", ()):
            self.send_header("Set-Cookie", c)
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
        if GUARD.handle_request(self, "GET", path, qs):
            return

        if path in ("/", "/index.html"):
            self._send(PAGE_HTML)
            return

        if path == "/api/whoami":
            self._send_json({"service": "city_ranking"})
            return

        if path in ("/api/month", "/api/month_ranking"):
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            self._send_json(build_month_period(y, m))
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
            self._send_json(build_week_period(s))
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
                data = build_month_period(y, m)
                fn = f"开封市乡镇空气质量月报_{y}年{m}月.xlsx"
                _, filename, content = build_period_workbook_xlsx(data, fn)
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
                data = build_month_period(y, m)
                fn = f"开封市71乡镇月排名_{y}年{m}月.xlsx"
                _, filename, content = build_period_workbook_xlsx(data, fn)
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
                data = build_week_period(s)
                fn = f"开封市71乡镇周排名_{data['start']}至{data['end']}.xlsx"
                _, filename, content = build_period_workbook_xlsx(data, fn)
                self._send_xlsx(filename, content)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)
        if GUARD.handle_request(self, "POST", path, qs):
            return

        if path in ("/api/sync", "/api/sync_month_ranking"):
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            force = qs.get("force", ["0"])[0] in ("1", "true", "True")
            if force:
                cutoff = latest_publishable_day()
                cur_targets = [
                    dt.strftime("%Y-%m-%d")
                    for dt in month_date_objs(y, m)
                    if dt <= cutoff and day_has_missing(load_day(dt.strftime("%Y-%m-%d")))
                ]
                prev_targets = [
                    dt.strftime("%Y-%m-%d")
                    for dt in month_date_objs(y - 1, m)
                    if dt <= cutoff and day_has_missing(load_day(dt.strftime("%Y-%m-%d")))
                ]
                targets = cur_targets + prev_targets
            else:
                data = build_month_period(y, m)
                targets = list(data["missing_cur"]) + list(data["missing_prev"])
            self._send_json(start_sync_dates(targets, force=force))
            return

        if path == "/api/sync_week_ranking":
            s = self._parse_start(qs)
            if not s:
                self._send_json({"error": "日期参数错误"}, 400)
                return
            data = build_week_period(s)
            targets = list(data["missing_cur"]) + list(data["missing_prev"])
            self._send_json(start_sync_dates(targets, force=False))
            return

        if path == "/api/month_excel_save":
            y, m = self._parse_ym(qs)
            if y is None:
                self._send_json({"error": "年月参数错误"}, 400)
                return
            try:
                data = build_month_period(y, m)
                fn = f"开封市乡镇空气质量月报_{y}年{m}月.xlsx"
                out_path, filename, _ = build_period_workbook_xlsx(data, fn)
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
                data = build_month_period(y, m)
                fn = f"开封市71乡镇月排名_{y}年{m}月.xlsx"
                out_path, filename, _ = build_period_workbook_xlsx(data, fn)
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
                data = build_week_period(s)
                fn = f"开封市71乡镇周排名_{data['start']}至{data['end']}.xlsx"
                out_path, filename, _ = build_period_workbook_xlsx(data, fn)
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
