#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通许县空气质量统计报告（端口 8088）
================================================================
单文件 Python + 内置 ThreadingHTTPServer + 网页
数据范围：通许县 11 个考核乡镇 + 周边/县城参照站 + 全市 116 站实时盯盘
功能：
  1. 按日统计（24小时）：11 乡镇逐时 PM2.5 / PM10（底部均值行 + 每小时及日均后四名标红）+ 6 个周边/县城参照站 + 导出 Excel
  2. 实时盯盘 · 气象溯源 · 预警巡检：
     - 5 分钟级实时盯盘（17 个市/县标准站，含通许地税局/实验小学）+ 仪器质控/倒挂/断线/超标预警
     - 气象五参数（风向、风速、湿度、气温、气压）+ 长智镇上风向传输溯源诊断
     - 全网最新整点全站点六参看板（116 站分类筛选 + AQI 色块 + 首要污染物）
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
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)
from access_guard import AccessGuard
HOURLY_CACHE_DIR = os.path.join(BASE_DIR, "小时数据缓存")
CHANGZHI_HOURLY_OUT_DIR = os.path.join(BASE_DIR, "单镇小时数据")
DAILY_EXCEL_OUT_DIR = os.path.join(BASE_DIR, "按日统计Excel")

for _d in (HOURLY_CACHE_DIR, CHANGZHI_HOURLY_OUT_DIR, DAILY_EXCEL_OUT_DIR):
    os.makedirs(_d, exist_ok=True)

GUARD = AccessGuard(BASE_DIR, site_name="通许24小时统计")

SOAP_URL = "http://211.142.110.42:9874/AirData.asmx"
SOAP_USER = "comleader"
SOAP_PASS = "11"
PREFERRED_PORT = int(os.environ.get("AIR_STATS_PORT", "8088"))
SELF_MN = "853"
CACHE_SCHEMA_V = 2

# 通许县 11 个考核乡镇（固定顺序）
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

# 周边及县城参照站点（不计入 11 乡镇均值与倒数排名）
REF_STATIONS = [
    {"mn": "890", "name": "通许县城关镇",   "short": "通许城关镇",   "tag": "县城"},
    {"mn": "951", "name": "通许产业集聚区", "short": "通许集聚区",   "tag": "本县园区"},
    {"mn": "865", "name": "祥符仇楼镇",     "short": "祥符仇楼镇",   "tag": "正北接壤"},
    {"mn": "846", "name": "杞县高阳镇",     "short": "杞县高阳镇",   "tag": "东北接壤"},
    {"mn": "829", "name": "杞县葛岗镇",     "short": "杞县葛岗镇",   "tag": "正东接壤"},
    {"mn": "845", "name": "杞县沙沃乡",     "short": "杞县沙沃乡",   "tag": "东南接壤"},
]

TONGXU_11_MNS = {s["mn"] for s in TONGXU_STATIONS}
REF_MNS = {s["mn"] for s in REF_STATIONS}
COUNTY_TOWN_PARK_MNS = {"892", "893", "954", "950", "952", "953", "935", "936", "955"}

STAT_MAP = {
    "H": "有效数据不足",
    "BB": "连接不良",
    "B": "运行不良",
    "W": "等待数据恢复",
    "HSp": "数据超上限",
    "LSP": "数据超下限",
    "PS": "跨度检查",
    "PZ": "零点检查",
    "AS": "精度检查",
    "CZ": "零点校准",
    "RM": "审核无效",
}

UPWIND_MAP = {
    "北风":   [{"mn": "865", "name": "祥符仇楼镇", "dir": "正北"}],
    "东北风": [{"mn": "846", "name": "杞县高阳镇", "dir": "东北"}, {"mn": "850", "name": "通许玉皇庙镇", "dir": "东北"}],
    "东风":   [{"mn": "829", "name": "杞县葛岗镇", "dir": "正东"}],
    "东南风": [{"mn": "851", "name": "通许四所楼镇", "dir": "东南"}, {"mn": "845", "name": "杞县沙沃乡", "dir": "东南"}],
    "南风":   [{"mn": "858", "name": "通许练城乡", "dir": "正南"}],
    "西南风": [{"mn": "859", "name": "通许厉庄乡", "dir": "西南"}],
    "西风":   [{"mn": "857", "name": "通许邸阁乡", "dir": "偏西"}, {"mn": "856", "name": "通许大岗李乡", "dir": "偏西"}, {"mn": "855", "name": "通许孙营乡", "dir": "偏西"}],
    "西北风": [{"mn": "852", "name": "通许朱砂镇", "dir": "西北"}, {"mn": "890", "name": "通许县城关镇", "dir": "西北"}],
}

SURROUND_COMPASS = [
    {"dir": "正北", "mn": "865", "name": "祥符仇楼镇"},
    {"dir": "东北", "mn": "846", "name": "杞县高阳镇"},
    {"dir": "正东", "mn": "829", "name": "杞县葛岗镇"},
    {"dir": "东南", "mn": "851", "name": "通许四所楼镇"},
    {"dir": "东南远", "mn": "845", "name": "杞县沙沃乡"},
    {"dir": "正南", "mn": "858", "name": "通许练城乡"},
    {"dir": "西南", "mn": "859", "name": "通许厉庄乡"},
    {"dir": "西北", "mn": "852", "name": "通许朱砂镇"},
    {"dir": "县城", "mn": "890", "name": "通许县城关镇"},
    {"dir": "园区", "mn": "951", "name": "通许产业集聚区"},
]


# ================= 工具函数 =================
def to_pos_int(value):
    """0 / 空 / 非正数 一律视为无数据（返回 None）。"""
    if value is None or value == "":
        return None
    try:
        num = float(value)
        return int(round(num)) if num > 0 else None
    except Exception:
        return None


def to_pos_float(value, ndigits=3):
    if value is None or value == "":
        return None
    try:
        num = float(value)
        return round(num, ndigits) if num > 0 else None
    except Exception:
        return None


def to_nonneg_float(value, ndigits=1):
    if value is None or value == "":
        return None
    try:
        num = float(value)
        return round(num, ndigits) if num >= 0 else None
    except Exception:
        return None


def to_float_any(value, ndigits=1):
    if value is None or value == "":
        return None
    try:
        return round(float(value), ndigits)
    except Exception:
        return None


def deg_to_dir8(deg):
    if deg is None:
        return "未知"
    dirs = ["北风", "东北风", "东风", "东南风", "南风", "西南风", "西风", "西北风"]
    idx = int(((deg % 360) + 22.5) // 45) % 8
    return dirs[idx]


def aqi_info(aqi):
    if aqi is None or aqi <= 0:
        return "无", "aqi-none"
    if aqi <= 50:
        return "优", "aqi-1"
    if aqi <= 100:
        return "良", "aqi-2"
    if aqi <= 150:
        return "轻度污染", "aqi-3"
    if aqi <= 200:
        return "中度污染", "aqi-4"
    if aqi <= 300:
        return "重度污染", "aqi-5"
    return "严重污染", "aqi-6"


def decode_qc_issues(rec, fields):
    issues = []
    for col, label in fields:
        code = str(rec.get(col, "") or "").strip()
        if code and code != "0":
            desc = STAT_MAP.get(code, f"异常({code})")
            issues.append(f"{label}:{desc}")
    return issues


def parse_soap_payload(xml_text, result_tag):
    match = re.search(
        rf"<(?:\w+:)?{result_tag}[^>]*>(.*?)</(?:\w+:)?{result_tag}>",
        xml_text,
        flags=re.S,
    )
    if not match or not match.group(1).strip():
        return None
    raw = html_lib.unescape(match.group(1).strip())
    return json.loads(raw)


def extract_head_records(payload):
    if payload is None:
        return []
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


def call_soap_json(op, body_inner, timeout=20, retries=2):
    soap_body = (
        '<v:Envelope xmlns:i="http://www.w3.org/2001/XMLSchema-instance" '
        'xmlns:d="http://www.w3.org/2001/XMLSchema" '
        'xmlns:c="http://schemas.xmlsoap.org/soap/encoding/" '
        'xmlns:v="http://schemas.xmlsoap.org/soap/envelope/">'
        '<v:Header><n0:AirSoapHeader xmlns:n0="http://www.comleader.com/">'
        f'<n0:UserName>{SOAP_USER}</n0:UserName><n0:Password>{SOAP_PASS}</n0:Password>'
        '</n0:AirSoapHeader></v:Header>'
        f'<v:Body><{op} xmlns="http://www.comleader.com/" id="o0" c:root="1">'
        f'{body_inner}'
        f'</{op}></v:Body></v:Envelope>'
    )
    req = urllib.request.Request(
        SOAP_URL,
        data=soap_body.encode("utf-8"),
        headers={
            "User-Agent": "kSOAP/2.0",
            "SOAPAction": f"http://www.comleader.com/{op}",
            "Content-Type": "text/xml; charset=utf-8",
        },
        method="POST",
    )
    for attempt in range(max(1, retries)):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                xml_text = resp.read().decode("utf-8", errors="replace")
            return parse_soap_payload(xml_text, f"{op}Result")
        except Exception as e:
            print(f"  [SOAP {op}] 第{attempt+1}次异常: {e}", flush=True)
        if attempt < retries - 1:
            time.sleep(0.4)
    return None


# ================= SOAP 数据接口 =================
def fetch_hour_from_server(datetime_str):
    """WebGetPublishLatestData，timetype=hour，pointtype=all，timeout=30。"""
    inner = (
        '<MN i:type="d:string"></MN>'
        f'<UserName i:type="d:string">{SOAP_USER}</UserName>'
        f'<Password i:type="d:string">{SOAP_PASS}</Password>'
        '<pointtype i:type="d:string">all</pointtype>'
        '<timetype i:type="d:string">hour</timetype>'
        f'<datetime i:type="d:string">{datetime_str}</datetime>'
    )
    payload = call_soap_json("WebGetPublishLatestData", inner, timeout=30, retries=2)
    return extract_head_records(payload)


def fetch_minute_rt_data():
    """GetLatestRtData（5 分钟级实时数据，17 个市/县标准站含通许 83/85）。"""
    inner = (
        '<MN i:type="d:string"></MN>'
        f'<UserName i:type="d:string">{SOAP_USER}</UserName>'
        f'<Password i:type="d:string">{SOAP_PASS}</Password>'
    )
    payload = call_soap_json("GetLatestRtData", inner, timeout=20, retries=2)
    return extract_head_records(payload)


def fetch_weather_24h():
    """GetWeather24HourData（市区近 24 小时气象数据：风速、风向、气温、气压、湿度）。"""
    inner = (
        f'<UserName i:type="d:string">{SOAP_USER}</UserName>'
        f'<Password i:type="d:string">{SOAP_PASS}</Password>'
    )
    payload = call_soap_json("GetWeather24HourData", inner, timeout=20, retries=2)
    return extract_head_records(payload)


def fetch_latest_published_hour():
    """从当前整点回溯最多 3 小时，获取最新一版已发布的 116 站整点小时数据。"""
    now = datetime.datetime.now().replace(minute=0, second=0, microsecond=0)
    for back in range(4):
        dt = now - datetime.timedelta(hours=back)
        dt_str = dt.strftime("%Y-%m-%d %H:00:00")
        recs = fetch_hour_from_server(dt_str)
        valid_towns = sum(
            1
            for r in recs
            if str(r.get("MN", "")).strip().isdigit()
            and int(str(r.get("MN", "")).strip()) >= 800
            and (to_pos_int(r.get("PM25_1H")) is not None or to_pos_int(r.get("PM10_1H")) is not None)
        )
        if valid_towns >= 10:
            return dt_str, recs
    return now.strftime("%Y-%m-%d %H:00:00"), []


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
    """拉取通许 11 乡镇 + 6 个周边/县城参照站全天 24 小时逐时 PM2.5 / PM10（3 并发，不覆盖已有有效数据）。"""
    all_target = TONGXU_STATIONS + REF_STATIONS
    target_mns = {s["mn"] for s in all_target}
    hourly = {s["mn"]: {"pm25": [None] * 24, "pm10": [None] * 24} for s in all_target}

    cached = load_hourly_cache(date_str)
    if not (cached and cached.get("date") == date_str):
        cached = None
    if cached:
        cached_hourly = cached.get("hourly") or {}
        for s in all_target:
            mn = s["mn"]
            old_st = cached_hourly.get(mn) or {}
            old_p25 = old_st.get("pm25")
            old_p10 = old_st.get("pm10")
            if isinstance(old_p25, list) and len(old_p25) == 24:
                for h in range(24):
                    if old_p25[h] is not None:
                        hourly[mn]["pm25"][h] = old_p25[h]
            if isinstance(old_p10, list) and len(old_p10) == 24:
                for h in range(24):
                    if old_p10[h] is not None:
                        hourly[mn]["pm10"][h] = old_p10[h]

    now = datetime.datetime.now()
    today_str = now.strftime("%Y-%m-%d")
    if date_str > today_str:
        max_hour = -1
    elif date_str == today_str:
        max_hour = now.hour
    else:
        max_hour = 23

    def hour_has_missing(h):
        return any(
            hourly[s["mn"]]["pm25"][h] is None or hourly[s["mn"]]["pm10"][h] is None
            for s in all_target
        )

    def hour_is_empty(h):
        return all(
            hourly[s["mn"]]["pm25"][h] is None and hourly[s["mn"]]["pm10"][h] is None
            for s in all_target
        )

    if max_hour < 0:
        hours_to_fetch = []
    elif not force and cached and cached.get("schema_v") == CACHE_SCHEMA_V:
        if date_str < today_str:
            hours_to_fetch = []
        else:
            hours_to_fetch = [h for h in range(0, max_hour + 1) if hour_is_empty(h)]
    else:
        hours_to_fetch = [h for h in range(0, max_hour + 1) if hour_has_missing(h)]

    skipped_hours = (max_hour + 1) - len(hours_to_fetch) if max_hour >= 0 else 0

    if not hours_to_fetch:
        base_payload = cached if cached else {
            "schema_v": CACHE_SCHEMA_V,
            "date": date_str,
            "updated_at": "",
            "hourly": hourly,
        }
        payload_out = dict(base_payload)
        payload_out["hourly"] = hourly
        payload_out["_fetched_hours"] = 0
        payload_out["_skipped_hours"] = skipped_hours
        return payload_out, True

    print(f">>> 开始拉取 {date_str} 缺失时段 {hours_to_fetch}（跳过 {skipped_hours} 个已有时段，3 并发）...", flush=True)

    def task(hour):
        recs = fetch_hour_from_server(f"{date_str} {hour:02d}:00:00")
        found = {}
        for r in recs:
            mn = str(r.get("MN", "")).strip()
            if mn in target_mns:
                found[mn] = (to_pos_int(r.get("PM25_1H")), to_pos_int(r.get("PM10_1H")))
        return hour, found

    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as executor:
        futures = [executor.submit(task, h) for h in hours_to_fetch]
        for fut in concurrent.futures.as_completed(futures):
            h, found = fut.result()
            for mn, (p25, p10) in found.items():
                if hourly[mn]["pm25"][h] is None and p25 is not None:
                    hourly[mn]["pm25"][h] = p25
                if hourly[mn]["pm10"][h] is None and p10 is not None:
                    hourly[mn]["pm10"][h] = p10

    payload = {
        "schema_v": CACHE_SCHEMA_V,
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
    print(f">>> 完成 {date_str} 缺失时段拉取（新拉 {len(hours_to_fetch)} 个，保留 {skipped_hours} 个）。", flush=True)
    payload_out = dict(payload)
    payload_out["_fetched_hours"] = len(hours_to_fetch)
    payload_out["_skipped_hours"] = skipped_hours
    return payload_out, False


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

    def make_row(idx, st, is_ref=False):
        mn = st["mn"]
        p25 = hourly.get(mn, {}).get("pm25", [None] * 24)
        p10 = hourly.get(mn, {}).get("pm10", [None] * 24)
        valid25 = [v for v in p25 if v is not None]
        valid10 = [v for v in p10 if v is not None]
        avg25 = round(sum(valid25) / len(valid25), 1) if valid25 else None
        avg10 = round(sum(valid10) / len(valid10), 1) if valid10 else None
        return {
            "idx": idx,
            "mn": mn,
            "name": st["name"],
            "short": st["short"],
            "tag": st.get("tag", ""),
            "is_self": st.get("is_self", False),
            "is_ref": is_ref,
            "pm25": p25,
            "pm10": p10,
            "avg_pm25": avg25,
            "avg_pm10": avg10,
            "valid_hours": max(len(valid25), len(valid10)),
            "worst_pm25": [None] * 24,
            "worst_pm10": [None] * 24,
            "worst_avg_pm25": None,
            "worst_avg_pm10": None,
        }

    rows = [make_row(idx, st, is_ref=False) for idx, st in enumerate(TONGXU_STATIONS, start=1)]
    ref_rows = [make_row(idx, st, is_ref=True) for idx, st in enumerate(REF_STATIONS, start=1)]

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
        "fetched_hours": payload.get("_fetched_hours", 0),
        "skipped_hours": payload.get("_skipped_hours", 0),
        "updated_at": payload.get("updated_at", ""),
        "rows": rows,
        "ref_rows": ref_rows,
        "avg_row": {
            "pm25": avg_hourly_25,
            "pm10": avg_hourly_10,
            "avg_pm25": overall_avg_25,
            "avg_pm10": overall_avg_10,
        },
        "changzhi": changzhi_segments,
    }


def export_daily_11towns_excel(date_str):
    """导出通许县 11 乡镇逐时 PM2.5 / PM10 统计 Excel（含均值行、后四名标红、周边参照站），保存到本地目录。"""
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
    worst_fill = PatternFill("solid", fgColor="FDE8E8")
    worst_font = Font(name="Microsoft YaHei", bold=True, color="B91C1C", size=10)
    avg_fill = PatternFill("solid", fgColor="E8EEF5")
    avg_font = Font(name="Microsoft YaHei", bold=True, color="1B365D", size=10)
    ref_hdr_fill = PatternFill("solid", fgColor="F1F5F9")
    ref_hdr_font = Font(name="Microsoft YaHei", bold=True, color="475569", size=9.5)
    ref_fill = PatternFill("solid", fgColor="F8FAFC")
    ref_font = Font(name="Microsoft YaHei", color="334155", size=10)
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
                c.font = norm_font

            for h in range(24):
                val = row[key][h]
                wr = row[w_key][h]
                cell = ws.cell(row=ri, column=3 + h)
                cell.alignment = center
                cell.border = border
                if val is None:
                    cell.value = ""
                    cell.font = norm_font
                elif wr is not None:
                    cell.value = f"{val}(倒{wr})"
                    cell.font = worst_font
                    cell.fill = worst_fill
                else:
                    cell.value = val
                    cell.font = norm_font

            avg_val = row[avg_key]
            w_avg = row[w_avg_key]
            c_avg = ws.cell(row=ri, column=27)
            c_avg.alignment = center
            c_avg.border = border
            if avg_val is None:
                c_avg.value = ""
                c_avg.font = norm_font
            elif w_avg is not None:
                c_avg.value = f"{avg_val}(倒{w_avg})"
                c_avg.font = worst_font
                c_avg.fill = worst_fill
            else:
                c_avg.value = avg_val
                c_avg.font = norm_font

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

        # 周边及县城参照站点（不计入 11 乡镇均值与倒数排名）
        sep_r = avg_r + 1
        ws.row_dimensions[sep_r].height = 20
        ws.merge_cells(start_row=sep_r, start_column=1, end_row=sep_r, end_column=ncols)
        sc = ws.cell(row=sep_r, column=1, value="周边及县城参照站点（不计入11乡镇均值与倒数排名）")
        sc.font = ref_hdr_font
        sc.alignment = left
        for ci in range(1, ncols + 1):
            ws.cell(row=sep_r, column=ci).fill = ref_hdr_fill
            ws.cell(row=sep_r, column=ci).border = border

        for offset, ref in enumerate(data["ref_rows"], start=1):
            rr = sep_r + offset
            ws.row_dimensions[rr].height = 20
            c_idx = ws.cell(row=rr, column=1, value=f"参{ref['idx']}")
            c_name = ws.cell(row=rr, column=2, value=f"{ref['short']}({ref['tag']})")
            c_idx.alignment = center
            c_name.alignment = left
            for ci in range(1, ncols + 1):
                cell = ws.cell(row=rr, column=ci)
                cell.font = ref_font
                cell.fill = ref_fill
                cell.border = border
                if ci >= 3 and ci <= 26:
                    v = ref[key][ci - 3]
                    cell.value = v if v is not None else ""
                    cell.alignment = center
                elif ci == 27:
                    av = ref[avg_key]
                    cell.value = av if av is not None else ""
                    cell.alignment = center

        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 16
        for ci in range(3, 27):
            ws.column_dimensions[get_column_letter(ci)].width = 9.5
        ws.column_dimensions[get_column_letter(27)].width = 11
        ws.freeze_panes = "C3"

    filename = f"通许县11乡镇_{dt.year}年{dt.month}月{dt.day}日小时统计.xlsx"
    out_path = os.path.join(DAILY_EXCEL_OUT_DIR, filename)
    wb.save(out_path)
    return out_path, filename


def export_changzhi_24h_excel(date_str, mn=None):
    """生成指定乡镇 24 小时 Excel（横向两段 00:00~11:00 / 12:00~23:00，不标注倒数、不高亮），直接保存到本地目录。"""
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl 库，请运行: python3 -m pip install --user openpyxl")

    st = next((s for s in TONGXU_STATIONS if s["mn"] == str(mn or "").strip()), TONGXU_STATIONS[0])
    target_mn = st["mn"]
    town_short = st["short"]

    payload, _ = fetch_24h_tongxu(date_str, force=False)
    cz = payload["hourly"].get(target_mn, {"pm25": [None] * 24, "pm10": [None] * 24})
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
    c.value = f"{town_short} {dt.year}年{dt.month}月{dt.day}日 24小时空气质量数据"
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

    filename = f"{town_short}{dt.year}年{dt.month}月{dt.day}日24小时数据.xlsx"
    out_path = os.path.join(CHANGZHI_HOURLY_OUT_DIR, filename)
    wb.save(out_path)
    return out_path, filename


# ================= 实时盯盘 · 气象溯源 · 预警巡检 =================
def _classify_hourly_station(mn):
    if mn in TONGXU_11_MNS:
        return "tongxu_11"
    if mn in REF_MNS:
        return "tongxu_ref"
    if mn in COUNTY_TOWN_PARK_MNS:
        return "county_town_park"
    return "urban_other"


def build_realtime_overview():
    """并发拉取 5 分钟级实时数据、24 小时气象及最新整点 116 站全指标数据并做溯源与异常诊断。"""
    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as ex:
        fut_rt = ex.submit(fetch_minute_rt_data)
        fut_wx = ex.submit(fetch_weather_24h)
        fut_hr = ex.submit(fetch_latest_published_hour)
        rt_raw = fut_rt.result()
        wx_raw = fut_wx.result()
        hr_time_str, hr_raw = fut_hr.result()

    # 1. 处理 17 个市/县标准站 5 分钟实时数据
    minute_rt = []
    rt_by_mn = {}
    for rec in rt_raw:
        mn = str(rec.get("MN", "")).strip()
        if not mn:
            continue
        pm25 = to_pos_int(rec.get("PM25"))
        pm10 = to_pos_int(rec.get("PM10"))
        ws = to_nonneg_float(rec.get("WS"), 1)
        wd = to_pos_float(rec.get("WD"), 1)
        hu = to_pos_float(rec.get("HU"), 0)
        qc_issues = decode_qc_issues(rec, [
            ("PM25STAT", "PM2.5"),
            ("PM10STAT", "PM10"),
            ("SO2STAT", "SO2"),
            ("NO2STAT", "NO2"),
            ("COSTAT", "CO"),
            ("O3STAT", "O3"),
            ("WSSTAT", "风速"),
            ("WDSTAT", "风向"),
        ])
        inversion = bool(pm25 is not None and pm10 is not None and pm25 > pm10)
        offline = pm25 is None and pm10 is None
        item = {
            "mn": mn,
            "name": str(rec.get("PointName", "")).strip() or f"站点{mn}",
            "rec_time": str(rec.get("Rec_time", "")).strip(),
            "pm25": pm25,
            "pm10": pm10,
            "o3": to_pos_int(rec.get("O3")),
            "no2": to_pos_int(rec.get("NO2")),
            "so2": to_pos_int(rec.get("SO2")),
            "co": to_pos_float(rec.get("CO"), 2),
            "ws": ws,
            "wd": wd,
            "dir_label": deg_to_dir8(wd),
            "hu": int(round(hu)) if hu is not None else None,
            "qc_issues": qc_issues,
            "inversion": inversion,
            "offline": offline,
            "is_tongxu": mn in ("83", "85"),
        }
        minute_rt.append(item)
        rt_by_mn[mn] = item

    minute_rt.sort(key=lambda x: (0 if x["is_tongxu"] else 1, int(x["mn"]) if x["mn"].isdigit() else 9999))

    # 2. 气象五参数：通许本地风向/风速/湿度（优先 83 通许地税局，备用 85）+ 市区气温/气压（GetWeather24HourData）
    tx_wx_src = None
    for candidate_mn in ("83", "85", "61"):
        cand = rt_by_mn.get(candidate_mn)
        if cand and (cand["ws"] is not None or cand["wd"] is not None or cand["hu"] is not None):
            if cand["wd"] is not None or cand["hu"] is not None:
                tx_wx_src = cand
                break

    city_wx_latest = None
    wx_series_by_mn = {}
    for rec in wx_raw:
        mn = str(rec.get("MN", "")).strip()
        pa = to_pos_float(rec.get("PA"), 1)
        ta = to_float_any(rec.get("TA"), 1) if pa is not None else None
        ws = to_nonneg_float(rec.get("SPEED"), 1)
        wd = to_pos_float(rec.get("DIR"), 1)
        hu = to_pos_float(rec.get("HU"), 0)
        row_wx = {
            "mn": mn,
            "rec_time": str(rec.get("Rec_Time", "")).strip(),
            "ta": ta,
            "pa": pa,
            "ws": ws,
            "wd": wd,
            "dir_label": deg_to_dir8(wd),
            "hu": int(round(hu)) if hu is not None else None,
        }
        wx_series_by_mn.setdefault(mn, []).append(row_wx)

    chosen_wx_mn = "61" if "61" in wx_series_by_mn else (next(iter(wx_series_by_mn), None))
    weather_24h = []
    if chosen_wx_mn:
        weather_24h = sorted(wx_series_by_mn[chosen_wx_mn], key=lambda x: x["rec_time"])
        for item in reversed(weather_24h):
            if item["pa"] is not None:
                city_wx_latest = item
                break

    local_dir = tx_wx_src["dir_label"] if tx_wx_src else (city_wx_latest["dir_label"] if city_wx_latest else "未知")
    local_wd = tx_wx_src["wd"] if tx_wx_src else (city_wx_latest["wd"] if city_wx_latest else None)
    local_ws = tx_wx_src["ws"] if tx_wx_src else (city_wx_latest["ws"] if city_wx_latest else None)
    local_hu = tx_wx_src["hu"] if tx_wx_src else (city_wx_latest["hu"] if city_wx_latest else None)
    weather_summary = {
        "source_wind": tx_wx_src["name"] if tx_wx_src else "市区站",
        "wind_time": tx_wx_src["rec_time"] if tx_wx_src else (city_wx_latest["rec_time"] if city_wx_latest else ""),
        "dir_label": local_dir,
        "wd": local_wd,
        "ws": local_ws,
        "hu": local_hu,
        "ta": city_wx_latest["ta"] if city_wx_latest else None,
        "pa": city_wx_latest["pa"] if city_wx_latest else None,
        "city_source": f"站点{chosen_wx_mn}" if chosen_wx_mn else "",
        "city_time": city_wx_latest["rec_time"] if city_wx_latest else "",
        "series_24h": weather_24h[-24:],
    }

    # 3. 全网最新整点全站点数据（116 站）
    hourly_stations = []
    hourly_by_mn = {}
    city_all_rec = None
    seen_mns = set()

    for rec in hr_raw:
        mn = str(rec.get("MN", "")).strip()
        if not mn:
            continue
        pm25 = to_pos_int(rec.get("PM25_1H"))
        pm10 = to_pos_int(rec.get("PM10_1H"))
        aqi = to_pos_int(rec.get("AQI_1H"))
        if mn == "all":
            if (pm25 is not None or pm10 is not None) and city_all_rec is None:
                aqi_lvl, aqi_cls = aqi_info(aqi)
                city_all_rec = {
                    "mn": "all",
                    "name": "全市均值",
                    "pm25": pm25,
                    "pm10": pm10,
                    "aqi": aqi,
                    "aqi_level": aqi_lvl,
                    "aqi_cls": aqi_cls,
                    "o3_1h": to_pos_int(rec.get("O3_1H")),
                    "o3_8h": to_pos_int(rec.get("O3_8H")),
                    "no2": to_pos_int(rec.get("NO2_1H")),
                    "so2": to_pos_int(rec.get("SO2_1H")),
                    "co": to_pos_float(rec.get("CO_1H"), 2),
                    "primary": str(rec.get("PRIMARY_POLLUTANTS", "") or "").strip(),
                }
            continue
        if mn in seen_mns:
            continue
        seen_mns.add(mn)

        aqi_lvl, aqi_cls = aqi_info(aqi)
        pri = str(rec.get("PRIMARY_POLLUTANTS", "") or "").strip()
        if pri in ("-", "allhour"):
            pri = ""
        inversion = bool(pm25 is not None and pm10 is not None and pm25 > pm10)
        offline = pm25 is None and pm10 is None
        cat = _classify_hourly_station(mn)
        item = {
            "mn": mn,
            "name": str(rec.get("POINTNAME", "")).strip() or f"站点{mn}",
            "area": str(rec.get("AREA", "")).strip(),
            "rec_time": str(rec.get("Rec_Time", "")).strip() or hr_time_str,
            "category": cat,
            "is_self": mn == SELF_MN,
            "pm25": pm25,
            "pm10": pm10,
            "o3_1h": to_pos_int(rec.get("O3_1H")),
            "o3_8h": to_pos_int(rec.get("O3_8H")),
            "no2": to_pos_int(rec.get("NO2_1H")),
            "so2": to_pos_int(rec.get("SO2_1H")),
            "co": to_pos_float(rec.get("CO_1H"), 2),
            "aqi": aqi,
            "aqi_level": aqi_lvl,
            "aqi_cls": aqi_cls,
            "primary": pri,
            "inversion": inversion,
            "offline": offline,
        }
        hourly_stations.append(item)
        hourly_by_mn[mn] = item

    cat_order = {"tongxu_11": 0, "tongxu_ref": 1, "county_town_park": 2, "urban_other": 3}
    hourly_stations.sort(key=lambda x: (cat_order.get(x["category"], 9), 0 if x["is_self"] else 1, int(x["mn"]) if x["mn"].isdigit() else 9999))

    # 计算通许 11 乡镇当前整点实时顺位与后四名
    tx11_items = [hourly_by_mn[s["mn"]] for s in TONGXU_STATIONS if s["mn"] in hourly_by_mn]
    w25_now = calc_worst_n_ranks({x["mn"]: x["pm25"] for x in tx11_items}, 4)
    w10_now = calc_worst_n_ranks({x["mn"]: x["pm10"] for x in tx11_items}, 4)

    tx_sorted_25 = sorted([x for x in tx11_items if x["pm25"] is not None], key=lambda x: x["pm25"])
    tx_sorted_10 = sorted([x for x in tx11_items if x["pm10"] is not None], key=lambda x: x["pm10"])
    rank_good_25 = {x["mn"]: i for i, x in enumerate(tx_sorted_25, start=1)}
    rank_good_10 = {x["mn"]: i for i, x in enumerate(tx_sorted_10, start=1)}

    for x in tx11_items:
        x["tx_worst_pm25"] = w25_now.get(x["mn"])
        x["tx_worst_pm10"] = w10_now.get(x["mn"])
        x["tx_rank_pm25"] = rank_good_25.get(x["mn"])
        x["tx_rank_pm10"] = rank_good_10.get(x["mn"])

    cz_now = hourly_by_mn.get(SELF_MN)

    # 4. 上风向传输溯源分析
    upwind_defs = UPWIND_MAP.get(local_dir, [])
    upwind_stations = []
    cz_p25 = cz_now["pm25"] if cz_now else None
    cz_p10 = cz_now["pm10"] if cz_now else None
    for u in upwind_defs:
        st_rec = hourly_by_mn.get(u["mn"])
        u_p25 = st_rec["pm25"] if st_rec else None
        u_p10 = st_rec["pm10"] if st_rec else None
        upwind_stations.append({
            "mn": u["mn"],
            "name": u["name"],
            "dir": u["dir"],
            "pm25": u_p25,
            "pm10": u_p10,
            "diff_pm25": (u_p25 - cz_p25) if (u_p25 is not None and cz_p25 is not None) else None,
            "diff_pm10": (u_p10 - cz_p10) if (u_p10 is not None and cz_p10 is not None) else None,
        })

    surround_rows = []
    for c in SURROUND_COMPASS:
        st_rec = hourly_by_mn.get(c["mn"])
        surround_rows.append({
            "dir": c["dir"],
            "mn": c["mn"],
            "name": c["name"],
            "pm25": st_rec["pm25"] if st_rec else None,
            "pm10": st_rec["pm10"] if st_rec else None,
            "is_upwind": any(u["mn"] == c["mn"] for u in upwind_defs),
        })

    diagnosis = "暂无风向或长智镇整点数据，请稍后刷新。"
    if local_dir != "未知" and cz_now and upwind_stations:
        higher_25 = [u["name"] for u in upwind_stations if u["diff_pm25"] is not None and u["diff_pm25"] >= 10]
        higher_10 = [u["name"] for u in upwind_stations if u["diff_pm10"] is not None and u["diff_pm10"] >= 15]
        if higher_25 or higher_10:
            names = "、".join(dict.fromkeys(higher_25 + higher_10))
            diagnosis = f"当前吹{local_dir}（{local_ws if local_ws is not None else '--'} m/s），上风向 {names} 明显高于长智镇，存在区域传输输入风险。"
        else:
            diagnosis = f"当前吹{local_dir}（{local_ws if local_ws is not None else '--'} m/s），上风向站点浓度与长智镇接近或更低，若长智镇偏高需重点排查本地扬尘或燃烟。"

    # 5. 静态异常汇总（倒挂、掉线、仪器质控；超标阈值由前端动态实时判断）
    anomalies = {
        "inversions": [
            {"source": "整点", "mn": x["mn"], "name": x["name"], "category": x["category"], "pm25": x["pm25"], "pm10": x["pm10"]}
            for x in hourly_stations if x["inversion"]
        ] + [
            {"source": "5分钟", "mn": x["mn"], "name": x["name"], "category": "minute_rt", "pm25": x["pm25"], "pm10": x["pm10"]}
            for x in minute_rt if x["inversion"]
        ],
        "offlines": [
            {"source": "整点", "mn": x["mn"], "name": x["name"], "category": x["category"]}
            for x in hourly_stations if x["offline"]
        ],
        "qc_faults": [
            {"mn": x["mn"], "name": x["name"], "issues": x["qc_issues"], "is_tongxu": x["is_tongxu"]}
            for x in minute_rt if x["qc_issues"]
        ],
    }

    return {
        "fetched_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "hour_time": hr_time_str,
        "city_all": city_all_rec,
        "changzhi": cz_now,
        "tongxu_count": len(tx11_items),
        "weather": weather_summary,
        "upwind": {
            "dir_label": local_dir,
            "stations": upwind_stations,
            "surround": surround_rows,
            "diagnosis": diagnosis,
        },
        "anomalies": anomalies,
        "minute_rt": minute_rt,
        "hourly_stations": hourly_stations,
    }


# ================= 前端 HTML =================
PAGE_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>通许县空气质量统计与实时盯盘</title>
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
header{background:linear-gradient(135deg,#0f2942 0%,#1d4b7a 58%,#2563eb 100%);color:#fff;padding:18px 24px 0;box-shadow:0 4px 18px rgba(15,41,66,.16)}
header h1{margin:0;font-size:20px;font-weight:700;letter-spacing:.4px;display:flex;align-items:center;gap:10px}
header h1::before{content:"";display:inline-block;width:6px;height:20px;border-radius:3px;background:#38bdf8}
.tabs{display:flex;gap:8px;margin-top:14px;overflow-x:auto;-webkit-overflow-scrolling:touch}
.tab-btn{border:none;background:rgba(255,255,255,.15);color:rgba(255,255,255,.92);padding:9px 20px;border-radius:10px 10px 0 0;font-size:13.5px;font-weight:600;cursor:pointer;white-space:nowrap;transition:background .15s,color .15s}
.tab-btn:hover{background:rgba(255,255,255,.25);color:#fff}
.tab-btn.active{background:var(--bg);color:var(--navy);box-shadow:0 -2px 8px rgba(15,23,42,.08)}
.container{max-width:1500px;margin:0 auto;padding:20px 20px 44px}
.panel{display:none}
.panel.active{display:block}
.toolbar{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:14px 18px;margin-bottom:18px;display:flex;flex-wrap:wrap;align-items:center;gap:10px;box-shadow:0 2px 10px rgba(15,23,42,.04)}
.toolbar label{font-weight:600;color:#334155;font-size:13px;display:inline-flex;align-items:center;gap:5px}
.toolbar input[type=date],.toolbar input[type=number],.toolbar select{border:1px solid #cbd5e1;border-radius:8px;padding:7px 10px;font-size:13px;background:#f8fafc;color:var(--text);transition:border-color .15s,box-shadow .15s}
.toolbar input[type=number]{width:74px}
.toolbar input:focus,.toolbar select:focus{outline:none;border-color:var(--primary);background:#fff;box-shadow:0 0 0 3px rgba(37,99,235,.14)}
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
.card h2{margin:0 0 14px;font-size:15.5px;font-weight:700;color:var(--navy);display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.card h2::before{content:"";width:4px;height:15px;border-radius:2px;background:var(--primary)}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--border);border-radius:10px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:12.5px;font-variant-numeric:tabular-nums}
th,td{border-right:1px solid #e2e8f0;border-bottom:1px solid #e2e8f0;padding:7px 8px;text-align:center;white-space:nowrap}
th:last-child,td:last-child{border-right:none}
tbody tr:last-child td{border-bottom:none}
th{background:#f1f5f9;color:#1e293b;font-weight:600;position:sticky;top:0;z-index:2}
td.left,th.left{text-align:left;padding-left:10px}
.hourly-table th:nth-child(1),.hourly-table td:nth-child(1){position:sticky;left:0;z-index:3;min-width:46px;background:#fff}
.hourly-table th:nth-child(2),.hourly-table td:nth-child(2){position:sticky;left:46px;z-index:3;min-width:128px;background:#fff;box-shadow:2px 0 6px rgba(15,23,42,.06)}
.hourly-table thead th:nth-child(1),.hourly-table thead th:nth-child(2){z-index:5;background:#f1f5f9}
tbody tr:nth-child(even) td{background:#fafcff}
tbody tr:hover td{background:#eff6ff}
tr.self-row td{background:var(--self-bg)!important;color:var(--self-text);font-weight:700}
tr.avg-row td{background:#e2e8f0!important;color:#0f2942;font-weight:700}
tr.ref-sep-row td{background:#f1f5f9!important;color:#475569;font-weight:700;text-align:left;padding-left:12px;font-size:12px}
tr.ref-row td{background:#f8fafc!important;color:#334155}
td.worst-cell,tr.self-row td.worst-cell{background:#fff1f2!important;color:#be123c!important;font-weight:700}
.worst-rank{display:inline-block;font-size:10px;font-weight:700;color:#be123c;background:#ffe4e6;border:1px solid #fecdd3;border-radius:4px;padding:0 4px;margin-left:3px;line-height:1.4}
.tag-self{display:inline-block;background:linear-gradient(135deg,#d97706,#f59e0b);color:#fff;font-size:10px;font-weight:600;padding:1px 6px;border-radius:999px;margin-left:5px;vertical-align:middle}
.tag-ref{display:inline-block;background:#e2e8f0;color:#475569;font-size:10px;font-weight:600;padding:1px 6px;border-radius:999px;margin-left:5px;vertical-align:middle}
.cz-table{max-width:780px}
.cz-table th.seg{background:#e0ecff;color:#1e3a8a;font-size:12.5px}
.empty{text-align:center;color:var(--muted);padding:32px 0}

/* 实时盯盘 & 气象 & 预警卡片 */
.dash-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px;margin-bottom:18px}
.stat-card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:16px 18px;box-shadow:0 2px 10px rgba(15,23,42,.04);border-top:4px solid var(--primary)}
.stat-card.self{border-top-color:#f59e0b;background:linear-gradient(180deg,#fffbeb 0%,#ffffff 38%)}
.stat-card.wx{border-top-color:#0ea5e9}
.stat-card.upwind{border-top-color:#10b981}
.stat-card .st-title{font-size:13px;font-weight:700;color:var(--navy);margin-bottom:10px;display:flex;justify-content:space-between;align-items:center}
.stat-card .st-time{font-size:11.5px;font-weight:400;color:var(--muted)}
.metric-row{display:flex;gap:16px;flex-wrap:wrap;align-items:baseline;margin-bottom:8px}
.metric-box .m-label{font-size:11.5px;color:var(--muted)}
.metric-box .m-val{font-size:22px;font-weight:700;color:var(--navy);line-height:1.25}
.diag-box{background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:9px 11px;font-size:12.5px;color:#334155;margin-top:8px}
.alert-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:12px}
.alert-col{border-radius:10px;padding:12px 14px;border:1px solid var(--border)}
.alert-col.red{background:#fff1f2;border-color:#fecdd3}
.alert-col.orange{background:#fff7ed;border-color:#fed7aa}
.alert-col.yellow{background:#fefce8;border-color:#fef08a}
.alert-col h3{margin:0 0 8px;font-size:13px;font-weight:700}
.alert-col.red h3{color:#be123c}
.alert-col.orange h3{color:#c2410c}
.alert-col.yellow h3{color:#a16207}
.alert-list{margin:0;padding-left:16px;font-size:12px;color:#334155;max-height:170px;overflow-y:auto}
.alert-list li{margin-bottom:4px}
.aqi-pill{display:inline-block;padding:2px 8px;border-radius:999px;font-size:11.5px;font-weight:700;color:#fff}
.aqi-1{background:#16a34a}
.aqi-2{background:#eab308;color:#422006}
.aqi-3{background:#f97316}
.aqi-4{background:#dc2626}
.aqi-5{background:#9333ea}
.aqi-6{background:#7f1d1d}
.aqi-none{background:#cbd5e1;color:#334155}
.badge-warn{display:inline-block;background:#ffe4e6;color:#be123c;border:1px solid #fecdd3;border-radius:6px;padding:1px 6px;font-size:11px;font-weight:600;margin:1px}
.badge-inv{display:inline-block;background:#ffedd5;color:#c2410c;border:1px solid #fed7aa;border-radius:6px;padding:1px 6px;font-size:11px;font-weight:600;margin:1px}
.badge-ok{display:inline-block;background:#dcfce7;color:#15803d;border-radius:6px;padding:1px 6px;font-size:11px;font-weight:600}
.compass-grid{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.compass-chip{background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:4px 8px;font-size:11.5px}
.compass-chip.upwind-hit{background:#ecfdf5;border-color:#6ee7b7;color:#065f46;font-weight:700}
.filter-pills{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px}
.pill-btn{border:1px solid #cbd5e1;background:#f8fafc;color:#334155;border-radius:999px;padding:5px 12px;font-size:12px;font-weight:600;cursor:pointer}
.pill-btn.active{background:#1e40af;color:#fff;border-color:#1e40af}

@media (max-width:768px){
  header{padding:14px 14px 0}
  header h1{font-size:17px}
  .tab-btn{padding:8px 14px;font-size:12.5px}
  .container{padding:12px 10px 32px}
  .toolbar{padding:12px;gap:8px}
  .btn,.toolbar input[type=date],.toolbar select{min-height:38px;font-size:13px;padding:7px 10px}
  .card{padding:12px;border-radius:12px}
  .card h2{font-size:14.5px;margin-bottom:10px}
  th,td{padding:6px 5px;font-size:12px}
}
</style>
</head>
<body>
<header>
  <h1>通许县空气质量统计与实时盯盘</h1>
  <div class="tabs">
    <button class="tab-btn active" id="tab-btn-daily" onclick="switchTab('daily')">按日统计（24小时）</button>
    <button class="tab-btn" id="tab-btn-realtime" onclick="switchTab('realtime')">实时盯盘 · 气象溯源 · 预警巡检</button>
  </div>
</header>

<div class="container">
  <!-- ================= 标签页 1：按日统计 ================= -->
  <div id="panel-daily" class="panel active">
    <div class="toolbar">
      <button class="btn sec" onclick="selectQuickDate(0)">今日</button>
      <button class="btn sec" onclick="selectQuickDate(-1)">昨日</button>
      <label for="daily-date">选择日期：</label>
      <input type="date" id="daily-date">
      <button class="btn" id="btn-daily-load" onclick="loadDaily(false)">查询</button>
      <button class="btn sec" id="btn-daily-force" onclick="loadDaily(true)">补拉缺失时段</button>
      <label><input type="checkbox" id="chk-show-ref" checked onchange="reRenderDaily()"> 显示周边及县城参照站</label>
      <button class="btn green" id="btn-daily-excel" onclick="exportDailyExcel()">导出小时统计Excel</button>
      <label for="single-town-select">单镇24h：</label>
      <select id="single-town-select" onchange="renderSingleTownHourly()">
        <option value="849">竖岗镇</option>
        <option value="850">玉皇庙镇</option>
        <option value="851">四所楼镇</option>
        <option value="852">朱砂镇</option>
        <option value="853">长智镇</option>
        <option value="854">冯庄乡</option>
        <option value="855">孙营乡</option>
        <option value="856">大岗李乡</option>
        <option value="857">邸阁乡</option>
        <option value="858">练城乡</option>
        <option value="859">厉庄乡</option>
      </select>
      <button class="btn green" id="btn-cz-excel" onclick="exportChangzhiExcel()">生成该镇24小时Excel</button>
      <div class="status-bar" id="daily-status"></div>
    </div>

    <div class="card">
      <h2 id="single-town-title">竖岗镇 24 小时逐时数据</h2>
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

  <!-- ================= 标签页 2：实时盯盘 · 气象溯源 · 预警巡检 ================= -->
  <div id="panel-realtime" class="panel">
    <div class="toolbar">
      <button class="btn" id="btn-rt-refresh" onclick="loadRealtime()">立即刷新</button>
      <label><input type="checkbox" id="chk-auto-rt" checked onchange="toggleAutoRefresh()"> 每5分钟自动刷新</label>
      <label>PM2.5超标线：<input type="number" id="thr-pm25" value="75" min="1" onchange="saveThresholds()"></label>
      <label>PM10超标线：<input type="number" id="thr-pm10" value="150" min="1" onchange="saveThresholds()"></label>
      <label>预警范围：
        <select id="alert-scope" onchange="renderRealtime()">
          <option value="tongxu">通许及周边参照</option>
          <option value="all">全市全部站点</option>
        </select>
      </label>
      <div class="status-bar" id="rt-status"></div>
    </div>

    <div id="rt-summary-cards" class="dash-grid"></div>

    <div class="card">
      <h2>异常与超标自动预警</h2>
      <div id="rt-alerts" class="alert-grid"><div class="empty">正在加载...</div></div>
    </div>

    <div class="card">
      <h2>5 分钟级实时盯盘（市 / 县标准站，含通许地税局 · 通许实验小学）</h2>
      <div class="table-wrap" id="rt-minute-wrap"><div class="empty">暂无数据</div></div>
    </div>

    <div class="card">
      <h2>全网最新整点全站点六参看板</h2>
      <div class="filter-pills" id="rt-cat-pills">
        <button class="pill-btn active" data-cat="tongxu_all" onclick="setHourlyCat('tongxu_all')">通许全县及周边</button>
        <button class="pill-btn" data-cat="tongxu_11" onclick="setHourlyCat('tongxu_11')">通许11考核乡镇</button>
        <button class="pill-btn" data-cat="county_town_park" onclick="setHourlyCat('county_town_park')">各县城关镇与集聚区</button>
        <button class="pill-btn" data-cat="urban_other" onclick="setHourlyCat('urban_other')">市区及区属乡办</button>
        <button class="pill-btn" data-cat="all" onclick="setHourlyCat('all')">全市全部站点</button>
      </div>
      <div class="table-wrap" id="rt-hourly-wrap"><div class="empty">暂无数据</div></div>
    </div>
  </div>
</div>

<script>
const $ = id => document.getElementById(id);
function fmtVal(v){ return (v===null || v===undefined || v==='') ? '' : v; }

function switchTab(name){
  ['daily','realtime'].forEach(t=>{
    $('tab-btn-'+t).classList.toggle('active', t===name);
    $('panel-'+t).classList.toggle('active', t===name);
  });
  if(name==='realtime' && !lastRtData){
    loadRealtime();
  }
}

// ---------------- Tab 1: 按日统计 ----------------
let lastDailyData = null;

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
  setDailyStatus(force ? `正在补拉 ${dateStr} 缺失时段（已有数据保持不变）...` : `正在加载 ${dateStr} 24小时数据...`);
  fetch(`/api/daily?date=${encodeURIComponent(dateStr)}&force=${force?1:0}`)
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setDailyStatus('加载失败：'+d.error, 'err'); return; }
      lastDailyData = d;
      const msg = d.fetched_hours > 0
        ? `${d.date} 加载完成（新拉 ${d.fetched_hours} 个缺失时段，保留 ${d.skipped_hours} 个已有时段）`
        : `${d.date} 加载完成（本机缓存，无需联网拉取）`;
      setDailyStatus(msg, 'ok');
      reRenderDaily();
    })
    .catch(e=> setDailyStatus('请求异常：'+e, 'err'))
    .finally(()=>{
      $('btn-daily-load').disabled = false;
      $('btn-daily-force').disabled = false;
    });
}

function reRenderDaily(){
  if(!lastDailyData) return;
  renderSingleTownHourly();
  renderTongxuHourly('tx-pm25-wrap', lastDailyData.rows, lastDailyData.ref_rows, lastDailyData.avg_row, 'pm25', 'avg_pm25', 'worst_pm25', 'worst_avg_pm25');
  renderTongxuHourly('tx-pm10-wrap', lastDailyData.rows, lastDailyData.ref_rows, lastDailyData.avg_row, 'pm10', 'avg_pm10', 'worst_pm10', 'worst_avg_pm10');
}

function renderSingleTownHourly(){
  if(!lastDailyData || !lastDailyData.rows || !lastDailyData.rows.length) return;
  const sel = $('single-town-select');
  const mn = sel ? sel.value : '849';
  const row = lastDailyData.rows.find(r=>r.mn === mn) || lastDailyData.rows[0];
  $('single-town-title').textContent = `${row.short} 24 小时逐时数据`;
  let html = '<table class="cz-table"><thead>';
  html += '<tr><th class="seg" colspan="3">00:00 ~ 11:00</th><th class="seg" colspan="3">12:00 ~ 23:00</th></tr>';
  html += '<tr><th>时段</th><th>PM2.5</th><th>PM10</th><th>时段</th><th>PM2.5</th><th>PM10</th></tr>';
  html += '</thead><tbody>';
  for(let i=0;i<12;i++){
    const h1 = String(i).padStart(2,'0') + ':00';
    const h2 = String(i+12).padStart(2,'0') + ':00';
    html += `<tr>
      <td>${h1}</td><td>${fmtVal(row.pm25[i])}</td><td>${fmtVal(row.pm10[i])}</td>
      <td>${h2}</td><td>${fmtVal(row.pm25[i+12])}</td><td>${fmtVal(row.pm10[i+12])}</td>
    </tr>`;
  }
  html += '</tbody></table>';
  $('cz-hourly-wrap').innerHTML = html;
}

function renderTongxuHourly(elId, rows, refRows, avgRow, key, avgKey, worstKey, worstAvgKey){
  let html = '<table class="hourly-table"><thead><tr><th>序号</th><th class="left">乡镇</th>';
  for(let h=0;h<24;h++) html += `<th>${String(h).padStart(2,'0')}时</th>`;
  html += '<th>日均</th></tr></thead><tbody>';
  rows.forEach(r=>{
    html += `<tr><td>${r.idx}</td><td class="left">${r.short}</td>`;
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
  if($('chk-show-ref').checked && refRows && refRows.length){
    html += `<tr class="ref-sep-row"><td colspan="27">周边及县城参照站点（不计入11乡镇均值与倒数排名）</td></tr>`;
    refRows.forEach(r=>{
      html += `<tr class="ref-row"><td>参${r.idx}</td><td class="left">${r.short}<span class="tag-ref">${r.tag}</span></td>`;
      r[key].forEach(v=>{ html += `<td>${fmtVal(v)}</td>`; });
      html += `<td><strong>${fmtVal(r[avgKey])}</strong></td></tr>`;
    });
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
  const sel = $('single-town-select');
  const mn = sel ? sel.value : '849';
  const townName = sel && sel.options[sel.selectedIndex] ? sel.options[sel.selectedIndex].text : '单乡镇';
  $('btn-cz-excel').disabled = true;
  setDailyStatus(`正在生成 ${townName} ${dateStr} 24小时 Excel...`);
  fetch(`/api/export_changzhi_hourly?date=${encodeURIComponent(dateStr)}&mn=${encodeURIComponent(mn)}`, {method:'POST'})
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setDailyStatus('生成失败：'+d.error, 'err'); return; }
      const dlUrl = `/api/download_changzhi_hourly?date=${encodeURIComponent(dateStr)}&mn=${encodeURIComponent(mn)}`;
      showDownloadStatus(dlUrl, d.filename);
      triggerDownload(dlUrl, d.filename);
    })
    .catch(e=> setDailyStatus('生成异常：'+e, 'err'))
    .finally(()=>{ $('btn-cz-excel').disabled = false; });
}

// ---------------- Tab 2: 实时盯盘 · 气象溯源 · 预警巡检 ----------------
let lastRtData = null;
let curHourlyCat = 'tongxu_all';
let rtTimer = null;

function initThresholds(){
  const p25 = localStorage.getItem('air_thr_pm25');
  const p10 = localStorage.getItem('air_thr_pm10');
  if(p25) $('thr-pm25').value = p25;
  if(p10) $('thr-pm10').value = p10;
}

function saveThresholds(){
  localStorage.setItem('air_thr_pm25', $('thr-pm25').value || '75');
  localStorage.setItem('air_thr_pm10', $('thr-pm10').value || '150');
  renderRealtime();
}

function setRtStatus(msg, cls=''){
  const el = $('rt-status');
  el.textContent = msg;
  el.className = 'status-bar' + (cls ? ' '+cls : '');
}

function toggleAutoRefresh(){
  if(rtTimer){ clearInterval(rtTimer); rtTimer = null; }
  if($('chk-auto-rt').checked){
    rtTimer = setInterval(()=>{
      if($('panel-realtime').classList.contains('active')) loadRealtime();
    }, 300000);
  }
}

function loadRealtime(){
  $('btn-rt-refresh').disabled = true;
  setRtStatus('正在同步 5 分钟实时数据、气象五参数及最新整点 116 站数据...');
  fetch('/api/realtime_overview')
    .then(r=>r.json())
    .then(d=>{
      if(d.error){ setRtStatus('加载失败：'+d.error, 'err'); return; }
      lastRtData = d;
      setRtStatus(`已刷新（${d.fetched_at}）· 最新整点发布：${d.hour_time}`, 'ok');
      renderRealtime();
    })
    .catch(e=> setRtStatus('请求异常：'+e, 'err'))
    .finally(()=>{ $('btn-rt-refresh').disabled = false; });
}

function setHourlyCat(cat){
  curHourlyCat = cat;
  document.querySelectorAll('#rt-cat-pills .pill-btn').forEach(b=>{
    b.classList.toggle('active', b.dataset.cat === cat);
  });
  renderHourlyBoard();
}

function renderRealtime(){
  if(!lastRtData) return;
  renderSummaryCards();
  renderAlerts();
  renderMinuteTable();
  renderHourlyBoard();
}

function renderSummaryCards(){
  const d = lastRtData;
  const cz = d.changzhi || {};
  const wx = d.weather || {};
  const up = d.upwind || {};

  const w25Badge = cz.tx_worst_pm25 ? `<span class="worst-rank">倒${cz.tx_worst_pm25}</span>` : '';
  const w10Badge = cz.tx_worst_pm10 ? `<span class="worst-rank">倒${cz.tx_worst_pm10}</span>` : '';
  const rankInfo = (cz.tx_rank_pm25 || cz.tx_rank_pm10)
    ? `通许11乡镇顺位：PM2.5 第${cz.tx_rank_pm25 || '--'}名 · PM10 第${cz.tx_rank_pm10 || '--'}名`
    : '暂无通许顺位';

  let card1 = `<div class="stat-card self">
    <div class="st-title"><span>长智镇最新整点状态</span><span class="st-time">${cz.rec_time || d.hour_time}</span></div>
    <div class="metric-row">
      <div class="metric-box"><div class="m-label">PM2.5</div><div class="m-val">${cz.pm25 ?? '--'}${w25Badge}</div></div>
      <div class="metric-box"><div class="m-label">PM10</div><div class="m-val">${cz.pm10 ?? '--'}${w10Badge}</div></div>
      <div class="metric-box"><div class="m-label">AQI</div><div class="m-val">${cz.aqi ?? '--'} <span class="aqi-pill ${cz.aqi_cls || 'aqi-none'}">${cz.aqi_level || '无'}</span></div></div>
    </div>
    <div class="diag-box">${rankInfo} · 首要污染物：<strong>${cz.primary || '无'}</strong></div>
  </div>`;

  let card2 = `<div class="stat-card wx">
    <div class="st-title"><span>通许实时气象五参数</span><span class="st-time">${wx.wind_time || ''}</span></div>
    <div class="metric-row">
      <div class="metric-box"><div class="m-label">风向 (${wx.source_wind || ''})</div><div class="m-val">${wx.dir_label || '--'}</div></div>
      <div class="metric-box"><div class="m-label">风速</div><div class="m-val">${wx.ws !== null && wx.ws !== undefined ? wx.ws + ' m/s' : '--'}</div></div>
      <div class="metric-box"><div class="m-label">湿度</div><div class="m-val">${wx.hu !== null && wx.hu !== undefined ? wx.hu + '%' : '--'}</div></div>
    </div>
    <div class="diag-box">市区气温：<strong>${wx.ta !== null && wx.ta !== undefined ? wx.ta + ' ℃' : '--'}</strong> · 气压：<strong>${wx.pa !== null && wx.pa !== undefined ? wx.pa + ' hPa' : '--'}</strong>${wx.wd !== null && wx.wd !== undefined ? ` · 风向角 ${wx.wd}°` : ''}</div>
  </div>`;

  let chipsHtml = '';
  (up.surround || []).forEach(s=>{
    const cls = s.is_upwind ? 'compass-chip upwind-hit' : 'compass-chip';
    chipsHtml += `<span class="${cls}">${s.dir}·${s.name.replace('通许','').replace('祥符','').replace('杞县','')}: ${s.pm25 ?? '--'}/${s.pm10 ?? '--'}</span>`;
  });

  let card3 = `<div class="stat-card upwind">
    <div class="st-title"><span>上风向传输溯源（以长智镇为中心）</span><span class="st-time">${up.dir_label || ''}</span></div>
    <div class="diag-box" style="margin-top:0">${up.diagnosis || ''}</div>
    <div class="compass-grid">${chipsHtml}</div>
  </div>`;

  $('rt-summary-cards').innerHTML = card1 + card2 + card3;
}

function renderAlerts(){
  const d = lastRtData;
  const thr25 = parseFloat($('thr-pm25').value || '75');
  const thr10 = parseFloat($('thr-pm10').value || '150');
  const scope = $('alert-scope').value;
  const inScope = (cat, isTx) => scope === 'all' || cat === 'tongxu_11' || cat === 'tongxu_ref' || isTx;

  const exceeds = [];
  d.hourly_stations.forEach(s=>{
    if(!inScope(s.category, false)) return;
    if((s.pm25 !== null && s.pm25 > thr25) || (s.pm10 !== null && s.pm10 > thr10)){
      exceeds.push(`[整点] ${s.name}：PM2.5=${s.pm25 ?? '--'} / PM10=${s.pm10 ?? '--'}`);
    }
  });
  d.minute_rt.forEach(s=>{
    if(!inScope('minute_rt', s.is_tongxu)) return;
    if((s.pm25 !== null && s.pm25 > thr25) || (s.pm10 !== null && s.pm10 > thr10)){
      exceeds.push(`[5分钟] ${s.name}：PM2.5=${s.pm25 ?? '--'} / PM10=${s.pm10 ?? '--'}`);
    }
  });

  const invs = d.anomalies.inversions.filter(x=>inScope(x.category, x.mn==='83'||x.mn==='85'));
  const offs = d.anomalies.offlines.filter(x=>inScope(x.category, false));
  const qcs = d.anomalies.qc_faults.filter(x=>scope==='all' || x.is_tongxu);

  const listOrNone = (arr, formatter) => arr.length
    ? `<ul class="alert-list">${arr.map(x=>`<li>${formatter(x)}</li>`).join('')}</ul>`
    : '<div style="font-size:12px;color:#64748b">当前范围内无异常</div>';

  $('rt-alerts').innerHTML = `
    <div class="alert-col red">
      <h3>超标告警 (${exceeds.length})</h3>
      ${listOrNone(exceeds, x=>x)}
    </div>
    <div class="alert-col orange">
      <h3>PM2.5 &gt; PM10 倒挂 (${invs.length})</h3>
      ${listOrNone(invs, x=>`[${x.source}] ${x.name}：PM2.5=${x.pm25} &gt; PM10=${x.pm10}`)}
    </div>
    <div class="alert-col yellow">
      <h3>断线缺测 / 仪器质控 (${offs.length + qcs.length})</h3>
      ${listOrNone(
        offs.map(x=>`[断线] ${x.name}（PM2.5/PM10均无数据）`).concat(qcs.map(x=>`[质控] ${x.name}：${x.issues.join('，')}`)),
        x=>x
      )}
    </div>
  `;
}

function renderMinuteTable(){
  const rows = lastRtData.minute_rt || [];
  if(!rows.length){ $('rt-minute-wrap').innerHTML = '<div class="empty">暂无 5 分钟实时数据</div>'; return; }
  let html = '<table><thead><tr><th>站点</th><th>采集时间</th><th>PM2.5</th><th>PM10</th><th>O3</th><th>NO2</th><th>SO2</th><th>CO</th><th>风向/风速</th><th>湿度</th><th>质控状态</th></tr></thead><tbody>';
  rows.forEach(r=>{
    const cls = r.is_tongxu ? ' class="self-row"' : '';
    const badges = [];
    if(r.inversion) badges.push('<span class="badge-inv">倒挂</span>');
    r.qc_issues.forEach(q=>badges.push(`<span class="badge-warn">${q}</span>`));
    if(!badges.length) badges.push('<span class="badge-ok">正常</span>');
    const windStr = (r.ws !== null || r.wd !== null) ? `${r.dir_label} ${r.ws ?? '--'}m/s` : '--';
    html += `<tr${cls}>
      <td class="left">${r.name}${r.is_tongxu ? '<span class="tag-self">通许</span>' : ''}</td>
      <td>${r.rec_time}</td>
      <td><strong>${fmtVal(r.pm25)}</strong></td>
      <td><strong>${fmtVal(r.pm10)}</strong></td>
      <td>${fmtVal(r.o3)}</td><td>${fmtVal(r.no2)}</td><td>${fmtVal(r.so2)}</td><td>${fmtVal(r.co)}</td>
      <td>${windStr}</td>
      <td>${r.hu !== null ? r.hu + '%' : '--'}</td>
      <td>${badges.join(' ')}</td>
    </tr>`;
  });
  html += '</tbody></table>';
  $('rt-minute-wrap').innerHTML = html;
}

function renderHourlyBoard(){
  const d = lastRtData;
  if(!d) return;
  let rows = d.hourly_stations || [];
  if(curHourlyCat === 'tongxu_all'){
    rows = rows.filter(r=>r.category === 'tongxu_11' || r.category === 'tongxu_ref');
  }else if(curHourlyCat !== 'all'){
    rows = rows.filter(r=>r.category === curHourlyCat);
  }
  if(!rows.length){ $('rt-hourly-wrap').innerHTML = '<div class="empty">当前分类暂无站点数据</div>'; return; }

  const catLabels = {tongxu_11:'通许考核', tongxu_ref:'参照站点', county_town_park:'城关/园区', urban_other:'市区/乡办'};
  let html = '<table><thead><tr><th>MN</th><th class="left">站点名称</th><th>分类</th><th>AQI</th><th>首要污染物</th><th>PM2.5</th><th>PM10</th><th>O3(1H/8H)</th><th>NO2</th><th>SO2</th><th>CO</th><th>状态</th></tr></thead><tbody>';
  rows.forEach(r=>{
    const cls = r.is_self ? ' class="self-row"' : '';
    const badges = [];
    if(r.tx_worst_pm25) badges.push(`<span class="worst-rank">2.5倒${r.tx_worst_pm25}</span>`);
    if(r.tx_worst_pm10) badges.push(`<span class="worst-rank">10倒${r.tx_worst_pm10}</span>`);
    if(r.inversion) badges.push('<span class="badge-inv">倒挂</span>');
    if(r.offline) badges.push('<span class="badge-warn">断线</span>');
    if(!badges.length) badges.push('<span class="badge-ok">正常</span>');
    const o3Str = (r.o3_1h !== null || r.o3_8h !== null) ? `${r.o3_1h ?? '--'} / ${r.o3_8h ?? '--'}` : '';
    html += `<tr${cls}>
      <td>${r.mn}</td>
      <td class="left">${r.name}${r.is_self ? '<span class="tag-self">本站</span>' : ''}</td>
      <td>${catLabels[r.category] || ''}</td>
      <td>${r.aqi !== null ? `${r.aqi} <span class="aqi-pill ${r.aqi_cls}">${r.aqi_level}</span>` : ''}</td>
      <td>${r.primary}</td>
      <td><strong>${fmtVal(r.pm25)}</strong></td>
      <td><strong>${fmtVal(r.pm10)}</strong></td>
      <td>${o3Str}</td>
      <td>${fmtVal(r.no2)}</td>
      <td>${fmtVal(r.so2)}</td>
      <td>${fmtVal(r.co)}</td>
      <td>${badges.join(' ')}</td>
    </tr>`;
  });
  html += '</tbody></table>';
  $('rt-hourly-wrap').innerHTML = html;
}

initDailyDate();
initThresholds();
toggleAutoRefresh();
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
        if GUARD.handle_request(self, "GET", path, qs):
            return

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

        if path == "/api/realtime_overview":
            try:
                self._send_json(build_realtime_overview())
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
            mn = qs.get("mn", ["849"])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_changzhi_24h_excel(date_str, mn=mn)
                self._send_xlsx_file(out_path, filename)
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
            mn = qs.get("mn", ["849"])[0].strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
                self._send("日期格式错误", "text/plain; charset=utf-8", status=400)
                return
            try:
                out_path, filename = export_changzhi_24h_excel(date_str, mn=mn)
                self._send_xlsx_file(out_path, filename)
            except Exception as e:
                self._send(str(e), "text/plain; charset=utf-8", status=500)
            return

        self._send("Not Found", "text/plain; charset=utf-8", status=404)

    def _handle_export_changzhi(self, qs):
        date_str = qs.get("date", [""])[0].strip()
        mn = qs.get("mn", ["849"])[0].strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", date_str):
            self._send_json({"error": "日期格式错误，应为 YYYY-MM-DD"}, 400)
            return
        try:
            out_path, filename = export_changzhi_24h_excel(date_str, mn=mn)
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
            print(f"通许县空气质量统计服务已在运行，直接打开：{url}")
            webbrowser.open(url)
            return

    port = find_free_port(PREFERRED_PORT)
    if port == 0:
        print("错误：无法找到可用端口")
        return

    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    url = f"http://127.0.0.1:{port}/"
    print("=" * 56)
    print(f"通许县空气质量统计报告已启动：{url}")
    lan_ip = get_lan_ip()
    if lan_ip:
        print(f"局域网访问地址：http://{lan_ip}:{port}/")
    print(f"小时统计 Excel 保存目录：{DAILY_EXCEL_OUT_DIR}")
    print(f"单镇小时 Excel 保存目录：{CHANGZHI_HOURLY_OUT_DIR}")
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
