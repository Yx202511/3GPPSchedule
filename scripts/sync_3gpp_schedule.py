#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
sync_3gpp_schedule.py — GitHub Actions 定时直连 3GPP FTP 自动抓取并解析会议 Schedule
====================================================================================
全面适配 3GPP 各工作组（RAN/SA/CT）主流 Schedule 格式：
  - RAN1: 多轨道并行矩阵表（Online 3轨 / Offline 2轨 × Mon~Fri 合并表头 + 表格前标题识别 Online/Offline）
  - RAN2: 单日分组行（Monday~Friday 整行横跨）× Main Room / Brk 1~3 Room
  - RAN3: Agenda 文档内嵌简洁 Schedule 矩阵（自动排除大段 TDoc 审批表、颜色图例与行政注册表）
  - RAN4: PowerPoint (.pptx) 每页一天矩阵表（幻灯片标题含 Monday~Friday + Venue/Time 表头）
  - SA/CT 全会与子组: 双行复合表头（星期 + 日期）、Time Allocation、Excel 多 Sheet（支持 Start/End 分列及 time 对象）
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import os
import re
import tempfile
import subprocess
import shutil
import struct
import urllib.parse
import zipfile
from collections import defaultdict, deque
from datetime import date, datetime, time, timedelta, timezone
from html.parser import HTMLParser as _StdHTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests

try:
    from bs4 import BeautifulSoup
except ImportError:
    BeautifulSoup = None  # type: ignore

try:
    import openpyxl
except ImportError:
    openpyxl = None  # type: ignore

try:
    from docx import Document as DocxDocument
except ImportError:
    DocxDocument = None  # type: ignore

try:
    from pptx import Presentation as PptxPresentation
except ImportError:
    PptxPresentation = None  # type: ignore

ROOT_DIR = Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT_DIR / "config" / "meetings.json"
DATA_DIR = ROOT_DIR / "data"
MANIFEST_PATH = DATA_DIR / "manifest.json"
CALENDAR_CACHE_PATH = ROOT_DIR / "config" / "calendar_cache.json"
CALENDAR_CSV_PATH = ROOT_DIR / "config" / "meeting_calendar.csv"
CALENDAR_ICS_PATH = ROOT_DIR / "config" / "meeting_calendar.ics"

ALLOWED_EXTS = (".docx", ".doc", ".xlsx", ".xlsm", ".csv", ".pptx", ".zip")
WEEKDAY_MAP = {
    "mon": 0, "monday": 0, "周一": 0, "星期一": 0,
    "tue": 1, "tues": 1, "tuesday": 1, "周二": 1, "星期二": 1,
    "wed": 2, "wednesday": 2, "周三": 2, "星期三": 2,
    "thu": 3, "thur": 3, "thurs": 3, "thursday": 3, "周四": 3, "星期四": 3,
    "fri": 4, "friday": 4, "周五": 4, "星期五": 4,
    "sat": 5, "saturday": 5, "周六": 5, "星期六": 5,
    "sun": 6, "sunday": 6, "周日": 6, "星期日": 6,
}
WEEKDAY_CANON = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# 支持 09:00-10:30 / 09.00~10.30 / 09h00-10h30 / 9:00am-10:30am / 09:00:00-10:30:00
TIME_SLOT_RE = re.compile(
    r"(?:^|[^0-9])([01]?\d|2[0-3])[:\.h]([0-5]\d)(?::[0-5]\d)?\s*(am|pm)?\s*(?:[-–—~]|to)+\s*"
    r"([01]?\d|2[0-3])[:\.h]([0-5]\d)(?::[0-5]\d)?\s*(am|pm)?(?=$|[^0-9])",
    re.IGNORECASE,
)
# 兼容四位数字军用时间（如 0900-1030）
TIME_4D_SLOT_RE = re.compile(
    r"\b([01]\d|2[0-3])([0-5]\d)\s*[-–—~]\s*([01]\d|2[0-3])([0-5]\d)\b"
)
# 兼容 CT1/CT3/CT4/CT6/RAN5/SA3 常见的非钟点时段（Q1~Q4 / Morning / Afternoon / Evening / AM / PM / Session 1~6）
NAMED_SLOT_RE = re.compile(
    r"^(?:(?:session|slot|block|part)\s*#?\s*[1-8]|q[1-6](?:\s*[-–—~]\s*q[1-6])?|"
    r"(?:early\s+|late\s+)?(?:morning|afternoon|evening|night)(?:\s*[1-4])?|"
    r"am\s*[1-4]?|pm\s*[1-4]?|full\s*day|all\s*day)$",
    re.IGNORECASE,
)
AGENDA_RE = re.compile(
    r"(?:(?:AI|Agenda(?:\s*Item)?)\s*[:#]?\s*|\[)(\d+(?:\.\d+){1,4})(?:\])?",
    re.IGNORECASE,
)
BARE_AGENDA_RE = re.compile(r"(?:^|[\s\.])([1-9]\d?(?:\.\d+){1,3})\b")
DATE_ISO_RE = re.compile(r"\b(20\d{2})[-/\.](\d{1,2})[-/\.](\d{1,2})\b")
DATE_MDY_RE = re.compile(
    r"\b(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?(?:[,\s]+(20\d{2}))?\b|"
    r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?(?:[,\s]+(20\d{2}))?\b",
    re.IGNORECASE,
)
MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

NON_ROOM_HEADERS = {
    "", "no", "#", "registration", "deadline", "deadlines", "comments", "comment",
    "notes", "note", "status", "remark", "remarks", "duration", "mins", "min",
    "1", "2", "3", "4", "5",
}

NON_SESSION_EXACT_RE = re.compile(
    r"^(?:"
    r"-+|—+|/+|n/?a|tbd|free|empty|none|blank|6gr|"
    r"no\s+(?:meeting|session|sessions|plenary|breakout|parallel\s+offlines?(?:\s+with\s+main\s+session)?)s?|"
    r"(?:morning|afternoon|evening|mid-?morning|mid-?afternoon)?\s*(?:coffee|tea|refreshment)\s*(?:break)?|"
    r"(?:coffee|tea|lunch|plenary|short|health)\s*break|"
    r"lunch(?:\s+break)?|early\s+dinner|dinner|welcome\s+reception|social\s+event|"
    r"end\s+of\s+(?:meeting|day|session)|all\s+sessions\s+end.*"
    r")[\.\*\s]*$",
    re.IGNORECASE,
)

ADMIN_DEADLINE_RE = re.compile(
    r"\b(?:document\s+number\s+request|tdoc\s+submission\s+deadline|meeting\s+registration|"
    r"start\s+of\s+meeting|close\s+of\s+meeting|blue\s+6g)\b",
    re.IGNORECASE,
)


def now_bj_str() -> str:
    bj = timezone(timedelta(hours=8))
    return datetime.now(bj).strftime("%Y-%m-%d %H:%M (UTC+8)")


def nat_sort_key(s: str) -> List[Any]:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(s or ""))]


def make_session() -> requests.Session:
    sess = requests.Session()
    sess.headers.update({
        "User-Agent": "Mozilla/5.0 (compatible; 3GPP-Schedule-AutoSync/1.3; +https://github.com/)"
    })
    try:
        from requests.adapters import HTTPAdapter
        from urllib3.util.retry import Retry
        retry = Retry(
            total=3,
            connect=2,
            read=2,
            status=3,
            backoff_factor=1.5,
            status_forcelist=(429, 500, 502, 503, 504, 520, 521, 522, 523, 524),
            allowed_methods=frozenset(["GET", "HEAD"]),
            raise_on_status=False,
        )
        adapter = HTTPAdapter(max_retries=retry)
        sess.mount("https://", adapter)
        sess.mount("http://", adapter)
    except Exception:
        pass
    return sess


def _extract_links_with_context(html_text: str) -> List[Tuple[str, str]]:
    if BeautifulSoup is not None:
        soup = BeautifulSoup(html_text or "", "html.parser")
        out: List[Tuple[str, str]] = []
        for a in soup.find_all("a"):
            href = (a.get("href") or "").strip()
            tr = a.find_parent("tr")
            row_txt = tr.get_text(" ", strip=True) if tr else (a.get_text(" ", strip=True) + " " + str(a.next_sibling or ""))
            out.append((href, row_txt))
        return out

    class _FallbackLinkParser(_StdHTMLParser):
        def __init__(self):
            super().__init__()
            self.rows: List[Tuple[str, str]] = []
            self._cur_href: Optional[str] = None
            self._cur_buf: List[str] = []

        def handle_starttag(self, tag, attrs):
            if tag.lower() == "a":
                if self._cur_href is not None:
                    self.rows.append((self._cur_href, " ".join(self._cur_buf)))
                self._cur_href = (dict(attrs).get("href") or "").strip()
                self._cur_buf = []

        def handle_endtag(self, tag):
            if tag.lower() in ("tr", "li", "p", "br") and self._cur_href is not None:
                self.rows.append((self._cur_href, " ".join(self._cur_buf)))
                self._cur_href = None
                self._cur_buf = []

        def handle_data(self, data):
            if self._cur_href is not None:
                self._cur_buf.append(data.strip())

        def finish(self):
            if self._cur_href is not None:
                self.rows.append((self._cur_href, " ".join(self._cur_buf)))

    fp = _FallbackLinkParser()
    fp.feed(html_text or "")
    fp.finish()
    return fp.rows


def parse_ftp_directory_html(base_url: str, html_text: str) -> List[Dict[str, str]]:
    u = base_url.strip()
    if not u.endswith("/"):
        u += "/"
    u_unq = urllib.parse.unquote(u)
    u_unq_low = u_unq.lower()

    entries: List[Dict[str, str]] = []
    seen = set()

    for href, row_txt in _extract_links_with_context(html_text):
        if not href or href.startswith(("?", "#", "..")) or "?" in href:
            continue
        full_url = urllib.parse.urljoin(u, href.replace("#", "%23"))
        full_unq = urllib.parse.unquote(full_url)
        if not full_unq.lower().startswith(u_unq_low):
            continue
        rel = full_unq[len(u_unq):].strip("/")
        if not rel or "/" in rel:
            continue
        if rel.lower() in seen:
            continue
        seen.add(rel.lower())

        is_dir = href.endswith("/") or "." not in rel
        dm = re.search(r"(\d{4}[-/]\d{2}[-/]\d{2}(?:\s+\d{2}:\d{2})?)", row_txt)
        entries.append({
            "name": rel,
            "href": href,
            "url": full_url + ("/" if is_dir and not full_url.endswith("/") else ""),
            "is_dir": "1" if is_dir else "",
            "date_str": dm.group(1) if dm else "",
        })
    return entries


def list_ftp_links(sess: requests.Session, url: str, timeout: int = 20) -> List[Dict[str, str]]:
    u = url.strip()
    if not u.endswith("/"):
        u += "/"
    resp = sess.get(u, timeout=timeout)
    if resp.status_code != 200:
        return []
    return parse_ftp_directory_html(u, resp.text)



# ==============================================================================
# 3GPP 官方会议日历自动拉取、解析与本地缓存 (补全 start_date / end_date / location)
# ==============================================================================
PORTAL_GET_MEETINGS_URL = "https://portal.3gpp.org/webservices/Rest/Meetings.svc/GetMeetings"
OFFICIAL_CALENDAR_URLS = [
    "https://portal.3gpp.org/webapp/meetingCalendar/export.ics",
    "https://www.3gpp.org/ftp/Information/Meetings/3GPP_Meetings.ics",
]


def _normalize_meeting_code_key(code: str) -> str:
    """将 'RAN2#136', 'TSGR2_136', 'R2-136', 'CT6-127', 'SA#114 (RF)' 归一为标准键如 'RAN2#136'"""
    s = re.sub(r"\s*\((?:RF|SIG|Plenary|Latest)\)\s*", "", str(code or ""), flags=re.IGNORECASE).strip()
    m = re.match(r"^(?:TSG)?(RAN[1-6]?|SA[1-6]?|CT[1-6]?|R[1-6]?|S[1-6]?|C[1-6]?)[#_\-\s]*0*(\d+[a-z]*)\b", s, re.IGNORECASE)
    if not m:
        return s.upper()
    wg_raw = m.group(1).upper()
    num = m.group(2).lower()
    if re.match(r"^R[1-6]$", wg_raw):
        wg_raw = "RAN" + wg_raw[1:]
    elif wg_raw == "R":
        wg_raw = "RAN"
    elif re.match(r"^S[1-6]$", wg_raw):
        wg_raw = "SA" + wg_raw[1:]
    elif wg_raw == "S":
        wg_raw = "SA"
    elif re.match(r"^C[1-6]$", wg_raw):
        wg_raw = "CT" + wg_raw[1:]
    elif wg_raw == "C":
        wg_raw = "CT"
    return f"{wg_raw}#{num}"


def _parse_ics_calendar(ics_text: str) -> Dict[str, Dict[str, str]]:
    """解析标准 iCalendar (.ics) 中的 3GPP 会议 VEVENT -> {meeting_code_key: {start_date, end_date, location}}"""
    # 展开 RFC5545 折行
    unfolded = re.sub(r"\r?\n[ \t]", "", ics_text or "")
    out: Dict[str, Dict[str, str]] = {}
    for block in re.findall(r"BEGIN:VEVENT(.*?)END:VEVENT", unfolded, flags=re.DOTALL | re.IGNORECASE):
        summary = ""
        dtstart = ""
        dtend = ""
        location = ""
        for line in block.splitlines():
            if ":" not in line:
                continue
            k_part, v_part = line.split(":", 1)
            k = k_part.split(";", 1)[0].strip().upper()
            v = v_part.strip()
            if k == "SUMMARY":
                summary = v.replace("\\,", ",").replace("\\;", ";")
            elif k == "LOCATION":
                location = v.replace("\\,", ",").replace("\\;", ";").strip()
            elif k == "DTSTART":
                m_d = re.match(r"^(\d{4})(\d{2})(\d{2})", v)
                if m_d:
                    dtstart = f"{m_d.group(1)}-{m_d.group(2)}-{m_d.group(3)}"
            elif k == "DTEND":
                m_d = re.match(r"^(\d{4})(\d{2})(\d{2})", v)
                if m_d:
                    # iCalendar 全天事件的 DTEND 为独占次日，减 1 天得到真实结束日
                    try:
                        d_end = datetime(int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3)))
                        if "T" not in v:
                            d_end -= timedelta(days=1)
                        dtend = d_end.strftime("%Y-%m-%d")
                    except ValueError:
                        pass
        if not summary or not dtstart:
            continue
        # 从 SUMMARY 中匹配如 "3GPP TSG RAN WG2 #136" / "RAN2#136" / "SA2#178" / "CT1#164" / "TSG SA #114"
        m_sum = re.search(
            r"\b(?:TSG[\s\-]*)?(RAN|SA|CT)(?:\s*WG)?([1-6])?\s*(?:Meeting\s*)?#\s*0*(\d+[a-z]*)\b",
            summary,
            re.IGNORECASE,
        )
        if not m_sum:
            continue
        wg_code = m_sum.group(1).upper() + (m_sum.group(2) or "")
        mt_key = f"{wg_code}#{m_sum.group(3).lower()}"
        if dtend and dtend < dtstart:
            dtend = dtstart
        out[mt_key] = {
            "start_date": dtstart,
            "end_date": dtend or dtstart,
            "location": location,
        }
    return out


def _parse_cal_date_str(val: str) -> str:
    """将 3GPP Portal CSV 中常见的日期格式归一为 YYYY-MM-DD"""
    s = str(val or "").strip()
    if not s:
        return ""
    # YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD (可能带时间)
    m = re.match(r"^(20\d{2})[-/\. ](\d{1,2})[-/\. ](\d{1,2})(?:\b|T|\s)", s)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))).strftime("%Y-%m-%d")
        except ValueError:
            pass
    # DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY (ETSI/3GPP 欧洲日期习惯)
    m2 = re.match(r"^(\d{1,2})[-/\.](\d{1,2})[-/\.](20\d{2})(?:\b|\s)", s)
    if m2:
        a, b, yr = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        try:
            # 若第一个数 > 12 必为日；否则优先按 DD/MM/YYYY（ETSI 标准）
            if a > 12:
                return datetime(yr, b, a).strftime("%Y-%m-%d")
            elif b > 12:
                return datetime(yr, a, b).strftime("%Y-%m-%d")
            return datetime(yr, b, a).strftime("%Y-%m-%d")
        except ValueError:
            pass
    # DD-MMM-YYYY / DD MMM YYYY / MMM DD, YYYY
    m3 = re.search(
        r"\b(\d{1,2})[\-\s]+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[\-\s,]+(20\d{2})\b|"
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[\-\s]+(\d{1,2})[\-\s,]+(20\d{2})\b",
        s,
        re.IGNORECASE,
    )
    if m3:
        try:
            if m3.group(1):
                return datetime(int(m3.group(3)), MONTH_MAP[m3.group(2).lower()[:3]], int(m3.group(1))).strftime("%Y-%m-%d")
            return datetime(int(m3.group(6)), MONTH_MAP[m3.group(4).lower()[:3]], int(m3.group(5))).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return ""


def _extract_meeting_key_from_row(name_text: str, group_text: str = "") -> str:
    """从 Portal JSON / CSV 的 Title 与 TB/Group 提取标准会议键（兼容 3GPPRAN1#128 / RAN1#128-bis / 3GPPSA2#178-AH-e）"""
    for cand in (name_text.strip(), f"{group_text} {name_text}".strip()):
        if not cand:
            continue
        c_clean = re.sub(r"^(?:3GPP[\s\-_]*)+", "", cand, flags=re.IGNORECASE).strip()
        m = re.search(
            r"\b(?:TSG[\s\-_]*)?(RAN|SA|CT)(?:[\s\-_]*WG)?([1-6])?[\s\-_]*(?:Meeting[\s\-_]*)?(?:#|[-_]|(?:\s+#?))0*(\d{2,4})(?:-?(bis|ter|e)\b)?",
            c_clean,
            re.IGNORECASE,
        )
        if m:
            wg = m.group(1).upper() + (m.group(2) or "")
            sfx = (m.group(4) or "").lower()
            return f"{wg}#{m.group(3)}{sfx}"
        m2 = re.search(
            r"\b(?:TSG)?(R[1-6]?|S[1-6]?|C[1-6]?)[#_\-]0*(\d{2,4})(?:-?(bis|ter|e)\b)?",
            c_clean,
            re.IGNORECASE,
        )
        if m2:
            sfx = (m2.group(3) or "").lower()
            return _normalize_meeting_code_key(f"{m2.group(1)}#{m2.group(2)}{sfx}")
    m_num = re.search(r"#?0*(\d{2,4})(?:-?(bis|ter|e)\b)?", name_text.strip(), re.IGNORECASE)
    if m_num and group_text.strip():
        sfx = (m_num.group(2) or "").lower()
        return _normalize_meeting_code_key(f"{group_text.strip()}#{m_num.group(1)}{sfx}")
    return ""


def _parse_csv_calendar(csv_text: str) -> Dict[str, Dict[str, str]]:
    """解析 3GPP Portal 导出的 meeting_calendar.csv（全面兼容 TITLE;TYPE;DATES;LOCATION;CTRY;STATUS 格式）"""
    txt = (csv_text or "").lstrip("\ufeff")
    if not txt.strip():
        return {}
    first_line = txt.splitlines()[0]
    delim = ";" if (first_line.count(";") > first_line.count(",")) else ","

    rows = list(csv.reader(io.StringIO(txt), delimiter=delim))
    if len(rows) < 2:
        return {}

    headers = [str(h or "").strip().lower() for h in rows[0]]

    def _find_col(candidates: Tuple[str, ...]) -> int:
        for kw in candidates:
            for idx, h in enumerate(headers):
                if h == kw:
                    return idx
        for kw in candidates:
            for idx, h in enumerate(headers):
                if kw in h:
                    return idx
        return -1

    col_name = _find_col(("title", "meeting", "meeting name", "name", "subject", "code"))
    col_type = _find_col(("type",))
    col_group = _find_col(("group", "wg", "working group", "tsg", "committee"))
    col_start = _find_col(("start date", "start", "from", "begin", "dates", "date"))
    col_end = _find_col(("end date", "end", "to", "until", "finish"))
    col_loc = _find_col(("location", "venue", "place"))
    col_city = _find_col(("city", "town"))
    col_country = _find_col(("country", "ctry"))
    col_status = _find_col(("status", "state"))

    if col_name < 0 or col_start < 0:
        return {}

    out: Dict[str, Dict[str, str]] = {}
    is_ordinary_map: Dict[str, bool] = {}

    for row in rows[1:]:
        if not row or not any(c.strip() for c in row):
            continue

        def _get(ci: int) -> str:
            return row[ci].strip() if (0 <= ci < len(row)) else ""

        st = _get(col_status).lower()
        if st and ("cancel" in st or "postpon" in st):
            continue

        name_v = _get(col_name)
        grp_v = _get(col_group)
        type_v = _get(col_type).upper()
        # 严格过滤 Ad-Hoc / Workshop / LI / SWG 专题会，避免污染正式例会会期（如 SA2#178-AH-e 污染 SA2#178）
        is_ah = (type_v in ("AH", "WS")) or bool(re.search(r"(?:-AH\b|\(AH\)|-LI\b|\bSWG\b|Webinar|Workshop)", name_v, re.IGNORECASE))
        if is_ah:
            continue

        mt_key = _extract_meeting_key_from_row(name_v, grp_v)
        if not mt_key:
            continue

        raw_start_cell = _get(col_start)
        raw_end_cell = _get(col_end) if (col_end >= 0 and col_end != col_start) else ""

        # 支持合并区间列（如 "2027-01-25 09:00 - 2027-01-29 17:00"）
        m_range = re.search(r"(20\d{2}[-/\.]\d{1,2}[-/\.]\d{1,2}).*?(?:[-–—~]|to).*?(20\d{2}[-/\.]\d{1,2}[-/\.]\d{1,2})", raw_start_cell, re.IGNORECASE)
        if m_range:
            start_d = _parse_cal_date_str(m_range.group(1))
            end_d = _parse_cal_date_str(m_range.group(2)) or start_d
        else:
            start_d = _parse_cal_date_str(raw_start_cell)
            end_d = _parse_cal_date_str(raw_end_cell) or start_d

        if not start_d:
            continue
        if end_d < start_d:
            end_d = start_d

        loc = _get(col_loc)
        ctry = _get(col_country)
        if ctry.lower() in ("null", "none", "n/a", "-"):
            ctry = ""
        if not loc:
            city = _get(col_city)
            loc = ", ".join(x for x in (city, ctry) if x)
        elif ctry and ctry.lower() not in loc.lower() and loc.lower() != "online":
            loc = f"{loc}, {ctry}"

        # 若该会议键已存有正式例会（OR），不让 Ad-Hoc（AH）覆盖它
        if mt_key in out and is_ordinary_map.get(mt_key) and is_ah:
            continue
        out[mt_key] = {
            "start_date": start_d,
            "end_date": end_d,
            "location": loc,
        }
        is_ordinary_map[mt_key] = not is_ah
    return out


def _parse_portal_meetings_json(records: List[Dict[str, Any]]) -> Dict[str, Dict[str, str]]:
    """解析 3GPP Portal REST 接口 GetMeetings 返回的 JSON 列表 -> {meeting_code_key: {start_date, end_date, location}}"""
    out: Dict[str, Dict[str, str]] = {}
    is_ordinary_map: Dict[str, bool] = {}

    for rec in records or []:
        if not isinstance(rec, dict):
            continue
        status_v = str(rec.get("Status") or "").strip().lower()
        if status_v and ("cancel" in status_v or "postpon" in status_v):
            continue

        title_v = str(rec.get("Title") or rec.get("ShortTitle") or "").strip()
        tb_v = str(rec.get("TB") or "").strip()
        type_v = str(rec.get("Type") or "").strip().upper()
        is_ah = (type_v in ("AH", "WS")) or bool(re.search(r"(?:-AH\b|\(AH\)|-LI\b|\bSWG\b|Webinar|Workshop)", title_v, re.IGNORECASE))
        if is_ah:
            continue

        mt_key = _extract_meeting_key_from_row(title_v, tb_v)
        if not mt_key:
            continue

        start_d = _parse_cal_date_str(str(rec.get("StartDate") or ""))
        if not start_d:
            continue
        end_d = _parse_cal_date_str(str(rec.get("EndDate") or "")) or start_d
        if end_d < start_d:
            end_d = start_d

        # 优先使用有效的 LocFreeText（如 "Kobe, JP"、"Incheon, KR"），过滤掉内部申请备注
        loc_free = str(rec.get("LocFreeText") or "").strip()
        if "requested via web application" in loc_free.lower():
            loc_free = ""
        loc_main = str(rec.get("Location") or "").strip()
        ctry = str(rec.get("Country") or "").strip()
        if ctry.lower() in ("null", "none", "n/a", "-"):
            ctry = ""

        if loc_free:
            loc = loc_free
        elif loc_main:
            if ctry and ctry.lower() not in loc_main.lower() and loc_main.lower() != "online":
                loc = f"{loc_main}, {ctry}"
            else:
                loc = loc_main
        else:
            loc = ctry

        if mt_key in out and is_ordinary_map.get(mt_key) and is_ah:
            continue
        out[mt_key] = {
            "start_date": start_d,
            "end_date": end_d,
            "location": loc,
        }
        is_ordinary_map[mt_key] = not is_ah
    return out


def _fetch_portal_meetings_calendar(sess: requests.Session) -> Dict[str, Dict[str, str]]:
    """
    免登录直连 3GPP Portal REST 接口 (GetMeetings)，自动拉取 过去 6 个月 ~ 未来 12 个月 的全部 3GPP 会议日历。
    """
    now_dt = datetime.now(timezone(timedelta(hours=8)))
    start_str = (now_dt - timedelta(days=180)).strftime("%Y-%m-%d 00:00:00")
    end_str = (now_dt + timedelta(days=365)).strftime("%Y-%m-%d 00:00:00")

    headers = {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json;charset=UTF-8",
        "Origin": "https://portal.3gpp.org",
        "Referer": "https://portal.3gpp.org/",
    }

    all_records: List[Dict[str, Any]] = []
    page_size = 200
    for page_idx in range(6):
        payload = {
            "getMeetingsInput": {
                "StartRow": page_idx * page_size,
                "ResultsPerPage": page_size,
                "SortBy": "Date",
                "SortAscending": True,
                "StartDate": start_str,
                "EndDate": end_str,
                "Tbs": [369],
                "IncludeChildTbs": True,
                "IncludeNonTBMeetings": False,
                "Reference": "",
                "Registered": False,
            }
        }
        try:
            resp = sess.post(PORTAL_GET_MEETINGS_URL, json=payload, headers=headers, timeout=(6, 10))
            if resp.status_code != 200:
                break
            data = resp.json()
            if isinstance(data, dict) and isinstance(data.get("d"), list):
                batch = data["d"]
            elif isinstance(data, list):
                batch = data
            else:
                break
            if not batch:
                break
            all_records.extend(batch)
            if len(batch) < page_size:
                break
        except Exception as ex:
            print(f"[WARN] 调用 3GPP Portal GetMeetings 第 {page_idx + 1} 页失败: {ex}")
            break

    if not all_records:
        return {}
    return _parse_portal_meetings_json(all_records)


def load_3gpp_official_calendar(sess: requests.Session) -> Dict[str, Dict[str, str]]:
    """
    加载 3GPP 官方会议日历（自动优先在线拉取 + 本地离线兜底）：
      1) 先加载 config/calendar_cache.json、config/meeting_calendar.ics、config/meeting_calendar.csv 作为离线兜底
      2) 自动免登录调用 3GPP Portal GetMeetings REST 接口拉取 过去 6 个月 ~ 未来 12 个月 的最新会议日历并覆盖更新
      3) 回写 config/calendar_cache.json 缓存
    """
    cal_map: Dict[str, Dict[str, str]] = {}

    # 1. 历史缓存兜底
    if CALENDAR_CACHE_PATH.is_file():
        try:
            raw_c = json.loads(CALENDAR_CACHE_PATH.read_text(encoding="utf-8"))
            if isinstance(raw_c, dict):
                for k, v in raw_c.items():
                    if isinstance(v, dict) and v.get("start_date"):
                        cal_map[_normalize_meeting_code_key(k)] = {
                            "start_date": str(v.get("start_date") or ""),
                            "end_date": str(v.get("end_date") or ""),
                            "location": str(v.get("location") or ""),
                        }
        except Exception:
            pass

    # 2. 本地官方导出文件兜底（config/meeting_calendar.ics 与 config/meeting_calendar.csv）
    local_loaded = 0
    if CALENDAR_ICS_PATH.is_file():
        try:
            ics_txt = CALENDAR_ICS_PATH.read_text(encoding="utf-8-sig", errors="replace")
            parsed_ics = _parse_ics_calendar(ics_txt)
            if parsed_ics:
                cal_map.update(parsed_ics)
                local_loaded += len(parsed_ics)
                print(f"[CALENDAR] 已加载本地兜底日历 {CALENDAR_ICS_PATH.name}（{len(parsed_ics)} 场会议）")
        except Exception as ex:
            print(f"[WARN] 解析 {CALENDAR_ICS_PATH} 失败: {ex}")

    if CALENDAR_CSV_PATH.is_file():
        try:
            csv_txt = CALENDAR_CSV_PATH.read_text(encoding="utf-8-sig", errors="replace")
            parsed_csv = _parse_csv_calendar(csv_txt)
            if parsed_csv:
                cal_map.update(parsed_csv)
                local_loaded += len(parsed_csv)
                print(f"[CALENDAR] 已加载本地兜底日历 {CALENDAR_CSV_PATH.name}（{len(parsed_csv)} 场会议）")
        except Exception as ex:
            print(f"[WARN] 解析 {CALENDAR_CSV_PATH} 失败: {ex}")

    # 3. 在线免登录自动拉取 3GPP Portal GetMeetings（最高新鲜度，覆盖旧数据）
    fetched_cnt = 0
    portal_cal = _fetch_portal_meetings_calendar(sess)
    if portal_cal:
        cal_map.update(portal_cal)
        fetched_cnt = len(portal_cal)
        print(f"[CALENDAR] 已从 3GPP Portal GetMeetings 自动拉取 {fetched_cnt} 场会议会期（覆盖过去6个月~未来1年）")

    if (fetched_cnt > 0 or local_loaded > 0) and cal_map:
        try:
            CALENDAR_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
            CALENDAR_CACHE_PATH.write_text(json.dumps(cal_map, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")
        except Exception:
            pass
    elif cal_map:
        print(f"[CALENDAR] 使用本地缓存日历 ({len(cal_map)} 场会议)")
    else:
        print("[CALENDAR] 未获取到在线或本地日历，将仅从日程文档内部推断日期")
    return cal_map


def lookup_calendar_meta(cal_map: Dict[str, Dict[str, str]], wg_name: str, meeting_code: str) -> Dict[str, str]:
    if not cal_map or not meeting_code:
        return {"start_date": "", "end_date": "", "location": ""}
    key = _normalize_meeting_code_key(meeting_code)
    hit = cal_map.get(key)
    if hit:
        return dict(hit)
    # 兼容 wg_name + 纯数字届次
    m_num = re.search(r"#0*(\d+[a-z]*)", meeting_code, re.IGNORECASE)
    if wg_name and m_num:
        alt_key = f"{wg_name.strip().upper()}#{m_num.group(1).lower()}"
        hit = cal_map.get(alt_key)
        if hit:
            return dict(hit)
    return {"start_date": "", "end_date": "", "location": ""}


def _meeting_code_seq_key(code: str) -> Tuple[int, int, str]:
    """将 'RAN2#136' / 'RAN2#135bis' 转为可比较的届次元组 (136, 0, '') / (135, 1, 'bis')"""
    m = re.search(r"#0*(\d+)([a-z]*)", str(code or ""), re.IGNORECASE)
    if not m:
        return (-1, 0, "")
    num = int(m.group(1))
    sfx = (m.group(2) or "").lower()
    return (num, 1 if sfx else 0, sfx)



def canonical_meeting_id(meeting_code: str, fallback_id: str = "MEETING") -> str:
    """生成与本地 3GPP Hub 完全一致的规范会议 ID（如 'RAN2#136' -> 'RAN2_136', 'RAN5#113 (RF)' -> 'RAN5_113_RF'）"""
    raw = str(meeting_code or "").strip()
    if not raw or "(latest)" in raw.lower() or "(plenary latest)" in raw.lower():
        return re.sub(r"[^\w\-]+", "_", str(fallback_id or "MEETING")).strip("_") or "MEETING"
    cid = re.sub(r"[^\w\-]+", "_", raw).strip("_")
    return cid or re.sub(r"[^\w\-]+", "_", str(fallback_id or "MEETING")).strip("_") or "MEETING"


def _entry_group_key(entry: Dict[str, Any]) -> str:
    """按工作组（含 RAN5 RF / SIG 子组）划分独立保留窗口"""
    wg = str(entry.get("wg_name") or "").strip().upper()
    mc = str(entry.get("meeting_code") or entry.get("id") or "").upper()
    if not wg:
        m = re.match(r"^(RAN[1-6]?|SA[1-6]?|CT[1-6]?)\b", re.sub(r"[#_\-]", " ", mc))
        wg = m.group(1) if m else "OTHER"
    if wg == "RAN5":
        if "(RF)" in mc or "_RF" in mc or " RF" in mc:
            return "RAN5_RF"
        if "(SIG)" in mc or "_SIG" in mc or " SIG" in mc:
            return "RAN5_SIG"
    return wg


def _entry_dedup_key(entry: Dict[str, Any]) -> str:
    """同一工作组/子组下的同一届会议归一化去重键（合并 Hub 手动推送与 GitHub 自动同步）"""
    grp = _entry_group_key(entry)
    mc = str(entry.get("meeting_code") or entry.get("id") or "")
    norm = _normalize_meeting_code_key(mc)
    return f"{grp}::{norm}"


def _classify_entry_phase(entry: Dict[str, Any], today_ymd: str) -> str:
    """返回 'live' | 'upcoming' | 'ended'"""
    start_d = str(entry.get("start_date") or "").strip()
    end_d = str(entry.get("end_date") or "").strip()
    if start_d and not end_d and re.match(r"^20\d{2}-\d{2}-\d{2}$", start_d):
        try:
            end_d = (datetime.strptime(start_d, "%Y-%m-%d") + timedelta(days=4)).strftime("%Y-%m-%d")
        except ValueError:
            end_d = start_d
    if re.match(r"^20\d{2}-\d{2}-\d{2}$", start_d) and re.match(r"^20\d{2}-\d{2}-\d{2}$", end_d):
        if start_d <= today_ymd <= end_d:
            return "live"
        if today_ymd < start_d:
            return "upcoming"
        return "ended"
    return "ended"


def _extract_location_from_dirname(dirname: str) -> str:
    """从归档目录名提取城市提示（如 TSGS_114_Boston_2026-12 -> Boston，TSGS6_076_Calgary -> Calgary）"""
    m = re.match(r"^(?:TSG)?(?:RAN|SA|CT|R|S|C)[0-6]?[-_]\d+[a-z]*[-_]([A-Za-z][A-Za-z\s\-]{2,24})(?:[-_]20\d{2}|$)", str(dirname or ""), re.IGNORECASE)
    if m:
        city = m.group(1).strip("_- ")
        if city.lower() not in ("online", "electronic", "e-meeting", "adhoc"):
            return city
    return ""


def _normalize_date_for_sort(date_str: str) -> str:
    """将 '2026/11/19 0:18' 等 FTP 日期字符串归一为 '2026-11-19 00:18' 以便准确字典序比较"""
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?", str(date_str or ""))
    if not m:
        return ""
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    hh = int(m.group(4)) if m.group(4) else 0
    mm = int(m.group(5)) if m.group(5) else 0
    return f"{y:04d}-{mo:02d}-{d:02d} {hh:02d}:{mm:02d}"


def meeting_dir_sort_key(dirname: str) -> Tuple[int, int, str, List[Any]]:
    """
    按 3GPP 届次号降序排序，兼容全部已知与潜在变体：
      TSGR2_136 / TSGR2_135bis / TSGS_114_Boston_2026-12 / TSGS6_076_Calgary /
      CT_114_Boston-2026-12 / CT6-127_Prague_2026-08 / TSGC1_164_Calgary
    """
    m = re.match(r"^(?:TSG)?(?:RAN|SA|CT|R|S|C)[0-6]?[-_]0*(\d+)([a-z]*)(?:[-_]|$)", str(dirname or ""), re.IGNORECASE)
    if not m:
        return (-1, 0, "", nat_sort_key(dirname))
    num = int(m.group(1))
    sfx = (m.group(2) or "").lower()
    sfx_rank = 1 if sfx else 0
    return (num, sfx_rank, sfx, nat_sort_key(dirname))


def version_rank(filename: str, date_str: str = "") -> Tuple[int, int, int, int, int, int, int, str, List[Any]]:
    """
    综合文件名版本号权重（覆盖 RAN / SA / CT 全部命名习惯）：
      - EOM / end-of-meeting 终版优先
      - 正式版优先于 Draft / DR1 草案
      - 兼容 _day2v3 (CT3) / v04 / v12 / v43 / v27m / v11_after_THU / ver_06 / S5-264903rev3 / r7 / r25
      - 兼容 CT1 end-of-Monday..Friday / day_1..day_5 及 SA1/RAN3 时间戳 20261120_1000
      - 兼容纯 TDoc 递增号（如 CT-263006 > CT-263005 > CT-263004，C6-260317 > C6-260314）
    """
    stem = Path(filename).stem
    low = stem.lower()

    is_eom = 1 if re.search(r"(?:^|[_\-\s])(?:eom\d*|end[_\-\s]?of[_\-\s]?meeting)(?:$|[_\-\s])", low) else 0
    is_draft = 1 if re.search(r"(?:^|[_\-\s])(?:draft|dr\d+)(?:$|[_\-\s])", low) else 0
    not_draft = 0 if is_draft else 1

    # 提取星期/天数进度（支持 _day2v3、day_3、end-of-Wednesday、Friday_15_20）
    wd_rank = -1
    for tok, idx in (("mon", 1), ("monday", 1), ("tue", 2), ("tuesday", 2), ("wed", 3), ("wednesday", 3), ("thu", 4), ("thursday", 4), ("fri", 5), ("friday", 5)):
        if re.search(rf"(?:^|[_\-\s]){tok}(?:$|[_\-\s])", low):
            wd_rank = max(wd_rank, idx)
    m_day = re.search(r"(?:^|[_\-\s])day[_\-\s]?(\d)(?:v\d+|$|[_\-\s])", low)
    if m_day:
        wd_rank = max(wd_rank, int(m_day.group(1)))

    # 提取 vXX / ver_XX / revX / rXX（支持紧贴数字如 S5-264903rev3、_day2v3、v11_after_THU、v27m）
    v_matches = re.findall(
        r"(?:(?:^|[_\-\s\.])(?:v|ver|rev|r)[_\-\s]?|(?<=\d)(?:rev|v))(\d{1,3})(?:[a-z]?)(?=$|[_\-\s\.])",
        low,
    )
    ver_num = max((int(x) for x in v_matches), default=-1)

    # 提取时间戳（如 RAN3 的 20261120_1000）
    m_ts = re.search(r"(20\d{6})[_\-\s]?(\d{4})?", low)
    ts_num = int(m_ts.group(1) + (m_ts.group(2) or "0000")) if m_ts else -1

    # 提取 TDoc 编号数值（用于 CT-263006 > CT-263005 > CT-263004 递增排序）
    m_tdoc = re.search(r"\b(?:ct|cp|c[1346]|r[1-5p]|s[1-6p])-(\d{6,7})\b", low)
    tdoc_num = int(m_tdoc.group(1)) if m_tdoc else -1

    m_tail = re.search(r"(\d{1,3})$", low)
    tail_num = int(m_tail.group(1)) if m_tail else -1
    norm_date = _normalize_date_for_sort(date_str)

    if m_day and ver_num >= 0:
        eff_ver = wd_rank * 1000 + ver_num
    else:
        eff_ver = ver_num

    return (is_eom, not_draft, eff_ver, ts_num, wd_rank, tdoc_num, tail_num, norm_date, nat_sort_key(filename))


def classify_schedule_bucket(filename: str) -> str:
    low = filename.lower()
    if "online" in low:
        return "online"
    if "offline" in low or "breakout" in low or "adhoc" in low or "ad-hoc" in low:
        return "offline"
    return "online"


def _infer_meeting_code_from_filename(filename: str, wg_name: str, fallback_code: str) -> str:
    wg = str(wg_name or "").strip().upper()
    if not wg:
        return fallback_code
    stem = Path(filename).stem
    # 先剥离标准 3GPP TDoc 编号（含占位符如 S2-261nnnn / SP-26xxxx / C1-266006 / S5-264903rev3），避免误当成会议号
    stem_clean = re.sub(
        r"(?:^|[^A-Za-z0-9])(?:CT|CP|RP|SP|C[1346]|R[1-5]|S[1-6])-\d{2}[\dxn]{4,5}(?:rev\d+|r\d+)?(?=$|[^A-Za-z0-9])",
        " ",
        stem,
        flags=re.IGNORECASE,
    )
    aliases = [wg]
    if wg.startswith("RAN") and len(wg) > 3:
        aliases.append(f"R{wg[3:]}")
    elif wg.startswith("SA") and len(wg) > 2:
        aliases.append(f"S{wg[2:]}")
    elif wg.startswith("CT") and len(wg) > 2:
        aliases.append(f"C{wg[2:]}")
    pat_wg = "|".join(re.escape(a) for a in aliases)
    # 仅允许合法的 3GPP 届次后缀（bis/ter/b/e），绝不吞掉紧贴的 TimePlan / Schedule 等单词
    m = re.search(
        rf"(?:^|[^A-Za-z0-9])(?:TSG)?(?:{pat_wg})[#_\-\s]?0*(\d{{2,4}})(?:-?(bis|ter|b|e)(?=$|[^A-Za-z0-9]))?",
        stem_clean,
        re.IGNORECASE,
    )
    if m:
        num = m.group(1)
        sfx = (m.group(2) or "").lower()
        return f"{wg}#{num}{sfx}"
    return fallback_code


# ==============================================================================
# 10.10.10.10 会场内网地址 -> Meetings_3GPP_SYNC 公网映射 + CT 指引 PPT/PPTX 寻址
# ==============================================================================
KNOWN_SYNC_WGS = {
    "CT", "CT1", "CT3", "CT4", "CT6",
    "RAN", "RAN1", "RAN2", "RAN3", "RAN4", "RAN5", "RAN6",
    "SA", "SA1", "SA2", "SA3", "SA4", "SA5", "SA6",
}

SKIP_SUBDIR_RE = re.compile(
    r"^(?:history|_?older|archive|archived|old|backup|templates?|temp_old|obsolete|superseded)$",
    re.IGNORECASE,
)

ADAPTIVE_SUBDIR_RE = re.compile(
    r"(?:agenda|schedule|time[\s_]*plan|timetable|chair|offline|arrangement|invitation|leadership|temp_report|report|drafts?)",
    re.IGNORECASE,
)


def rewrite_10_10_url(url: str, default_wg: str = "") -> str:
    """
    将会场内网 10.10.10.10 路径统一映射为可公网访问的 Meetings_3GPP_SYNC 路径：
      - https://10.10.10.10/CT/CT1/Inbox/Drafts -> https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/CT1/Inbox/Drafts/
      - https://10.10.10.10/CT/CT/Inbox         -> https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/CT/Inbox/
      - https://10.10.10.10/CT/Inbox/Drafts     -> https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/CT/Inbox/Drafts/
      - https://ftp.3gpp.org/Meetings_3GPP_SYNC/... -> https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/...
    """
    u = str(url or "").strip().strip(".,;)\"'<>[]")
    if not u:
        return ""
    m_sync = re.match(r"^https?://(?:www\.|ftp\.)?3gpp\.org/(?:ftp/)?Meetings_3GPP_SYNC/(.+)$", u, re.IGNORECASE)
    if m_sync:
        tail = m_sync.group(1).lstrip("/")
        res = f"https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/{tail}"
        return res if (res.endswith("/") or "." in tail.split("/")[-1]) else res + "/"

    m_lan = re.match(r"^(?:https?|ftp)://10\.10\.10\.10/(.+)$", u, re.IGNORECASE)
    if not m_lan:
        return u
    rel = m_lan.group(1).strip("/")
    parts = [p for p in rel.split("/") if p]
    if not parts:
        return f"https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/{default_wg}/" if default_wg else ""

    if len(parts) >= 2 and parts[0].upper() in ("CT", "RAN", "SA") and parts[1].upper() in KNOWN_SYNC_WGS:
        parts = parts[1:]
    elif parts[0].upper() not in KNOWN_SYNC_WGS and default_wg:
        parts = [default_wg.upper()] + parts

    tail = "/".join(urllib.parse.quote(p, safe="%-_.") for p in parts)
    res = f"https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/{tail}"
    return res if (res.endswith("/") or "." in parts[-1]) else res + "/"


def extract_text_and_links_from_legacy_ppt(raw_bytes: bytes) -> Tuple[str, List[str]]:
    """纯 Python 解析旧版二进制 .ppt（OLE2 PowerPoint）中的文本原子、超链接与 10.10.10.10 / TDoc 信息"""
    texts: List[str] = []
    links: List[str] = []

    n = len(raw_bytes)
    i = 0
    while i + 8 <= n:
        ver_inst, rec_type, rec_len = struct.unpack_from("<HHI", raw_bytes, i)
        if rec_type in (0x0FA0, 0x0FBA) and 2 <= rec_len <= 65536 and i + 8 + rec_len <= n:
            try:
                s = raw_bytes[i + 8 : i + 8 + rec_len].decode("utf-16le", errors="ignore").replace("\r", "\n").strip()
                if s and sum(ch.isprintable() or ch in "\n\t" for ch in s) >= max(2, int(len(s) * 0.8)):
                    texts.append(s)
                    if re.match(r"^(?:https?|ftp)://", s, re.IGNORECASE):
                        links.append(s)
            except Exception:
                pass
            i += 8 + rec_len
            continue
        if rec_type == 0x0FA8 and 2 <= rec_len <= 65536 and i + 8 + rec_len <= n:
            try:
                s = raw_bytes[i + 8 : i + 8 + rec_len].decode("cp1252", errors="ignore").replace("\r", "\n").strip()
                if s and sum(ch.isprintable() or ch in "\n\t" for ch in s) >= max(2, int(len(s) * 0.8)):
                    texts.append(s)
            except Exception:
                pass
            i += 8 + rec_len
            continue
        i += 1

    for enc in ("utf-16le", "latin1"):
        try:
            blob_txt = raw_bytes.decode(enc, errors="ignore")
            for u in re.findall(r"(?:https?|ftp)://(?:10\.10\.10\.10|(?:www\.|ftp\.)?3gpp\.org)/[A-Za-z0-9_/\-\.%#']+", blob_txt, re.IGNORECASE):
                if u not in links:
                    links.append(u)
            for td in re.findall(r"\b(?:CT|CP|C[1346]|R[1-5P]|S[1-6P])-\d{6}\b", blob_txt):
                texts.append(td)
        except Exception:
            pass

    return "\n".join(texts), links


def extract_text_and_links_from_pptx_guide(raw_bytes: bytes) -> Tuple[str, List[str]]:
    """读取 .pptx 指引幻灯片中的所有文本框、表格行及内置超链接"""
    if PptxPresentation is None:
        return "", []
    prs = PptxPresentation(io.BytesIO(raw_bytes))
    lines: List[str] = []
    links: List[str] = []

    def _harvest_tf(tf) -> str:
        buf = []
        for p in tf.paragraphs:
            pt = p.text.strip()
            if pt:
                buf.append(pt)
            for run in p.runs:
                try:
                    addr = run.hyperlink.address
                    if addr and addr not in links:
                        links.append(addr)
                except Exception:
                    pass
        return "\n".join(buf)

    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.has_table:
                for row in sh.table.rows:
                    row_cells = [_harvest_tf(c.text_frame).replace("\n", " | ") for c in row.cells]
                    row_line = " || ".join(c for c in row_cells if c)
                    if row_line:
                        lines.append(row_line)
            elif sh.has_text_frame:
                t = _harvest_tf(sh.text_frame)
                if t:
                    lines.append(t)
            try:
                ca = sh.click_action.hyperlink.address
                if ca and ca not in links:
                    links.append(ca)
            except Exception:
                pass
    return "\n".join(lines), links


def parse_guide_hints(filename: str, raw_bytes: bytes, wg_name: str) -> Dict[str, Any]:
    """
    从 CT 等工作组的指引 PPT/PPTX 中自动提取：
      - discovered_urls: 经 10.10.10.10 -> Meetings_3GPP_SYNC 替换后的日程所在目录 URL，
                         以及正文相对路径（如 [Inbox/ChairNotes]、Inbox/Chair's Note）
      - discovered_tdocs: 当届具体 TDoc 号（如 CT-263004~006、C1-266006、C3-265003、C6-260301/11）
      - discovered_tdoc_regexes: 模板衍生正则（如从 C6-260311 推出当届 C6-26031[4-7]）
      - meta: 会议起止日期与地点
      - meeting_code: 识别到的会议号（如 CT#114、CT1#164、CT3#150）
    """
    low = filename.lower()
    if low.endswith(".pptx"):
        full_txt, raw_links = extract_text_and_links_from_pptx_guide(raw_bytes)
    elif low.endswith(".ppt"):
        full_txt, raw_links = extract_text_and_links_from_legacy_ppt(raw_bytes)
    else:
        return {"discovered_urls": [], "discovered_tdocs": [], "discovered_tdoc_regexes": [], "meta": {}, "meeting_code": ""}

    inline_urls = re.findall(r"(?:https?|ftp)://(?:10\.10\.10\.10|(?:www\.|ftp\.)?3gpp\.org)/[A-Za-z0-9_/\-\.%#']+", full_txt, re.IGNORECASE)
    all_raw_urls = list(dict.fromkeys(raw_links + inline_urls))

    schedule_urls: List[str] = []
    other_sync_urls: List[str] = []
    discovered_tdocs: List[str] = []
    discovered_tdoc_regexes: List[str] = []
    wg_u = (wg_name or "").upper()

    def _add_url(u_list: List[str], u_str: str) -> None:
        if u_str and u_str not in u_list:
            u_list.append(u_str)

    in_sch_section = False
    for line in full_txt.splitlines():
        l_low = line.lower().strip()
        if not l_low:
            continue
        if any(k in l_low for k in ("schedule", "time plan", "timeplan", "timetable", "session plan", "detailed agenda", "chair's notes", "chair’s notes", "meeting agenda")):
            in_sch_section = True
        elif re.match(r"^(?:tdoc\s+list|mcc\s+draft|to\s+contribute|working\s+methods|document\s+allocation|meeting\s+guidance|initial\s+info|root\s+folder|tdoc\s+storage)\b", l_low):
            in_sch_section = False
        if in_sch_section:
            for u in re.findall(r"(?:https?|ftp)://(?:10\.10\.10\.10|(?:www\.|ftp\.)?3gpp\.org)/[A-Za-z0-9_/\-\.%#']+", line, re.IGNORECASE):
                _add_url(schedule_urls, rewrite_10_10_url(u, wg_u))
            for m_rel in re.finditer(r"(?:Inbox/[A-Za-z0-9_\-'’ ]{2,30})", line, re.IGNORECASE):
                rel_p = m_rel.group(0).strip().rstrip(".,;]")
                rel_p = rel_p.replace("’", "'")
                rel_p = re.split(r"\s+(?:folder|at|on|for|where|is|in)\b", rel_p, maxsplit=1, flags=re.IGNORECASE)[0].strip()
                if wg_u and rel_p:
                    enc_rel = "/".join(urllib.parse.quote(seg, safe="%-_.'") for seg in rel_p.split("/") if seg)
                    _add_url(schedule_urls, f"https://www.3gpp.org/ftp/Meetings_3GPP_SYNC/{wg_u}/{enc_rel}/")
            for m_td in re.finditer(r"\b((?:CT|CP|C[1346]|R[1-5P]|S[1-6P])-\d{6})\b", line, re.IGNORECASE):
                td = m_td.group(1).upper()
                if td not in discovered_tdocs:
                    discovered_tdocs.append(td)
                m_c6 = re.match(r"^(C6-\d{4})(?:01|11)$", td)
                if m_c6:
                    pat = rf"^{re.escape(m_c6.group(1))}(?:01|11|1[4-7])\b"
                    if pat not in discovered_tdoc_regexes:
                        discovered_tdoc_regexes.append(pat)

    for u in all_raw_urls:
        rw = rewrite_10_10_url(u, wg_u)
        if not rw or rw in schedule_urls or rw in other_sync_urls:
            continue
        if "Meetings_3GPP_SYNC/" in rw and any(sd in rw.lower() for sd in ("/drafts", "/agenda", "/reports", "/schedule", "/timeplan", "/chair", "/inbox")):
            other_sync_urls.append(rw)

    meta = extract_meeting_meta_from_text(full_txt)
    mt_code = _infer_meeting_code_from_filename(filename, wg_u, "")
    if not mt_code:
        m_hdr = re.search(rf"\b(?:TSG\s+)?{re.escape(wg_u)}\s*(?:meeting\s*)?#\s*(\d{{2,4}}[a-z]*)\b", full_txt[:300], re.IGNORECASE)
        if m_hdr:
            mt_code = f"{wg_u}#{m_hdr.group(1)}"
        else:
            mt_code = _infer_meeting_code_from_filename(full_txt[:260], wg_u, "")

    return {
        "discovered_urls": schedule_urls + other_sync_urls,
        "discovered_tdocs": discovered_tdocs,
        "discovered_tdoc_regexes": discovered_tdoc_regexes,
        "meta": meta,
        "meeting_code": mt_code,
    }


def resolve_wg_parent_url(sess: requests.Session, parent_url: str, wg_name: str) -> str:
    """若配置的工作组父目录返回空/404（例如目录名大小写或后缀变更），自动向上级 tsg_* 目录模糊反查"""
    try:
        entries = list_ftp_links(sess, parent_url)
        if entries:
            return parent_url
    except Exception:
        pass
    u = parent_url.rstrip("/")
    grandparent = u.rsplit("/", 1)[0] + "/"
    wg_u = (wg_name or "").upper()
    m_num = re.search(r"(\d+)$", wg_u)
    if not m_num:
        return parent_url
    wg_digit = m_num.group(1)
    try:
        gp_dirs = [e for e in list_ftp_links(sess, grandparent) if e["is_dir"]]
        for d in gp_dirs:
            if re.match(rf"^WG{wg_digit}_", d["name"], re.IGNORECASE):
                print(f"  [PROBE] 父目录自适应修正: {parent_url} -> {d['url']}")
                return d["url"]
    except Exception:
        pass
    return parent_url


def adaptive_probe_subdirs(sess: requests.Session, root_url: str, existing_urls: List[str], max_extra: int = 8) -> List[str]:
    """
    自适应子目录探测：当预设路径未命中文件时，自动探测 root、root/Inbox/、root/Inbox/Drafts/ 下
    所有命名包含 agenda/schedule/timeplan/chair/offline/arrangement/invitation/report/leadership 的目录，
    自动跳过 History / _OLDER / archive / Templates 等噪音目录。
    """
    found: List[str] = []
    seen = {u.rstrip("/").lower() for u in existing_urls}
    bases_to_inspect = [
        root_url.rstrip("/") + "/",
        urllib.parse.urljoin(root_url.rstrip("/") + "/", "Inbox/"),
        urllib.parse.urljoin(root_url.rstrip("/") + "/", "Inbox/Drafts/"),
    ]
    for b_url in bases_to_inspect:
        try:
            entries = list_ftp_links(sess, b_url)
        except Exception:
            continue
        for e in entries:
            if not e["is_dir"]:
                continue
            nm = e["name"].strip("/")
            if SKIP_SUBDIR_RE.match(nm):
                continue
            if ADAPTIVE_SUBDIR_RE.search(nm):
                cand_u = e["url"].rstrip("/") + "/"
                if cand_u.lower() not in seen:
                    seen.add(cand_u.lower())
                    found.append(cand_u)
                    if len(found) >= max_extra:
                        return found
    return found


def discover_meetings_for_wg(
    sess: requests.Session,
    mt_cfg: Dict[str, Any],
    default_keywords: List[str],
    max_meetings: int = 3,
) -> List[Tuple[List[Dict[str, str]], str, Dict[str, str]]]:
    """
    扫描实时目录 + 归档目录（回溯前 6 个目录，自动跳过未来预填空壳），
    按届次号分组隔离，返回最多 max_meetings 场不同的有效会议（覆盖 最近已结束 + 进行中 + 即将召开）。
    """
    keywords = [k.lower() for k in (mt_cfg.get("keywords") or default_keywords)]
    excludes = [k.lower() for k in (mt_cfg.get("exclude_keywords") or ["agenda.csv"])]
    tdoc_regexes = [re.compile(p, re.IGNORECASE) for p in (mt_cfg.get("tdoc_regex_patterns") or [])]

    wg_name = str(mt_cfg.get("wg_name") or "").strip().upper()
    detected_code = mt_cfg.get("meeting_code") or ""
    guide_meta_by_seq: Dict[Tuple[int, int, str], Dict[str, str]] = {}
    default_guide_meta: Dict[str, str] = {"start_date": "", "end_date": "", "location": ""}

    live_sub_dirs = mt_cfg.get("live_sub_dirs") or mt_cfg.get("sub_dirs") or ["Agenda/", "Inbox/", ""]
    archive_sub_dirs = mt_cfg.get("archive_sub_dirs") or mt_cfg.get("sub_dirs") or ["Agenda/", "Inbox/", ""]

    live_urls: List[str] = []
    extra_tdoc_kws: List[str] = []

    # 0. 指引 PPT/PPTX 自动寻址（CT 全会 / CT1 / CT3 / CT4 / CT6）
    if mt_cfg.get("guide_discovery"):
        guide_kws = [k.lower() for k in (mt_cfg.get("guide_keywords") or ["readme", "welcome"])]
        for live_base in (mt_cfg.get("live_sync_urls") or []):
            lb = live_base.strip()
            if not lb:
                continue
            try:
                root_entries = list_ftp_links(sess, lb)
            except Exception:
                continue
            guide_files = [
                e for e in root_entries
                if not e["is_dir"]
                and e["name"].lower().endswith((".pptx", ".ppt"))
                and any(gk in e["name"].lower() for gk in guide_kws)
                and "welcome slides" not in e["name"].lower()
            ]
            if guide_files:
                guide_files.sort(key=lambda x: version_rank(x["name"], x.get("date_str", "")), reverse=True)
                gf = guide_files[0]
                print(f"  [GUIDE] {mt_cfg.get('id')} 命中指引幻灯片: {gf['name']} ({gf['url']})")
                try:
                    gr = sess.get(gf["url"], timeout=30)
                    if gr.status_code == 200:
                        gh = parse_guide_hints(gf["name"], gr.content, wg_name)
                        for du in gh.get("discovered_urls") or []:
                            if du not in live_urls:
                                live_urls.append(du)
                        for td in gh.get("discovered_tdocs") or []:
                            if td.lower() not in extra_tdoc_kws:
                                extra_tdoc_kws.append(td.lower())
                        for rx in gh.get("discovered_tdoc_regexes") or []:
                            tdoc_regexes.append(re.compile(rx, re.IGNORECASE))
                        if gh.get("meeting_code"):
                            detected_code = gh["meeting_code"]
                        gm = gh.get("meta") or {}
                        g_seq = _meeting_code_seq_key(gh.get("meeting_code") or detected_code)
                        if g_seq[0] > 0:
                            guide_meta_by_seq[g_seq] = {
                                "start_date": gm.get("start_date", ""),
                                "end_date": gm.get("end_date", ""),
                                "location": gm.get("location", ""),
                            }
                        for mk in ("start_date", "end_date", "location"):
                            if gm.get(mk) and not default_guide_meta[mk]:
                                default_guide_meta[mk] = gm[mk]
                except Exception as ex:
                    print(f"  [WARN] 读取指引幻灯片失败 {gf['name']}: {ex}")

    # 1. 收集会中实时临时目录（Meetings_3GPP_SYNC/<WG>/ + live_sub_dirs）
    live_roots: List[str] = []
    for live_base in (mt_cfg.get("live_sync_urls") or []):
        lb = live_base.strip()
        if not lb:
            continue
        if not lb.endswith("/"):
            lb += "/"
        live_roots.append(lb)
        for sd in live_sub_dirs:
            full_sd = urllib.parse.urljoin(lb, sd)
            if full_sd not in live_urls:
                live_urls.append(full_sd)

    all_keywords = keywords + extra_tdoc_kws

    def _scan_url_list(
        target_urls: List[str],
        acc: List[Dict[str, str]],
        seen_set: set,
        dir_meeting_code: str = "",
        dir_city: str = "",
    ) -> int:
        added = 0
        for u in target_urls:
            u_clean = u.strip()
            if not u_clean:
                continue
            low_u = u_clean.lower()
            if any(low_u.endswith(ext) for ext in ALLOWED_EXTS):
                if u_clean not in seen_set:
                    seen_set.add(u_clean)
                    fn = urllib.parse.unquote(u_clean.split("/")[-1])
                    mc = _infer_meeting_code_from_filename(fn, wg_name, dir_meeting_code)
                    acc.append({
                        "name": fn,
                        "url": u_clean,
                        "date_str": "",
                        "meeting_code": mc,
                        "dir_city": dir_city,
                    })
                    added += 1
                continue
            try:
                entries = list_ftp_links(sess, u_clean)
            except Exception:
                continue
            for e in entries:
                if e["is_dir"]:
                    continue
                nl = e["name"].lower()
                if nl.startswith(("~$", "._")):
                    continue
                if not nl.endswith(ALLOWED_EXTS):
                    continue
                if any(exk in nl for exk in excludes):
                    continue
                hit_kw = any(k in nl for k in all_keywords)
                hit_rx = any(rx.search(e["name"]) for rx in tdoc_regexes)
                if hit_kw or hit_rx:
                    if e["url"] not in seen_set:
                        seen_set.add(e["url"])
                        item_e = dict(e)
                        item_e["meeting_code"] = _infer_meeting_code_from_filename(e["name"], wg_name, dir_meeting_code)
                        item_e["dir_city"] = dir_city
                        acc.append(item_e)
                        added += 1
        return added

    candidates: List[Dict[str, str]] = []
    seen_urls: set = set()
    scanned_dir_count = len(live_urls)

    # 先扫描实时目录
    live_hit = _scan_url_list(live_urls, candidates, seen_urls, dir_meeting_code=detected_code)
    if live_hit == 0 and mt_cfg.get("adaptive_probe", True):
        probed_live: List[str] = []
        for rt in live_roots:
            probed_live.extend(adaptive_probe_subdirs(sess, rt, live_urls + probed_live))
        if probed_live:
            scanned_dir_count += len(probed_live)
            _scan_url_list(probed_live, candidates, seen_urls, dir_meeting_code=detected_code)

    # 2. 扫描正式归档目录：按届次号降序回溯前 6 个目录，跳过未来预填空目录，收集最多 max_meetings 个有效届次
    if mt_cfg.get("auto_latest"):
        pat = re.compile(mt_cfg.get("folder_pattern") or r"^(?:TSG)?[A-Z0-9]+[-_]\d+", re.IGNORECASE)
        for parent_u in (mt_cfg.get("ftp_parent_urls") or []):
            eff_parent = resolve_wg_parent_url(sess, parent_u, wg_name)
            try:
                dirs = [e for e in list_ftp_links(sess, eff_parent) if e["is_dir"] and pat.match(e["name"])]
                if not dirs:
                    continue
                dirs.sort(key=lambda e: meeting_dir_sort_key(e["name"]), reverse=True)
                skipped_empty: List[str] = []
                valid_dirs_hit = 0
                for cand_dir in dirs[:6]:
                    m_num = re.match(r"^(?:TSG)?(?:RAN|SA|CT|R|S|C)[0-6]?[-_]0*(\d+[a-z]*)(?:[-_]|$)", cand_dir["name"], re.IGNORECASE)
                    dir_code = f"{wg_name}#{m_num.group(1)}" if (m_num and wg_name) else detected_code
                    dir_city = _extract_location_from_dirname(cand_dir["name"])
                    dir_urls = [urllib.parse.urljoin(cand_dir["url"], sd) for sd in archive_sub_dirs]
                    scanned_dir_count += len(dir_urls)
                    got = _scan_url_list(dir_urls, candidates, seen_urls, dir_meeting_code=dir_code, dir_city=dir_city)
                    if got == 0 and mt_cfg.get("adaptive_probe", True):
                        p_arch = adaptive_probe_subdirs(sess, cand_dir["url"], dir_urls)
                        if p_arch:
                            scanned_dir_count += len(p_arch)
                            got = _scan_url_list(p_arch, candidates, seen_urls, dir_meeting_code=dir_code, dir_city=dir_city)
                    if got > 0:
                        valid_dirs_hit += 1
                        if valid_dirs_hit >= max_meetings:
                            break
                    else:
                        skipped_empty.append(cand_dir["name"])
                if skipped_empty:
                    print(f"  [SKIP-EMPTY] {mt_cfg.get('id')}: 自动跳过 {len(skipped_empty)} 个预填空目录 {skipped_empty[:4]}")
            except Exception as ex:
                print(f"  [WARN] 探测父目录失败 {eff_parent}: {ex}")
    else:
        manual_urls = [rewrite_10_10_url(u, wg_name) for u in (mt_cfg.get("remote_urls") or []) if u]
        scanned_dir_count += len(manual_urls)
        _scan_url_list(manual_urls, candidates, seen_urls, dir_meeting_code=detected_code)

    if not candidates:
        return []

    # 3. 按届次号分组，取前 max_meetings 个最新有效届次，每届独立挑选 online/offline 最高版本
    by_seq: Dict[Tuple[int, int, str], List[Dict[str, str]]] = defaultdict(list)
    for c in candidates:
        sk = _meeting_code_seq_key(c.get("meeting_code") or "")
        by_seq[sk].append(c)

    sorted_seqs = sorted(by_seq.keys(), reverse=True)[:max_meetings]
    results: List[Tuple[List[Dict[str, str]], str, Dict[str, str]]] = []
    suffix = str(mt_cfg.get("meeting_code_suffix") or "")

    for sk in sorted_seqs:
        seq_cands = by_seq[sk]
        buckets: Dict[str, List[Dict[str, str]]] = {}
        for c in seq_cands:
            b = classify_schedule_bucket(c["name"])
            buckets.setdefault(b, []).append(c)
        picked: List[Dict[str, str]] = []
        for b_name in ("online", "offline"):
            lst = buckets.get(b_name) or []
            if not lst:
                continue
            lst.sort(key=lambda x: version_rank(x["name"], x.get("date_str", "")), reverse=True)
            top = dict(lst[0])
            top["bucket"] = b_name
            picked.append(top)
        if not picked:
            continue

        m_code = picked[0].get("meeting_code") or detected_code
        if not m_code and wg_name:
            m_code = _infer_meeting_code_from_filename(picked[0]["name"], wg_name, detected_code)
        if suffix and m_code and not m_code.endswith(suffix):
            m_code = f"{m_code}{suffix}"

        g_meta = dict(guide_meta_by_seq.get(sk) or (default_guide_meta if sk == sorted_seqs[0] else {"start_date": "", "end_date": "", "location": ""}))
        if not g_meta.get("location") and picked[0].get("dir_city"):
            g_meta["location"] = picked[0]["dir_city"]

        results.append((picked, m_code, g_meta))

    print(f"  [PICK] {mt_cfg.get('id')}: 扫描 {scanned_dir_count} 个目录，命中 {len(candidates)} 个候选，产出 {len(results)} 场有效会议 {[r[1] for r in results]}")
    return results


def _decode_zip_name(zi: zipfile.ZipInfo) -> str:
    try:
        return zi.filename if (zi.flag_bits & 0x800) else zi.filename.encode("cp437").decode("gbk")
    except Exception:
        return zi.filename


def _convert_doc_to_docx_bytes(filename: str, raw_bytes: bytes) -> Optional[bytes]:
    """将旧版二进制 .doc（如 CT3 的 Proposed schedule_*.doc）通过 LibreOffice 无头转为 .docx 字节流"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print(f"  [WARN] 遇到旧版 .doc 文件 ({filename})，但当前环境未安装 LibreOffice (soffice)，跳过转换")
        return None
    try:
        with tempfile.TemporaryDirectory(prefix="3gpp_doc_") as tmpdir:
            in_path = Path(tmpdir) / "input.doc"
            in_path.write_bytes(raw_bytes)
            proc = subprocess.run(
                [soffice, "--headless", "--convert-to", "docx", "--outdir", tmpdir, str(in_path)],
                capture_output=True,
                timeout=45,
            )
            out_path = Path(tmpdir) / "input.docx"
            if proc.returncode == 0 and out_path.is_file():
                return out_path.read_bytes()
            print(f"  [WARN] LibreOffice 转换 {filename} 失败 (rc={proc.returncode})")
    except Exception as ex:
        print(f"  [WARN] 转换旧版 .doc ({filename}) 异常: {ex}")
    return None


def unpack_file_bytes(filename: str, raw_bytes: bytes) -> List[Tuple[str, bytes]]:
    low_fn = filename.lower()
    if low_fn.endswith(".doc"):
        converted = _convert_doc_to_docx_bytes(filename, raw_bytes)
        return [(filename + "x", converted)] if converted else []
    if not low_fn.endswith(".zip"):
        return [(filename, raw_bytes)]
    out: List[Tuple[str, bytes]] = []
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            for zi in zf.infolist():
                if zi.is_dir():
                    continue
                nm = _decode_zip_name(zi)
                base = os.path.basename(nm)
                if nm.startswith("__MACOSX/") or base.startswith(("~$", "._")):
                    continue
                low = base.lower()
                if low.endswith((".docx", ".xlsx", ".xlsm", ".csv", ".pptx")):
                    out.append((base, zf.read(zi)))
                elif low.endswith(".doc"):
                    converted = _convert_doc_to_docx_bytes(base, zf.read(zi))
                    if converted:
                        out.append((base + "x", converted))
                elif low.endswith(".zip"):
                    out.extend(unpack_file_bytes(base, zf.read(zi)))
    except Exception as ex:
        print(f"  [WARN] 解压 {filename} 失败: {ex}")
    return out


# ==============================================================================
# 通用 Schedule 表格解析引擎（全工作组自适应 + 严格日程门禁）
# ==============================================================================
def is_non_session_cell(text: str) -> bool:
    s = re.sub(r"\s+", " ", str(text or "")).strip()
    if not s:
        return True
    if ADMIN_DEADLINE_RE.search(s):
        return True
    # 剥离尾部的冒号时间段或括号时长（如 "Morning coffee break: 10:30 ~ 11:00" / "Lunch break (90 min)"）后再判别纯休息单元格
    s_core = re.sub(
        r"[:：\s]*\(?\b[01]?\d[:\.][0-5]\d\s*[-–—~to]+\s*[01]?\d[:\.][0-5]\d\)?\s*$",
        "",
        s,
        flags=re.IGNORECASE,
    )
    s_core = re.sub(r"\s*\(\s*\d+\s*(?:min|mins|h|hr)?\s*\)\s*$", "", s_core, flags=re.IGNORECASE).strip(" :：-")
    if not s_core or NON_SESSION_EXACT_RE.match(s_core):
        return True
    return False


def detect_weekday(text: str) -> Optional[int]:
    s = re.sub(r"([a-z])-([a-z])", r"\1\2", str(text or "").strip().lower())
    if not s:
        return None
    for tok, idx in WEEKDAY_MAP.items():
        if re.search(rf"(?:^|[^a-z]){re.escape(tok)}(?:[^a-z]|$)", s):
            return idx
    m_day = re.search(r"\bday\s*([1-7])\b", s)
    if m_day:
        return int(m_day.group(1)) - 1
    return None


def _weekday_date_in_meeting_week(wd: int, meeting_start_date: str) -> str:
    """将 Mon(0)..Sun(6) 映射到会议所在同一周的精确日期（周二开会时周一为 start-1 天，避免跳到下周一）"""
    if not re.match(r"^20\d{2}-\d{2}-\d{2}$", meeting_start_date or ""):
        return ""
    try:
        base = datetime.strptime(meeting_start_date, "%Y-%m-%d")
        base_wd = base.weekday()
        if base_wd == 6:  # 周日开会（如周日晚间开幕），Mon..Fri 属于紧接着的新一周
            delta = (wd - base_wd) % 7
            dt = base + timedelta(days=delta)
        else:
            # 周一至周六开会（含全会常见的周二至周五）：锚定同一周的周一
            week_monday = base - timedelta(days=base_wd)
            dt = week_monday + timedelta(days=wd)
        return dt.strftime("%Y-%m-%d")
    except ValueError:
        return ""


def infer_schedule_date(text: str, meeting_start_date: str) -> Tuple[str, str]:
    s = str(text or "").strip()
    iso_m = DATE_ISO_RE.search(s)
    if iso_m:
        y, mo, d = int(iso_m.group(1)), int(iso_m.group(2)), int(iso_m.group(3))
        try:
            dt = datetime(y, mo, d)
            return WEEKDAY_CANON[dt.weekday()], dt.strftime("%Y-%m-%d")
        except ValueError:
            pass

    ref_year = int(meeting_start_date[:4]) if re.match(r"^20\d{2}-", meeting_start_date or "") else datetime.now().year
    md_m = DATE_MDY_RE.search(s)
    if md_m:
        if md_m.group(1) and md_m.group(2):
            day_n = int(md_m.group(1))
            mon_n = MONTH_MAP[md_m.group(2).lower()[:3]]
            yr_n = int(md_m.group(3)) if md_m.group(3) else ref_year
        else:
            mon_n = MONTH_MAP[md_m.group(4).lower()[:3]]
            day_n = int(md_m.group(5))
            yr_n = int(md_m.group(6)) if md_m.group(6) else ref_year
        try:
            dt = datetime(yr_n, mon_n, day_n)
            return WEEKDAY_CANON[dt.weekday()], dt.strftime("%Y-%m-%d")
        except ValueError:
            pass

    wd = detect_weekday(s)
    if wd is not None:
        day_lbl = WEEKDAY_CANON[wd]
        ymd = _weekday_date_in_meeting_week(wd, meeting_start_date)
        return day_lbl, ymd
    return s[:16], ""


def _to_24h(h: int, ampm: Optional[str]) -> int:
    if not ampm:
        return h
    ap = ampm.lower()
    if ap == "pm" and h < 12:
        return h + 12
    if ap == "am" and h == 12:
        return 0
    return h


def normalize_time_slot(text: str) -> str:
    compact = re.sub(r"\s+", " ", str(text or "")).strip()
    if not compact:
        return ""
    # 剥离议题号区间（如 "AI 9.11 - 9.15"），避免点号被误判为时间段
    compact_no_ai = re.sub(r"\b(?:AI|Agenda(?:\s*Item)?)\s*[:#]?\s*\d+(?:\.\d+)+(?:\s*[-–—~]\s*\d+(?:\.\d+)+)?", " ", compact, flags=re.IGNORECASE)
    m = TIME_SLOT_RE.search(compact_no_ai)
    if m:
        sh = _to_24h(int(m.group(1)), m.group(3))
        sm = m.group(2)
        eh = _to_24h(int(m.group(4)), m.group(6))
        em = m.group(5)
        if 0 <= sh <= 23 and 0 <= eh <= 23:
            return f"{sh:02d}:{sm}-{eh:02d}:{em}"
    m4 = TIME_4D_SLOT_RE.search(compact)
    if m4:
        return f"{int(m4.group(1)):02d}:{m4.group(2)}-{int(m4.group(3)):02d}:{m4.group(4)}"
    m_slash = re.match(r"^([01]?\d|2[0-3])[:\.]([0-5]\d)\s*/\s*([01]?\d|2[0-3])[:\.]([0-5]\d)$", compact)
    if m_slash:
        return f"{int(m_slash.group(1)):02d}:{m_slash.group(2)}-{int(m_slash.group(3)):02d}:{m_slash.group(4)}"
    m_eom = re.search(r"\b([01]?\d|2[0-3])[:\.]([0-5]\d)\s*[-–—~]\s*(EOM|End)\b", compact, re.IGNORECASE)
    if m_eom:
        return f"{int(m_eom.group(1)):02d}:{m_eom.group(2)}-EOM"
    # 兼容简写小时区间（如 SA3 的 "8- 9am", "9 -10:30am", "11-12:30pm", "4 – 5:30 pm", "5:40 - 7 .00 pm"）
    # 严格要求长度 <= 45 且含 am/pm 或冒号，避免把议题号区间（如 "9.11 - 9.15"）误判为时间段
    if len(compact) <= 45 and (re.search(r"(?:am|pm)\b", compact, re.IGNORECASE) or ":" in compact):
        compact_dot = re.sub(r"(\d)\s*\.\s*(\d{2})", r"\1:\2", compact)
        m_sh = re.search(
            r"(?:^|[^0-9])([01]?\d|2[0-3])(?:[:\.h]([0-5]\d))?\s*(am|pm)?\s*(?:[-–—~]|to)+\s*"
            r"([01]?\d|2[0-3])(?:[:\.h]([0-5]\d))?\s*(am|pm)?(?=$|[^0-9])",
            compact_dot,
            re.IGNORECASE,
        )
    else:
        m_sh = None
    if m_sh and (m_sh.group(3) or m_sh.group(6) or (m_sh.group(2) and m_sh.group(5))):
        h1, m1_s, ap1 = int(m_sh.group(1)), m_sh.group(2) or "00", m_sh.group(3)
        h2, m2_s, ap2 = int(m_sh.group(4)), m_sh.group(5) or "00", m_sh.group(6)
        # 若只有结束时间带 am/pm（如 "4 - 5:30 pm" 或 "8-9am"），按合理逻辑推断开始时间
        if not ap1 and ap2:
            if ap2.lower() == "pm" and h1 <= h2 and h1 < 12:
                ap1 = "pm"
            elif ap2.lower() == "am":
                ap1 = "am"
        sh = _to_24h(h1, ap1)
        eh = _to_24h(h2, ap2)
        if 0 <= sh <= 23 and 0 <= eh <= 23:
            return f"{sh:02d}:{m1_s}-{eh:02d}:{m2_s}"
    m_single = re.match(r"^([01]?\d|2[0-3])[:\.h]([0-5]\d)(?::[0-5]\d)?\s*(am|pm)?$", compact, re.IGNORECASE)
    if m_single:
        sh = _to_24h(int(m_single.group(1)), m_single.group(3))
        return f"{sh:02d}:{m_single.group(2)}"
    if NAMED_SLOT_RE.match(compact):
        return compact
    # 兼容首行是 Q1/Morning/Session 1 且后面带括号说明的单元格（如 "Q1 (Morning 1)"）
    first_tok = re.split(r"[\(\n]", compact)[0].strip()
    if first_tok and NAMED_SLOT_RE.match(first_tok):
        return first_tok
    return ""


def normalize_room_label(raw: str) -> str:
    s = re.sub(r"\s+", " ", str(raw or "")).strip().rstrip("*")
    if not s:
        return "Main Room"
    if re.match(r"^main\s*room$", s, re.IGNORECASE):
        return "Main Room"
    m_brk = re.match(r"^brk\s*(\d+)\s*room$", s, re.IGNORECASE)
    if m_brk:
        return f"Brk {m_brk.group(1)} Room"
    return s


def extract_agenda_and_chair(topic_text: str) -> Tuple[str, str]:
    txt = str(topic_text or "")
    agendas: List[str] = []
    for m in AGENDA_RE.finditer(txt):
        val = m.group(1)
        if val not in agendas:
            agendas.append(val)
    if not agendas:
        for m in BARE_AGENDA_RE.finditer(txt):
            val = m.group(1)
            if val not in agendas and not val.startswith(("0", "18.", "19.", "20.", "38.", "36.", "23.")):
                agendas.append(val)
    chair = ""
    mc = re.search(r"(?:chair(?:ed\s+by)?|fl|moderator|lead)\s*[:：]?\s*([A-Za-z][A-Za-z0-9\s\.\-]{1,28})", txt, re.IGNORECASE)
    if mc:
        chair = mc.group(1).strip()
    else:
        first_line = txt.split("\n")[0].strip()
        m_lead = re.match(r"^([A-Z][a-z]{2,18})\s*\(\d+\)", first_line)
        if m_lead and m_lead.group(1).lower() not in ("break", "lunch", "sweep", "note", "offline", "online"):
            chair = m_lead.group(1).strip()
        else:
            mp = re.search(r"\(([A-Z][a-z]{2,18})\)\s*$", first_line)
            if mp:
                chair = mp.group(1).strip()
    return ", ".join(agendas[:6]), chair


def _row_has_distinct_dates(row: List[str]) -> bool:
    vals = {c.strip().lower() for c in row if c.strip() and (DATE_ISO_RE.search(c) or DATE_MDY_RE.search(c))}
    return len(vals) >= 2


def _row_has_distinct_weekdays(row: List[str]) -> bool:
    wds = {detect_weekday(c) for c in row if detect_weekday(c) is not None}
    return len(wds) >= 3


def parse_2d_table(
    grid: List[List[str]],
    meeting_start_date: str,
    default_session_type: str = "Online",
    forced_day_hint: str = "",
) -> List[Dict[str, Any]]:
    cleaned_rows = [[re.sub(r"[ \t]+", " ", str(c or "").replace("\r\n", "\n").replace("\r", "\n")).strip() for c in r] for r in grid]
    cleaned_rows = [r for r in cleaned_rows if any(r)]
    if len(cleaned_rows) < 2:
        return []

    first_row_joined = " ".join(cleaned_rows[0]).lower()
    if ("tdoc" in first_row_joined and "comments" in first_row_joined) or ("venue" in first_row_joined and "dates" in first_row_joined and "location" in first_row_joined):
        return []
    if "registration" in first_row_joined and "time" not in first_row_joined:
        return []
    if len(cleaned_rows[0]) == 1 and len(cleaned_rows) <= 8:
        return []
    if any(re.search(r"\b(?:r[1-5]|s[1-6]|c[1-6]|sp|rp|cp)-xxxxxx\b", r[0].lower()) for r in cleaned_rows[:3] if r):
        return []

    # 严格日程表门禁：整张表必须包含至少 2 个有效时间段（或 Mon~Fri 矩阵表头 + 时间点），杜绝把普通大纲/注册截止表当成日程
    all_cells_text = " ".join(" ".join(r) for r in cleaned_rows)
    compact_all = re.sub(r"\s+", " ", all_cells_text)
    time_hits = TIME_SLOT_RE.findall(compact_all) + TIME_4D_SLOT_RE.findall(compact_all)
    if len(time_hits) < 2:
        has_wd_hdr = any(sum(1 for c in r if detect_weekday(c) is not None) >= 3 for r in cleaned_rows[:3])
        named_slot_rows = sum(
            1 for r in cleaned_rows[1:]
            if r and (normalize_time_slot(r[0]) or (len(r) > 1 and normalize_time_slot(r[1])))
        )
        has_split_se = any(("start" in " ".join(r).lower() and "end" in " ".join(r).lower()) for r in cleaned_rows[:4])
        has_day_rows = sum(1 for r in cleaned_rows[1:] if r and detect_weekday(r[0]) is not None) >= 2
        has_time_hdr_cols = any(sum(1 for c in r if normalize_time_slot(c)) >= 3 for r in cleaned_rows[:2])
        if not ((has_wd_hdr and named_slot_rows >= 1) or named_slot_rows >= 2 or has_split_se or (has_day_rows and named_slot_rows >= 1) or (has_day_rows and has_time_hdr_cols)):
            return []

    header_idx = 0
    best_score = -1
    for i in range(min(6, len(cleaned_rows))):
        joined = " ".join(cleaned_rows[i]).lower()
        score = 0
        for kw in ("time", "start", "end", "venue", "day", "date", "room", "session", "agenda", "topic", "main", "breakout", "brk", "chair", "mon", "tue", "wed", "thu", "fri"):
            if kw in joined:
                score += 1
        # 转置矩阵表头（仅限前 2 行，且第 1 列不是时间/星期，第 2 列起含 >= 3 个时间段列，如 CT1 / SA3）
        r0_c = cleaned_rows[i][0] if cleaned_rows[i] else ""
        if i <= 1 and not normalize_time_slot(r0_c) and detect_weekday(r0_c) is None:
            if sum(1 for c in cleaned_rows[i][1:] if normalize_time_slot(c)) >= 3:
                score += 10
        if score > best_score:
            best_score = score
            header_idx = i

    headers = list(cleaned_rows[header_idx])
    data_start_idx = header_idx + 1

    # 兼容双行复合表头（常见于 SA 全会 / SA2 / RAN 全会：第 1 行 Mon~Fri，第 2 行 07 Dec ~ 11 Dec 或会场名）
    if data_start_idx < len(cleaned_rows):
        nxt = cleaned_rows[data_start_idx]
        nxt_has_times = any(normalize_time_slot(c) for c in nxt[:2])
        if not nxt_has_times and (_row_has_distinct_dates(nxt) or _row_has_distinct_weekdays(nxt)):
            merged_hdr = []
            max_len = max(len(headers), len(nxt))
            for ci in range(max_len):
                h1 = headers[ci] if ci < len(headers) else ""
                h2 = nxt[ci] if ci < len(nxt) else ""
                merged_hdr.append(f"{h1} {h2}".strip() if (h1 and h2 and h1.lower() != h2.lower()) else (h1 or h2))
            headers = merged_hdr
            data_start_idx += 1

    h_low = [h.lower() for h in headers]

    def find_col(kws: Tuple[str, ...]) -> int:
        for idx, h in enumerate(h_low):
            if any(k in h for k in kws):
                return idx
        return -1

    col_day = find_col(("day", "date", "日期", "星期"))
    col_time = find_col(("time", "slot", "venue", "时间", "时段"))
    col_start = find_col(("start", "from", "开始"))
    col_end = find_col(("end", "until", "结束"))
    col_room = find_col(("room", "location", "会场", "track"))
    col_agenda = find_col(("agenda", "ai ", "议题号"))
    col_topic = find_col(("topic", "subject", "title", "content", "discussion", "课题", "内容"))
    col_chair = find_col(("chair", "lead", "moderator", "主持"))
    col_type = find_col(("type", "mode", "online", "offline", "类型"))

    items: List[Dict[str, Any]] = []

    # ==========================================================================
    # 模式 D：转置矩阵（行为星期/会场，列为时间段，如 CT1 / SA3 Detailed Agenda）
    # ==========================================================================
    header_time_slots = [normalize_time_slot(h) for h in headers]
    time_col_indices = [ci for ci in range(len(headers)) if header_time_slots[ci]]
    day_row_count = sum(1 for r in cleaned_rows[data_start_idx:] if r and detect_weekday(r[0]) is not None)

    if len(time_col_indices) >= 3 and day_row_count >= 2:
        cur_day_raw = forced_day_hint
        for row in cleaned_rows[data_start_idx:]:
            non_empty = [c for c in row if c]
            if not non_empty:
                continue
            r0 = row[0].strip() if row else ""
            # 跳过副表头行（如 SA3 的 "Session 1 | Morning Break | Session 2 | Lunch"）
            if not r0 and sum(1 for c in row if re.search(r"(?:session|break|lunch)", c, re.IGNORECASE)) >= 2:
                continue
            if r0 and detect_weekday(r0) is not None:
                cur_day_raw = r0
            day_lbl, sch_date = infer_schedule_date(cur_day_raw, meeting_start_date)
            # 从第一列提取默认会场（如 "Tuesday\nMain room" / "Tuesday Breakout room"）
            row_room_default = "Main Room"
            if re.search(r"breakout", r0, re.IGNORECASE):
                row_room_default = "Breakout Room"
            elif re.search(r"offline", r0, re.IGNORECASE):
                row_room_default = "Offline Room"

            seen_in_row = set()
            for ci in time_col_indices:
                if ci >= len(row):
                    continue
                val = row[ci].strip()
                if is_non_session_cell(val):
                    continue
                # 排除表头本身就是 Break / Lunch 的列（若单元格为空或纯休息）
                ts_lbl = header_time_slots[ci]
                if (ts_lbl, val) in seen_in_row:
                    continue
                seen_in_row.add((ts_lbl, val))

                # 若单元格首行声明了会场（如 CT1 的 "Main Room\n..." / "Breakout Room\nServices\n..."），自动提取
                lines = [ln.strip() for ln in val.splitlines() if ln.strip()]
                cell_room = row_room_default
                topic_clean = val
                if lines and re.match(r"^(?:main\s*room|breakout\s*room(?:\s*[A-Za-z0-9/]+)?)$", lines[0], re.IGNORECASE):
                    cell_room = normalize_room_label(lines[0])
                    if len(lines) >= 2 and re.match(r"^(?:services|ims/mc|ims|mc)$", lines[1], re.IGNORECASE):
                        cell_room = f"{cell_room} ({lines[1]})"
                        topic_clean = "\n".join(lines[2:]).strip() or val
                    else:
                        topic_clean = "\n".join(lines[1:]).strip() or val
                elif lines and re.match(r"^breakout\s*room", lines[0], re.IGNORECASE):
                    cell_room = normalize_room_label(lines[0])
                    topic_clean = "\n".join(lines[1:]).strip() or val

                if is_non_session_cell(topic_clean):
                    continue
                ext_ag, ext_ch = extract_agenda_and_chair(topic_clean)
                s_type = "Offline" if ("offline" in topic_clean.lower() or "offline" in cell_room.lower() or default_session_type == "Offline") else "Online"
                items.append({
                    "day_label": day_lbl,
                    "schedule_date": sch_date,
                    "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else day_lbl,
                    "time_slot": ts_lbl,
                    "room": cell_room,
                    "session_type": s_type,
                    "agenda_item": ext_ag,
                    "topic": topic_clean,
                    "chair_or_lead": ext_ch,
                    "status": "Normal",
                    "notes": "",
                })
        return items

    # ==========================================================================
    # 模式 B：列为 Mon ~ Fri（或明确日期列）的日程矩阵（RAN1 多轨道 / RAN3 / SA 全会）
    # ==========================================================================
    header_weekdays = [detect_weekday(h) for h in headers]
    header_has_date = [bool(DATE_ISO_RE.search(h) or DATE_MDY_RE.search(h)) for h in headers]
    day_col_indices = [ci for ci in range(len(headers)) if header_weekdays[ci] is not None or header_has_date[ci]]
    distinct_hdr_days = {
        f"wd_{header_weekdays[ci]}" if header_weekdays[ci] is not None else headers[ci].strip().lower()
        for ci in day_col_indices
    }

    if len(distinct_hdr_days) >= 3:
        # 统计每个星期几在表头中出现的列数（用于给 RAN1 的 3 轨分配 Main / Breakout / Offline Track）
        wd_total_cols: Dict[str, int] = {}
        for ci in day_col_indices:
            k = str(header_weekdays[ci]) if header_weekdays[ci] is not None else headers[ci].lower()
            wd_total_cols[k] = wd_total_cols.get(k, 0) + 1
        wd_col_seq: Dict[str, int] = {}
        col_track_name: Dict[int, str] = {}
        for ci in day_col_indices:
            k = str(header_weekdays[ci]) if header_weekdays[ci] is not None else headers[ci].lower()
            seq = wd_col_seq.get(k, 0) + 1
            wd_col_seq[k] = seq
            if wd_total_cols.get(k, 1) > 1:
                if default_session_type == "Offline":
                    col_track_name[ci] = f"Offline Track {seq}"
                else:
                    col_track_name[ci] = "Main Room" if seq == 1 else f"Breakout {seq - 1}"
            else:
                col_track_name[ci] = "Offline Room" if default_session_type == "Offline" else "Main Room"

        cur_time = ""
        for row in cleaned_rows[data_start_idx:]:
            non_empty = [c for c in row if c]
            if not non_empty:
                continue

            ts = normalize_time_slot(row[0]) if row else ""
            if not ts and len(row) > 1:
                ts = normalize_time_slot(row[1])
            if not ts and col_start >= 0 and col_end >= 0 and col_start < len(row) and col_end < len(row):
                ts = normalize_time_slot(f"{row[col_start]}-{row[col_end]}")
            if ts:
                cur_time = ts

            # 若整行非时间单元格全都是茶歇/无会议，跳过整行
            content_cells = [row[ci].strip() for ci in day_col_indices if ci < len(row) and row[ci].strip()]
            if content_cells and all(is_non_session_cell(c) for c in content_cells):
                continue

            seen_in_row = set()
            for ci in day_col_indices:
                if ci >= len(row):
                    continue
                val = row[ci].strip()
                if is_non_session_cell(val):
                    continue
                wd_key = header_weekdays[ci] if header_weekdays[ci] is not None else ci
                dedup_sig = (wd_key, cur_time, val)
                if dedup_sig in seen_in_row:
                    continue
                seen_in_row.add(dedup_sig)

                day_lbl, sch_date = infer_schedule_date(headers[ci], meeting_start_date)
                eff_time = normalize_time_slot(val) or cur_time
                ext_ag, ext_ch = extract_agenda_and_chair(val)
                room_lbl = col_track_name.get(ci, "Main Room")
                s_type = "Offline" if ("offline" in val.lower() or "offline" in room_lbl.lower() or default_session_type == "Offline") else "Online"
                items.append({
                    "day_label": day_lbl,
                    "schedule_date": sch_date,
                    "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else day_lbl,
                    "time_slot": eff_time,
                    "room": room_lbl,
                    "session_type": s_type,
                    "agenda_item": ext_ag,
                    "topic": val,
                    "chair_or_lead": ext_ch,
                    "status": "Normal",
                    "notes": "",
                })
        return items

    # ==========================================================================
    # 模式 A：清单列表（显式有 Topic 列且有 Room/Agenda 列，支持 Start+End 分列）
    # ==========================================================================
    if col_topic != -1 and (col_room != -1 or col_agenda != -1 or (col_chair != -1 and len(headers) <= 5)):
        cur_day_raw = forced_day_hint
        cur_time = ""
        for row in cleaned_rows[data_start_idx:]:
            def cell(ci: int) -> str:
                return row[ci] if (0 <= ci < len(row)) else ""
            d_raw = cell(col_day) or cur_day_raw
            if cell(col_day):
                cur_day_raw = cell(col_day)

            raw_t_cell = cell(col_time)
            if not raw_t_cell and col_start >= 0 and col_end >= 0:
                s_v, e_v = cell(col_start), cell(col_end)
                if s_v and e_v:
                    raw_t_cell = f"{s_v}-{e_v}"
                elif s_v:
                    raw_t_cell = s_v

            t_norm = normalize_time_slot(raw_t_cell)
            if t_norm:
                cur_time = t_norm
            t_raw = t_norm or cur_time

            topic = cell(col_topic)
            agenda = cell(col_agenda)
            if not topic and not agenda:
                continue
            if is_non_session_cell(topic):
                continue
            if not t_raw:
                continue
            day_lbl, sch_date = infer_schedule_date(d_raw, meeting_start_date)
            room_raw = cell(col_room)
            if room_raw.strip().lower() in NON_ROOM_HEADERS:
                room_raw = ""
            room = normalize_room_label(room_raw) if room_raw else ("Offline Room" if default_session_type == "Offline" else "Main Room")
            ext_ag, ext_ch = extract_agenda_and_chair(topic)
            s_type = default_session_type
            type_hint = f"{cell(col_type)} {room} {topic}".lower()
            if "offline" in type_hint:
                s_type = "Offline"
            elif "online" in cell(col_type).lower():
                s_type = "Online"
            items.append({
                "day_label": day_lbl,
                "schedule_date": sch_date,
                "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else (day_lbl or d_raw),
                "time_slot": t_raw,
                "room": room,
                "session_type": s_type,
                "agenda_item": agenda or ext_ag,
                "topic": topic or f"AI {agenda}",
                "chair_or_lead": cell(col_chair) or ext_ch,
                "status": "Normal",
                "notes": "",
            })
        return items

    # ==========================================================================
    # 模式 C：行=Day/Time × 列=Main room / Breakout rooms 矩阵（RAN2 Word & RAN4 PPTX）
    # ==========================================================================
    skip_cols = {c for c in (col_day, col_time, col_start, col_end) if c >= 0}
    if not skip_cols:
        skip_cols = {0}
        if len(headers) >= 3 and any(normalize_time_slot(r[1]) for r in cleaned_rows[data_start_idx:data_start_idx + 6] if len(r) > 1):
            skip_cols.add(1)
            col_day, col_time = 0, 1
        else:
            col_time = 0

    room_cols = [
        (i, normalize_room_label(headers[i] or f"Room {i}"))
        for i in range(len(headers))
        if i not in skip_cols and headers[i].strip().lower() not in NON_ROOM_HEADERS
    ]
    cur_day_raw = forced_day_hint
    cur_time = ""

    for row in cleaned_rows[data_start_idx:]:
        non_empty = [c for c in row if c]
        if not non_empty:
            continue
        # 整行合并的星期标题行（如 RAN2 的 "Monday" ~ "Friday"）
        if len(set(non_empty)) == 1 and (detect_weekday(non_empty[0]) is not None or DATE_ISO_RE.search(non_empty[0]) or DATE_MDY_RE.search(non_empty[0])):
            cur_day_raw = non_empty[0]
            continue

        if col_day >= 0 and col_day < len(row) and row[col_day]:
            if detect_weekday(row[col_day]) is not None or DATE_ISO_RE.search(row[col_day]) or DATE_MDY_RE.search(row[col_day]):
                cur_day_raw = row[col_day]
        if col_time >= 0 and col_time < len(row) and row[col_time]:
            ts = normalize_time_slot(row[col_time])
            if ts:
                cur_time = ts
            elif is_non_session_cell(row[col_time]):
                continue
        elif col_start >= 0 and col_end >= 0 and col_start < len(row) and col_end < len(row):
            ts = normalize_time_slot(f"{row[col_start]}-{row[col_end]}")
            if ts:
                cur_time = ts
        elif row and normalize_time_slot(row[0]):
            cur_time = normalize_time_slot(row[0])

        day_lbl, sch_date = infer_schedule_date(cur_day_raw, meeting_start_date)
        seen_in_row = set()

        for ci, room_name in room_cols:
            if ci >= len(row):
                continue
            val = row[ci].strip()
            if is_non_session_cell(val):
                continue
            if (cur_time, val) in seen_in_row:
                continue
            seen_in_row.add((cur_time, val))

            eff_time = normalize_time_slot(val) or cur_time
            if not eff_time:
                continue
            ext_ag, ext_ch = extract_agenda_and_chair(val)
            s_type = "Offline" if ("offline" in room_name.lower() or "ad hoc" in room_name.lower() or "ad-hoc" in room_name.lower() or "offline" in val.lower() or default_session_type == "Offline") else "Online"
            items.append({
                "day_label": day_lbl,
                "schedule_date": sch_date,
                "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else (day_lbl or cur_day_raw),
                "time_slot": eff_time,
                "room": room_name,
                "session_type": s_type,
                "agenda_item": ext_ag,
                "topic": val,
                "chair_or_lead": ext_ch,
                "status": "Normal",
                "notes": "",
            })
    return items


def parse_docx_bytes(raw_bytes: bytes, start_date: str, default_type: str) -> List[Dict[str, Any]]:
    if DocxDocument is None:
        raise RuntimeError("未安装 python-docx")
    doc = DocxDocument(io.BytesIO(raw_bytes))
    all_items: List[Dict[str, Any]] = []

    cur_section_type = default_type
    cur_day_hint = ""
    body_elems = list(doc.element.body.iterchildren())
    tbl_map = {t._element: t for t in doc.tables}
    para_map = {p._element: p for p in doc.paragraphs}

    for el in body_elems:
        if el in para_map:
            ptxt = para_map[el].text.strip()
            if not ptxt:
                continue
            low_p = ptxt.lower()
            if "offline" in low_p and ("schedule" in low_p or "session" in low_p):
                cur_section_type = "Offline"
            elif "online" in low_p and ("schedule" in low_p or "session" in low_p):
                cur_section_type = "Online"
            if detect_weekday(ptxt) is not None and len(ptxt) <= 40:
                cur_day_hint = ptxt
        elif el in tbl_map:
            tbl = tbl_map[el]
            grid = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            all_items.extend(parse_2d_table(grid, start_date, cur_section_type, forced_day_hint=cur_day_hint))
    return all_items


def _parse_pptx_freeform_slide(slide, start_date: str, default_type: str) -> List[Dict[str, Any]]:
    """
    针对无标准 PPT 表格、由自由漂浮文本框拼成的日程页（如 RAN5 RF GroupTimeTable.pptx），
    按文本框 (left, top, width, height) 坐标聚类星期列与 AM/PM 时段行并提取日程。
    """
    shapes = []
    for z_idx, sh in enumerate(slide.shapes):
        if not sh.has_text_frame:
            continue
        txt = re.sub(r"[ \t]+", " ", sh.text_frame.text.replace("\r\n", "\n").replace("\r", "\n")).strip()
        if not txt:
            continue
        shapes.append({
            "z": z_idx,
            "l": int(sh.left),
            "t": int(sh.top),
            "w": int(sh.width),
            "h": int(sh.height),
            "cx": int(sh.left) + int(sh.width) // 2,
            "cy": int(sh.top) + int(sh.height) // 2,
            "txt": txt,
        })
    if len(shapes) < 10:
        return []

    # 1. 识别星期列头（如 "16-Mon", "17-Tue", "18-Wed", "19-Thu", "20-Fri"），同列叠放旧图层时取最上层 z-order
    day_cols_by_wd: Dict[int, Dict[str, Any]] = {}
    for s in shapes:
        if len(s["txt"]) <= 20 and s["h"] < 900000:
            wd = detect_weekday(s["txt"])
            if wd is not None and not re.search(r"day\s+starts|lunch|break|timetable", s["txt"], re.IGNORECASE):
                prev = day_cols_by_wd.get(wd)
                if prev is None or s["z"] > prev["z"]:
                    day_cols_by_wd[wd] = s
    if len(day_cols_by_wd) < 3:
        return []

    day_cols = sorted(day_cols_by_wd.values(), key=lambda x: x["l"])
    header_bottom = max(c["t"] + c["h"] for c in day_cols)
    min_col_left = min(c["l"] for c in day_cols) - 250000

    # 2. 识别左侧时段带（AM / PM）
    am_band = None
    pm_band = None
    for s in shapes:
        if s["l"] < min_col_left and len(s["txt"]) <= 12:
            low = s["txt"].lower().strip()
            if low == "am":
                am_band = (s["t"], s["t"] + s["h"])
            elif low == "pm":
                pm_band = (s["t"], s["t"] + s["h"])

    # 3. 将正文文本框归入对应星期列与 AM/PM 时段
    day_header_ids = {c["z"] for c in day_cols}
    # 过滤掉所有重叠在表头区的旧星期标签
    items: List[Dict[str, Any]] = []
    buckets: Dict[Tuple[int, str], List[Tuple[int, str]]] = defaultdict(list)

    for s in shapes:
        if s["z"] in day_header_ids:
            continue
        if s["t"] < header_bottom - 350000:
            continue
        if s["l"] < min_col_left:
            continue
        low = s["txt"].lower()
        if re.match(r"^(?:lunch|break|day\s+starts|thu:\s*lunch)", low):
            continue
        if len(s["txt"]) <= 16 and detect_weekday(s["txt"]) is not None:
            continue
        # 跳过纯小标签（如 "NR- RF" 侧边竖条如果太短且无细节可合并，保留有实质内容的框）
        best_col = min(day_cols, key=lambda c: abs(s["cx"] - c["cx"]))
        if abs(s["cx"] - best_col["cx"]) > max(best_col["w"], 1200000):
            continue
        slot_lbl = "AM"
        if pm_band and s["cy"] >= pm_band[0] - 150000:
            slot_lbl = "PM"
        elif am_band and s["cy"] > am_band[1] + 150000:
            slot_lbl = "PM"
        wd = detect_weekday(best_col["txt"])
        if wd is None:
            continue
        buckets[(wd, slot_lbl)].append((s["t"], s["txt"]))

    for (wd, slot_lbl), entries in sorted(buckets.items(), key=lambda x: (x[0][0], 0 if x[0][1] == "AM" else 1)):
        entries.sort(key=lambda x: x[0])
        # 合并同一天同一时段（AM/PM）的文本块，避免零碎碎片
        merged_lines: List[str] = []
        for _, t_val in entries:
            if not is_non_session_cell(t_val) and t_val not in merged_lines:
                merged_lines.append(t_val)
        if not merged_lines:
            continue
        topic_txt = "\n".join(merged_lines)
        day_lbl = WEEKDAY_CANON[wd]
        sch_date = _weekday_date_in_meeting_week(wd, start_date)
        ext_ag, ext_ch = extract_agenda_and_chair(topic_txt)
        items.append({
            "day_label": day_lbl,
            "schedule_date": sch_date,
            "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else day_lbl,
            "time_slot": slot_lbl,
            "room": "RF Group Room",
            "session_type": default_type,
            "agenda_item": ext_ag,
            "topic": topic_txt,
            "chair_or_lead": ext_ch,
            "status": "Normal",
            "notes": "",
        })
    return items


def parse_pptx_bytes(raw_bytes: bytes, start_date: str, default_type: str) -> List[Dict[str, Any]]:
    if PptxPresentation is None:
        raise RuntimeError("未安装 python-pptx")
    prs = PptxPresentation(io.BytesIO(raw_bytes))
    all_items: List[Dict[str, Any]] = []
    for slide in prs.slides:
        slide_texts: List[str] = []
        tables = []
        for sh in slide.shapes:
            if sh.has_table:
                tables.append(sh.table)
            elif sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    slide_texts.append(t)
        day_hint = ""
        for t in slide_texts:
            for line in t.splitlines():
                if detect_weekday(line) is not None and len(line.strip()) <= 36:
                    day_hint = line.strip()
                    break
            if day_hint:
                break
        if tables:
            for tbl in tables:
                grid = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                all_items.extend(parse_2d_table(grid, start_date, default_type, forced_day_hint=day_hint))
        else:
            all_items.extend(_parse_pptx_freeform_slide(slide, start_date, default_type))
    return all_items


def _format_excel_cell(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, time):
        return v.strftime("%H:%M")
    return str(v).strip()


def parse_xlsx_bytes(raw_bytes: bytes, start_date: str, default_type: str) -> List[Dict[str, Any]]:
    if openpyxl is None:
        raise RuntimeError("未安装 openpyxl")
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    all_items: List[Dict[str, Any]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            merged_val: Dict[Tuple[int, int], Any] = {}
            for mr in ws.merged_cells.ranges:
                top_val = ws.cell(mr.min_row, mr.min_col).value
                for r_i in range(mr.min_row, mr.max_row + 1):
                    for c_i in range(mr.min_col, mr.max_col + 1):
                        merged_val[(r_i, c_i)] = top_val

            grid: List[List[str]] = []
            max_r = min(ws.max_row or 0, 500)
            max_c = min(ws.max_column or 0, 30)
            for r_i in range(1, max_r + 1):
                row_vals = [
                    _format_excel_cell(merged_val.get((r_i, c_i), ws.cell(r_i, c_i).value))
                    for c_i in range(1, max_c + 1)
                ]
                grid.append(row_vals)
            s_type = "Offline" if "offline" in sheet_name.lower() else default_type
            day_hint = sheet_name if (detect_weekday(sheet_name) is not None or DATE_ISO_RE.search(sheet_name) or DATE_MDY_RE.search(sheet_name)) else ""
            all_items.extend(parse_2d_table(grid, start_date, s_type, forced_day_hint=day_hint))
    finally:
        wb.close()
    return all_items


def parse_csv_bytes(raw_bytes: bytes, start_date: str, default_type: str) -> List[Dict[str, Any]]:
    text = raw_bytes.decode("utf-8-sig", errors="replace")
    rows = list(csv.reader(io.StringIO(text)))
    return parse_2d_table(rows, start_date, default_type)


def extract_meeting_meta_from_text(text: str) -> Dict[str, str]:
    """从文档抬头提取真实会期（支持双完整日期、跨月、同月、ISO）与真实举办地点"""
    out = {"start_date": "", "end_date": "", "location": ""}
    txt = str(text or "")

    # 1) 双完整日期：如 "08 Dec 2026 - 11 Dec 2026" / "08 Dec 2026 to 11 Dec 2026"
    m_full = re.search(
        r"\b(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[,\s]+(20\d{2})"
        r"\s*(?:[-–—~]|to|至)+\s*"
        r"(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[,\s]+(20\d{2})\b",
        txt,
        re.IGNORECASE,
    )
    if m_full:
        try:
            d1 = datetime(int(m_full.group(3)), MONTH_MAP[m_full.group(2).lower()[:3]], int(m_full.group(1)))
            d2 = datetime(int(m_full.group(6)), MONTH_MAP[m_full.group(5).lower()[:3]], int(m_full.group(4)))
            if d1 <= d2:
                out["start_date"], out["end_date"] = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
        except ValueError:
            pass

    # 2) ISO 日期区间：如 "2026-12-08 - 2026-12-11"
    if not out["start_date"]:
        m_iso = re.search(r"\b(20\d{2}-\d{2}-\d{2})\s*(?:[-–—~]|to|至)+\s*(20\d{2}-\d{2}-\d{2})\b", txt, re.IGNORECASE)
        if m_iso and m_iso.group(1) <= m_iso.group(2):
            out["start_date"], out["end_date"] = m_iso.group(1), m_iso.group(2)

    # 3) 跨月区间：如 "30 Nov – 4 Dec 2026" / "Nov. 30 - Dec. 4, 2026"
    if not out["start_date"]:
        m_cm1 = re.search(
            r"\b(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?"
            r"\s*(?:[-–—~]|to)+\s*"
            r"(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[,\s]+(20\d{2})\b",
            txt,
            re.IGNORECASE,
        )
        if m_cm1:
            try:
                yr = int(m_cm1.group(5))
                mo1, mo2 = MONTH_MAP[m_cm1.group(2).lower()[:3]], MONTH_MAP[m_cm1.group(4).lower()[:3]]
                yr1 = yr - 1 if mo1 > mo2 else yr
                d1 = datetime(yr1, mo1, int(m_cm1.group(1)))
                d2 = datetime(yr, mo2, int(m_cm1.group(3)))
                out["start_date"], out["end_date"] = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
            except ValueError:
                pass
    if not out["start_date"]:
        m_cm2 = re.search(
            r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?"
            r"\s*(?:[-–—~]|to)+\s*"
            r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?[,\s]+(20\d{2})\b",
            txt,
            re.IGNORECASE,
        )
        if m_cm2:
            try:
                yr = int(m_cm2.group(5))
                mo1, mo2 = MONTH_MAP[m_cm2.group(1).lower()[:3]], MONTH_MAP[m_cm2.group(3).lower()[:3]]
                yr1 = yr - 1 if mo1 > mo2 else yr
                d1 = datetime(yr1, mo1, int(m_cm2.group(2)))
                d2 = datetime(yr, mo2, int(m_cm2.group(4)))
                out["start_date"], out["end_date"] = d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d")
            except ValueError:
                pass

    # 4) 同月跨日：如 "24 – 28 Aug 2026" / "Nov. 16-20, 2026"
    if not out["start_date"]:
        m1 = re.search(
            r"\b(\d{1,2})(?:st|nd|rd|th)?\s*(?:[-–—~]|to)+\s*(\d{1,2})(?:st|nd|rd|th)?\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[,\s]+(20\d{2})\b",
            txt,
            re.IGNORECASE,
        )
        if m1:
            try:
                d1, d2, mo, yr = int(m1.group(1)), int(m1.group(2)), MONTH_MAP[m1.group(3).lower()[:3]], int(m1.group(4))
                if 1 <= d1 <= d2 <= 31:
                    out["start_date"] = datetime(yr, mo, d1).strftime("%Y-%m-%d")
                    out["end_date"] = datetime(yr, mo, d2).strftime("%Y-%m-%d")
            except ValueError:
                pass
    if not out["start_date"]:
        m2 = re.search(
            r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?\s*(?:[-–—~]|to)+\s*(\d{1,2})(?:st|nd|rd|th)?[,\s]+(20\d{2})\b",
            txt,
            re.IGNORECASE,
        )
        if m2:
            try:
                mo, d1, d2, yr = MONTH_MAP[m2.group(1).lower()[:3]], int(m2.group(2)), int(m2.group(3)), int(m2.group(4))
                if 1 <= d1 <= d2 <= 31:
                    out["start_date"] = datetime(yr, mo, d1).strftime("%Y-%m-%d")
                    out["end_date"] = datetime(yr, mo, d2).strftime("%Y-%m-%d")
            except ValueError:
                pass

    # 5) 匹配 "City, Country" 地点行（兼容前/后置日期以及 3 段地名如 "Boston, Massachusetts, USA"）
    for line in txt.splitlines()[:25]:
        ln = line.strip()
        if not ln or len(ln) > 180:
            continue
        m_after_yr = re.search(
            r"20\d{2}\s*,\s*([A-Z][A-Za-z\s\-]{1,28}(?:,\s*[A-Z][A-Za-z\s\-]{1,28}){1,2})(?=\s*(?:\||$|\n|;))",
            ln,
        )
        if m_after_yr and not re.search(r"(3GPP|TSG|Agenda|Source|Title|Document|Approval|Meeting|Session|Deadline|Schedule|UTC)", m_after_yr.group(1), re.IGNORECASE):
            out["location"] = m_after_yr.group(1).strip()
            break
        ln_nodate = re.sub(
            r"[,\s]+(?:(?:\d{1,2}\s*[-–—~]|\d{1,2}\s*(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec))|"
            r"(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*\d{1,2})|20\d{2}-).*$",
            "",
            ln,
            flags=re.IGNORECASE,
        ).strip().rstrip(",")
        ml = re.match(r"^([A-Z][A-Za-z\s\-]{1,30}(?:,\s*[A-Z][A-Za-z\s\-]{1,30}){1,2})$", ln_nodate)
        if ml and not re.search(r"(3GPP|TSG|Agenda|Source|Title|Document|Approval|Meeting|Session|Deadline|Schedule)", ml.group(1), re.IGNORECASE):
            out["location"] = ml.group(1).strip()
            break
    return out


def extract_file_meeting_meta(filename: str, raw_bytes: bytes, wg_name: str = "") -> Dict[str, str]:
    meta = {"start_date": "", "end_date": "", "location": "", "meeting_code": ""}
    for sub_name, sub_bytes in unpack_file_bytes(filename, raw_bytes):
        low = sub_name.lower()
        chunks: List[str] = []
        if low.endswith(".docx") and DocxDocument is not None:
            try:
                doc = DocxDocument(io.BytesIO(sub_bytes))
                for sec in doc.sections[:1]:
                    chunks.extend(p.text.strip() for p in sec.header.paragraphs if p.text.strip())
                chunks.extend(p.text.strip() for p in doc.paragraphs[:20] if p.text.strip())
                if doc.tables:
                    for row in doc.tables[0].rows[:6]:
                        chunks.append(" ".join(c.text.strip() for c in row.cells if c.text.strip()))
            except Exception:
                pass
        elif low.endswith(".pptx") and PptxPresentation is not None:
            try:
                prs = PptxPresentation(io.BytesIO(sub_bytes))
                if prs.slides:
                    chunks.extend(sh.text_frame.text.strip() for sh in prs.slides[0].shapes if sh.has_text_frame and sh.text_frame.text.strip())
            except Exception:
                pass
        elif low.endswith((".xlsx", ".xlsm")) and openpyxl is not None:
            try:
                wb = openpyxl.load_workbook(io.BytesIO(sub_bytes), data_only=True)
                try:
                    ws = wb[wb.sheetnames[0]]
                    for r_i in range(1, min((ws.max_row or 0) + 1, 12)):
                        row_txt = " ".join(_format_excel_cell(ws.cell(r_i, c_i).value) for c_i in range(1, min((ws.max_column or 0) + 1, 10)))
                        if row_txt.strip():
                            chunks.append(row_txt.strip())
                finally:
                    wb.close()
            except Exception:
                pass
        head_txt = "\n".join(c for c in chunks if c)
        if head_txt:
            cand = extract_meeting_meta_from_text(head_txt)
            if cand["start_date"] and not meta["start_date"]:
                meta["start_date"] = cand["start_date"]
                meta["end_date"] = cand["end_date"]
            if cand["location"] and not meta["location"]:
                meta["location"] = cand["location"]
            if wg_name and not meta["meeting_code"]:
                m_mc = re.search(
                    rf"\b(?:3GPP\s+)?(?:TSG[\s\-]*)?{re.escape(wg_name.upper())}\s*(?:Meeting\s*)?#\s*0*(\d{{2,4}})(?:-?(bis|ter|e)\b)?",
                    head_txt[:600],
                    re.IGNORECASE,
                )
                if m_mc:
                    meta["meeting_code"] = f"{wg_name.upper()}#{m_mc.group(1)}{(m_mc.group(2) or '').lower()}"
    return meta


def backfill_item_dates(items: List[Dict[str, Any]], meeting_start_date: str) -> None:
    """在得知会议 start_date 后，为所有仅含 Mon~Fri 的条目补全准确 YYYY-MM-DD（同一周锚定）"""
    if not re.match(r"^20\d{2}-\d{2}-\d{2}$", meeting_start_date or ""):
        return
    for it in items:
        if re.match(r"^20\d{2}-\d{2}-\d{2}$", str(it.get("schedule_date") or "")):
            continue
        wd = detect_weekday(it.get("day_label") or it.get("day_display") or "")
        if wd is not None:
            ymd = _weekday_date_in_meeting_week(wd, meeting_start_date)
            if ymd:
                day_lbl = WEEKDAY_CANON[wd]
                it["day_label"] = day_lbl
                it["schedule_date"] = ymd
                it["day_display"] = f"{ymd} {day_lbl}"


def parse_schedule_file(filename: str, raw_bytes: bytes, start_date: str, bucket: str) -> List[Dict[str, Any]]:
    default_type = "Offline" if bucket == "offline" else "Online"
    sub_files = unpack_file_bytes(filename, raw_bytes)
    collected: List[Dict[str, Any]] = []
    for sub_name, sub_bytes in sub_files:
        low = sub_name.lower()
        sub_type = "Offline" if ("offline" in low and "online" not in low or default_type == "Offline") else "Online"
        if low.endswith(".docx"):
            collected.extend(parse_docx_bytes(sub_bytes, start_date, sub_type))
        elif low.endswith(".pptx"):
            collected.extend(parse_pptx_bytes(sub_bytes, start_date, sub_type))
        elif low.endswith((".xlsx", ".xlsm")):
            collected.extend(parse_xlsx_bytes(sub_bytes, start_date, sub_type))
        elif low.endswith(".csv"):
            collected.extend(parse_csv_bytes(sub_bytes, start_date, sub_type))
    return collected


# ==============================================================================
# 稳定指纹 + 两阶段多重集智能增量 Diff（杜绝同名多时段假 Updated 误报）
# ==============================================================================
def item_fingerprint(it: Dict[str, Any]) -> str:
    ag = str(it.get("agenda_item") or "").strip().lower()
    head = str(it.get("topic") or "").splitlines()[0].strip().lower()[:64] if it.get("topic") else ""
    st = str(it.get("session_type") or "Online").lower()
    return f"{st}|{ag}|{head}"


def _slot_key(it: Dict[str, Any]) -> str:
    return f"{it.get('day_display', '')} {it.get('time_slot', '')} · {it.get('room', '')}".strip()


def dedupe_items(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    seen = set()
    out: List[Dict[str, Any]] = []
    for it in items:
        k = (it.get("day_display", ""), it.get("time_slot", ""), it.get("room", ""), item_fingerprint(it))
        if k in seen:
            continue
        seen.add(k)
        out.append(it)
    return out


def compute_diff_merge(
    old_items: List[Dict[str, Any]],
    new_items: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    # 过滤旧数据中的已取消项、非日程杂项（No Meeting / Coffee Break / Registration 列 / 无日期无时段项）
    valid_old: List[Dict[str, Any]] = []
    for oi in old_items or []:
        if oi.get("status") == "Cancelled":
            continue
        if is_non_session_cell(oi.get("topic", "")):
            continue
        if str(oi.get("room") or "").strip().lower() in (NON_ROOM_HEADERS | {"moderator", "topic"}):
            continue
        if not (str(oi.get("day_display") or "").strip() or str(oi.get("schedule_date") or "").strip()):
            continue
        valid_old.append(oi)

    if not valid_old:
        for it in new_items:
            it["change_flag"] = ""
            it["prev_schedule_info"] = ""
        return new_items, {"new": len(new_items), "updated": 0, "cancelled": 0}

    # 第一轮：按 (指纹, 精确槽位) 精准消元，彻底避免同名议程在不同时段互相误报 UPDATED
    old_exact: Dict[Tuple[str, str], deque] = defaultdict(deque)
    for idx, oi in enumerate(valid_old):
        old_exact[(item_fingerprint(oi), _slot_key(oi))].append(idx)

    matched_old_indices = set()
    unmatched_new_indices: List[int] = []
    for ni_idx, ni in enumerate(new_items):
        ek = (item_fingerprint(ni), _slot_key(ni))
        if old_exact.get(ek):
            oi_idx = old_exact[ek].popleft()
            matched_old_indices.add(oi_idx)
            ni["change_flag"] = ""
            ni["prev_schedule_info"] = ""
        else:
            unmatched_new_indices.append(ni_idx)

    # 第二轮：对剩余未精准匹配的条目，按相同指纹 1-to-1 配对识别真正的时间/会场变动
    old_by_fp: Dict[str, deque] = defaultdict(deque)
    for idx, oi in enumerate(valid_old):
        if idx not in matched_old_indices:
            old_by_fp[item_fingerprint(oi)].append(idx)

    stats = {"new": 0, "updated": 0, "cancelled": 0}
    for ni_idx in unmatched_new_indices:
        ni = new_items[ni_idx]
        fp = item_fingerprint(ni)
        if old_by_fp.get(fp):
            oi_idx = old_by_fp[fp].popleft()
            matched_old_indices.add(oi_idx)
            prev = valid_old[oi_idx]
            ni["change_flag"] = "UPDATED"
            ni["status"] = "Changed"
            ni["prev_schedule_info"] = f"Prev: {_slot_key(prev)}"
            stats["updated"] += 1
        else:
            ni["change_flag"] = "NEW"
            ni["prev_schedule_info"] = ""
            stats["new"] += 1

    merged: List[Dict[str, Any]] = list(new_items)
    new_types = {str(it.get("session_type") or "Online") for it in new_items}

    for idx, oi in enumerate(valid_old):
        if idx in matched_old_indices:
            continue
        if str(oi.get("session_type") or "Online") not in new_types:
            merged.append(oi)
            continue
        cancelled = dict(oi)
        cancelled["status"] = "Cancelled"
        cancelled["change_flag"] = "CANCELLED"
        cancelled["prev_schedule_info"] = f"Prev: {_slot_key(oi)} (removed)"
        merged.append(cancelled)
        stats["cancelled"] += 1

    merged.sort(key=lambda x: (
        x.get("schedule_date") or "9999-99-99",
        x.get("time_slot") or "99:99",
        0 if x.get("session_type") == "Online" else 1,
        x.get("room") or "",
    ))
    return merged, stats


def content_signature(items: List[Dict[str, Any]]) -> str:
    core = [
        {
            "d": it.get("day_display", ""),
            "t": it.get("time_slot", ""),
            "r": it.get("room", ""),
            "s": it.get("session_type", ""),
            "a": it.get("agenda_item", ""),
            "tp": it.get("topic", ""),
            "st": it.get("status", ""),
        }
        for it in items
    ]
    return hashlib.sha256(json.dumps(core, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def sync_discovered_meeting(
    sess: requests.Session,
    mt_cfg: Dict[str, Any],
    picked_files: List[Dict[str, str]],
    detected_code: str,
    guide_meta: Dict[str, str],
    force: bool = False,
    cal_map: Optional[Dict[str, Dict[str, str]]] = None,
) -> Optional[Dict[str, Any]]:
    mt_id = canonical_meeting_id(detected_code, fallback_id=mt_cfg.get("id") or "MEETING")
    out_file = DATA_DIR / f"{mt_id}.json"

    old_payload: Dict[str, Any] = {}
    if out_file.is_file():
        try:
            old_payload = json.loads(out_file.read_text(encoding="utf-8"))
        except Exception:
            old_payload = {}
    old_mt = old_payload.get("meeting") if isinstance(old_payload.get("meeting"), dict) else {}

    cal_meta = lookup_calendar_meta(cal_map or {}, mt_cfg.get("wg_name", ""), detected_code)
    eff_start = str(mt_cfg.get("start_date") or cal_meta.get("start_date") or guide_meta.get("start_date") or old_mt.get("start_date") or "").strip()
    eff_end = str(mt_cfg.get("end_date") or cal_meta.get("end_date") or guide_meta.get("end_date") or old_mt.get("end_date") or "").strip()
    eff_loc = str(mt_cfg.get("location") or cal_meta.get("location") or guide_meta.get("location") or old_mt.get("location") or "").strip()
    if eff_loc == "3GPP FTP Auto":
        eff_loc = ""

    source_sig = "|".join(f"{f['name']}@{f.get('date_str','')}" for f in picked_files)
    if not force and old_payload.get("source_sig") == source_sig and old_payload.get("items"):
        print(f"  [UNCHANGED] {mt_id}: 源文件未变 ({source_sig})，跳过下载解析")
        return {
            "id": mt_id,
            "meeting_code": detected_code or old_mt.get("meeting_code") or mt_id,
            "wg_name": mt_cfg.get("wg_name", ""),
            "start_date": eff_start,
            "end_date": eff_end,
            "location": eff_loc,
            "file": f"data/{mt_id}.json",
            "source_files": [f["name"] for f in picked_files],
            "item_count": len(old_payload.get("items", [])),
            "last_synced_at": old_payload.get("last_synced_at", ""),
            "managed_by": "github_actions",
        }

    # 重新抓取时以 配置 > 官方日历 > 指引幻灯片 > 文档抬头 优先
    eff_start = str(mt_cfg.get("start_date") or cal_meta.get("start_date") or guide_meta.get("start_date") or "").strip()
    eff_end = str(mt_cfg.get("end_date") or cal_meta.get("end_date") or guide_meta.get("end_date") or "").strip()
    eff_loc = str(mt_cfg.get("location") or cal_meta.get("location") or guide_meta.get("location") or "").strip()
    if eff_loc == "3GPP FTP Auto":
        eff_loc = ""

    parsed_all: List[Dict[str, Any]] = []
    source_names: List[str] = []
    source_urls: List[str] = []
    fetched_blobs: List[Tuple[Dict[str, str], bytes]] = []

    for f in picked_files:
        print(f"  [FETCH] {mt_id} <- {f['name']} ({f['url']})")
        resp = sess.get(f["url"], timeout=35)
        resp.raise_for_status()
        fetched_blobs.append((f, resp.content))
        need_code = (not detected_code) or ("(latest)" in detected_code.lower()) or ("(plenary latest)" in detected_code.lower())
        if not eff_start or not eff_loc or need_code:
            fmeta = extract_file_meeting_meta(f["name"], resp.content, wg_name=mt_cfg.get("wg_name", ""))
            if need_code and fmeta.get("meeting_code"):
                detected_code = fmeta["meeting_code"]
                mt_id = canonical_meeting_id(detected_code, fallback_id=mt_cfg.get("id") or "MEETING")
                out_file = DATA_DIR / f"{mt_id}.json"
                cal_meta2 = lookup_calendar_meta(cal_map or {}, mt_cfg.get("wg_name", ""), detected_code)
                if not eff_start and cal_meta2.get("start_date"):
                    eff_start = cal_meta2["start_date"]
                if not eff_end and cal_meta2.get("end_date"):
                    eff_end = cal_meta2["end_date"]
                if not eff_loc and cal_meta2.get("location"):
                    eff_loc = cal_meta2["location"]
            if not eff_start and fmeta["start_date"]:
                eff_start = fmeta["start_date"]
            if not eff_end and fmeta["end_date"]:
                eff_end = fmeta["end_date"]
            if not eff_loc and fmeta["location"]:
                eff_loc = fmeta["location"]

    for f, content in fetched_blobs:
        items = parse_schedule_file(f["name"], content, eff_start, f.get("bucket", "online"))
        print(f"          解析出 {len(items)} 条日程")
        parsed_all.extend(items)
        source_names.append(f["name"])
        source_urls.append(f["url"])

    item_dates = sorted({it["schedule_date"] for it in parsed_all if re.match(r"^20\d{2}-\d{2}-\d{2}$", str(it.get("schedule_date") or ""))})
    if item_dates:
        if not eff_start:
            eff_start = item_dates[0]
        if not eff_end:
            eff_end = item_dates[-1]
    elif eff_start and not eff_end:
        try:
            eff_end = (datetime.strptime(eff_start, "%Y-%m-%d") + timedelta(days=4)).strftime("%Y-%m-%d")
        except ValueError:
            pass

    if eff_start:
        backfill_item_dates(parsed_all, eff_start)

    parsed_all = dedupe_items(parsed_all)
    if not parsed_all:
        print(f"  [WARN] {mt_id}: 文件下载成功但解析出 0 条有效日程，跳过写入")
        return None

    merged_items, diff_stats = compute_diff_merge([] if force else old_payload.get("items", []), parsed_all)
    new_hash = content_signature(merged_items)
    old_hash = old_payload.get("content_hash", "")
    ts_now = now_bj_str()

    if not force and new_hash == old_hash and old_payload.get("source_sig") == source_sig:
        print(f"  [UNCHANGED] {mt_id}: 内容指纹未变，跳过写入")
    else:
        payload = {
            "schema_version": 1,
            "meeting": {
                "id": mt_id,
                "meeting_code": detected_code or mt_id,
                "wg_name": mt_cfg.get("wg_name", ""),
                "start_date": eff_start,
                "end_date": eff_end,
                "location": eff_loc,
            },
            "last_synced_at": ts_now,
            "source_files": source_names,
            "source_urls": source_urls,
            "source_sig": source_sig,
            "content_hash": new_hash,
            "diff_stats": diff_stats,
            "items": merged_items,
        }
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        out_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"  [UPDATED] {mt_id}: 共 {len(merged_items)} 条 (新增 {diff_stats['new']} · 变动 {diff_stats['updated']} · 取消 {diff_stats['cancelled']})")

    return {
        "id": mt_id,
        "meeting_code": detected_code or mt_id,
        "wg_name": mt_cfg.get("wg_name", ""),
        "start_date": eff_start,
        "end_date": eff_end,
        "location": eff_loc,
        "file": f"data/{mt_id}.json",
        "source_files": source_names,
        "item_count": len(merged_items),
        "last_synced_at": ts_now if (force or new_hash != old_hash) else old_payload.get("last_synced_at", ts_now),
        "managed_by": "github_actions",
    }


def sync_wg_config(
    sess: requests.Session,
    mt_cfg: Dict[str, Any],
    default_keywords: List[str],
    force: bool = False,
    cal_map: Optional[Dict[str, Dict[str, str]]] = None,
) -> List[Dict[str, Any]]:
    discovered = discover_meetings_for_wg(sess, mt_cfg, default_keywords, max_meetings=3)
    if not discovered:
        print(f"  [SKIP] {mt_cfg.get('id')}: 未在目标 3GPP FTP 目录找到匹配 Schedule 文件")
        return []
    out: List[Dict[str, Any]] = []
    for picked_files, detected_code, guide_meta in discovered:
        try:
            entry = sync_discovered_meeting(
                sess, mt_cfg, picked_files, detected_code, guide_meta, force=force, cal_map=cal_map
            )
            if entry:
                out.append(entry)
        except Exception as ex:
            print(f"  [ERROR] {detected_code} 同步异常: {ex}")
    return out


def _apply_auto_experimental(entry: Dict[str, Any]) -> Dict[str, Any]:
    """若会议结束日期已过当前日期，自动将该场会议及其 JSON 标记为 experimental=True"""
    today_ymd = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d")
    end_d = str(entry.get("end_date") or "").strip()
    start_d = str(entry.get("start_date") or "").strip()
    if not end_d and re.match(r"^20\d{2}-\d{2}-\d{2}$", start_d):
        try:
            end_d = (datetime.strptime(start_d, "%Y-%m-%d") + timedelta(days=4)).strftime("%Y-%m-%d")
            entry["end_date"] = end_d
        except ValueError:
            pass
    is_exp = bool(entry.get("experimental", False))
    if re.match(r"^20\d{2}-\d{2}-\d{2}$", end_d) and end_d < today_ymd:
        is_exp = True
    entry["experimental"] = is_exp
    rel_f = entry.get("file", "")
    if is_exp and rel_f and (ROOT_DIR / rel_f).is_file():
        try:
            fp = ROOT_DIR / rel_f
            doc = json.loads(fp.read_text(encoding="utf-8"))
            if not doc.get("experimental") or not (doc.get("meeting") or {}).get("experimental"):
                doc["experimental"] = True
                if isinstance(doc.get("meeting"), dict):
                    doc["meeting"]["experimental"] = True
                fp.write_text(json.dumps(doc, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass
    return entry


def update_manifest(synced_entries: List[Dict[str, Any]], today_ymd: str = "") -> None:
    """
    统一合并 GitHub 自动同步与本地 Hub 推送的全部会议：
      1) 按 (工作组/子组, 规范会议号) 强去重，同一会议绝不重复显示两份（自动清理旧的 *_LATEST.json 或重复文件）
      2) 每组严格执行滑动窗口保留策略：最多保留「最近 1 场 Ended + 当前 Live + 最近 1 场 Upcoming」
      3) 超出窗口的过期/远期会议统一由 GitHub 端自动下线并删除对应 data/*.json（无需等 Hub 手动下线）
    """
    if not today_ymd:
        today_ymd = datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d")

    existing_entries: List[Dict[str, Any]] = []
    if MANIFEST_PATH.is_file():
        try:
            old_m = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
            for item in old_m.get("meetings", []):
                if (ROOT_DIR / item.get("file", "")).is_file():
                    existing_entries.append(item)
        except Exception:
            pass

    # 1. 合并并按 (group_key, normalized_meeting_code) 去重（本次新同步的优先，其次非 _LATEST 规范 ID 优先，其次更新时间最新）
    dedup_map: Dict[str, Dict[str, Any]] = {}
    discarded_files: set = set()

    def _entry_priority(e: Dict[str, Any], is_fresh: bool) -> Tuple[int, int, str, int]:
        not_legacy_latest = 0 if str(e.get("id") or "").endswith("_LATEST") else 1
        return (1 if is_fresh else 0, not_legacy_latest, str(e.get("last_synced_at") or ""), int(e.get("item_count") or 0))

    tagged_all: List[Tuple[Dict[str, Any], bool]] = (
        [(e, True) for e in synced_entries] + [(e, False) for e in existing_entries]
    )
    for ent, is_fresh in tagged_all:
        dk = _entry_dedup_key(ent)
        prev = dedup_map.get(dk)
        if prev is None:
            dedup_map[dk] = ent
        else:
            prev_is_fresh = prev in synced_entries
            if _entry_priority(ent, is_fresh) > _entry_priority(prev, prev_is_fresh):
                if prev.get("file") and prev.get("file") != ent.get("file"):
                    discarded_files.add(prev["file"])
                dedup_map[dk] = ent
            else:
                if ent.get("file") and ent.get("file") != prev.get("file"):
                    discarded_files.add(ent["file"])

    # 2. 按工作组/子组应用滑动窗口：每组保留 [全部 Live] + [最近 1 场 Upcoming] + [最近 1 场 Ended]
    by_group: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for ent in dedup_map.values():
        by_group[_entry_group_key(ent)].append(ent)

    kept_entries: List[Dict[str, Any]] = []
    pruned_names: List[str] = []

    for grp, grp_list in by_group.items():
        lives: List[Dict[str, Any]] = []
        upcomings: List[Dict[str, Any]] = []
        endeds: List[Dict[str, Any]] = []
        for ent in grp_list:
            ph = _classify_entry_phase(ent, today_ymd)
            if ph == "live":
                lives.append(ent)
            elif ph == "upcoming":
                upcomings.append(ent)
            else:
                endeds.append(ent)

        # Upcoming 按开始日期升序取最近 1 场；Ended 按结束日期/届次降序取最近 1 场
        upcomings.sort(key=lambda x: (x.get("start_date") or "9999-99-99", _meeting_code_seq_key(x.get("meeting_code") or "")))
        endeds.sort(key=lambda x: (x.get("end_date") or x.get("start_date") or "0000-00-00", _meeting_code_seq_key(x.get("meeting_code") or "")), reverse=True)

        keep_grp = lives + upcomings[:1] + endeds[:1]
        keep_ids = {x.get("id") for x in keep_grp}
        kept_entries.extend(keep_grp)

        for ent in grp_list:
            if ent.get("id") not in keep_ids:
                pruned_names.append(ent.get("meeting_code") or ent.get("id") or "")
                if ent.get("file"):
                    discarded_files.add(ent["file"])

    # 3. 物理清理被去重或被滑动窗口淘汰的 data/*.json
    kept_files = {e.get("file") for e in kept_entries if e.get("file")}
    for rel_f in sorted(discarded_files):
        if rel_f in kept_files:
            continue
        fp = ROOT_DIR / rel_f
        if fp.is_file() and fp.parent.resolve() == DATA_DIR.resolve() and fp.name != "manifest.json":
            try:
                fp.unlink()
                print(f"  [PRUNE] 已自动清理旧/重复日程文件: {rel_f}")
            except Exception as ex:
                print(f"  [WARN] 清理 {rel_f} 失败: {ex}")
    if pruned_names:
        print(f"[WINDOW] 滑动窗口淘汰 {len(pruned_names)} 场旧/远期会议: {pruned_names}")

    all_entries = [_apply_auto_experimental(e) for e in kept_entries]
    all_entries.sort(key=lambda x: (x.get("start_date") or "0000-00-00", x.get("meeting_code") or ""), reverse=True)

    manifest = {"updated_at": now_bj_str(), "meetings": all_entries}
    if MANIFEST_PATH.is_file():
        try:
            old_m = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
            if old_m.get("meetings") == all_entries:
                print("[MANIFEST] 会议清单无实质变更，保持原文件不变")
                return
        except Exception:
            pass
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[MANIFEST] 已更新 {MANIFEST_PATH}（共 {len(all_entries)} 场会议，每组保留 1 Ended + Live + 1 Upcoming）")


def main() -> int:
    parser = argparse.ArgumentParser(description="3GPP FTP Schedule 自动同步脚本")
    parser.add_argument("--config", default=str(CONFIG_PATH), help="meetings.json 配置文件路径")
    parser.add_argument("--force", action="store_true", help="忽略源文件签名缓存强制重新拉取解析")
    parser.add_argument("--meeting-code", default="", help="临时手动指定单场会议号")
    parser.add_argument("--remote-url", default="", help="临时手动指定 3GPP FTP 目录或文件直链")
    parser.add_argument("--wg-name", default="", help="临时手动指定工作组名（如 RAN2）")
    parser.add_argument("--wg-filter", default="", help="可选：仅同步指定工作组（逗号分隔，如 RAN,RAN1,RAN2,SA2；留空同步全部启用项）")
    parser.add_argument("--start-date", default="", help="临时手动指定会议开始日期 YYYY-MM-DD")
    args = parser.parse_args()

    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    default_kws = cfg.get("default_keywords") or ["schedule", "offline", "timeplan", "timetable", "allocation"]
    meetings_list = [m for m in (cfg.get("meetings") or []) if m.get("enabled", True)]
    if args.wg_filter.strip():
        wanted_wgs = {w.strip().upper() for w in args.wg_filter.split(",") if w.strip()}
        meetings_list = [m for m in meetings_list if str(m.get("wg_name") or "").strip().upper() in wanted_wgs]

    if args.meeting_code.strip() and args.remote_url.strip():
        ad_hoc_id = re.sub(r"[^\w\-]+", "_", args.meeting_code.strip())
        meetings_list = [{
            "id": ad_hoc_id,
            "meeting_code": args.meeting_code.strip(),
            "wg_name": args.wg_name.strip() or args.meeting_code.strip().split("#")[0],
            "start_date": args.start_date.strip(),
            "end_date": "",
            "location": "",
            "enabled": True,
            "auto_latest": False,
            "remote_urls": [args.remote_url.strip()],
            "keywords": default_kws,
        }]

    sess = make_session()
    cal_map = load_3gpp_official_calendar(sess)
    synced: List[Dict[str, Any]] = []
    for mt in meetings_list:
        print(f"=== 处理会议: {mt.get('meeting_code') or mt.get('id')} ===")
        try:
            entries = sync_wg_config(sess, mt, default_kws, force=args.force, cal_map=cal_map)
            if entries:
                synced.extend(entries)
        except Exception as ex:
            print(f"  [ERROR] {mt.get('id')} 同步异常: {ex}")

    update_manifest(synced)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
