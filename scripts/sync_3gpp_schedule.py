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

ALLOWED_EXTS = (".docx", ".xlsx", ".xlsm", ".csv", ".pptx", ".zip")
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
    r"no\s+(?:meeting|session|sessions|plenary|breakout)s?|"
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
        "User-Agent": "Mozilla/5.0 (compatible; 3GPP-Schedule-AutoSync/1.2; +https://github.com/)"
    })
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


def version_rank(filename: str, date_str: str = "") -> Tuple[int, int, str, List[Any]]:
    stem = Path(filename).stem.lower()
    m_ver = re.findall(r"(?:^|[_\-\s\.])(?:v|ver|r|rev|draft)(\d{1,3})(?:[a-z]?)(?=$|[_\-\s\.])", stem)
    ver_num = int(m_ver[-1]) if m_ver else -1
    m_tail = re.search(r"(\d{1,3})$", stem)
    tail_num = int(m_tail.group(1)) if m_tail else -1
    return (ver_num, tail_num, date_str or "", nat_sort_key(filename))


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
    alias_r = f"R{wg[3:]}" if wg.startswith("RAN") and len(wg) > 3 else wg
    alias_s = f"S{wg[2:]}" if wg.startswith("SA") and len(wg) > 2 else wg
    m = re.search(
        rf"(?:^|[^A-Za-z0-9])(?:TSG)?(?:{re.escape(wg)}|{re.escape(alias_r)}|{re.escape(alias_s)})[#_\-\s]?(\d{{2,4}}[a-z]*)(?:[^A-Za-z0-9]|$)",
        stem,
        re.IGNORECASE,
    )
    if m:
        return f"{wg}#{m.group(1)}"
    return fallback_code


def discover_candidate_files(
    sess: requests.Session,
    mt_cfg: Dict[str, Any],
    default_keywords: List[str],
) -> Tuple[List[Dict[str, str]], str]:
    keywords = [k.lower() for k in (mt_cfg.get("keywords") or default_keywords)]
    urls_to_scan: List[str] = []
    detected_code = mt_cfg.get("meeting_code") or ""
    sub_dirs = mt_cfg.get("sub_dirs") or ["Agenda/", "Inbox/", ""]

    # 1. 优先加入会中实时临时目录（Meetings_3GPP_SYNC/<WG>/ 及其 Agenda/、Inbox/）
    for live_base in (mt_cfg.get("live_sync_urls") or []):
        lb = live_base.strip()
        if not lb:
            continue
        if not lb.endswith("/"):
            lb += "/"
        for sd in sub_dirs:
            full_sd = urllib.parse.urljoin(lb, sd)
            if full_sd not in urls_to_scan:
                urls_to_scan.append(full_sd)

    # 2. 加入正式归档目录（最新届次 TSG*_xxx 及其 Agenda/、Inbox/）
    if mt_cfg.get("auto_latest"):
        pat = re.compile(mt_cfg.get("folder_pattern") or r"^TSG[A-Z0-9]+_\d+[a-z]*$", re.IGNORECASE)
        for parent_u in (mt_cfg.get("ftp_parent_urls") or []):
            try:
                dirs = [e for e in list_ftp_links(sess, parent_u) if e["is_dir"] and pat.match(e["name"])]
                if not dirs:
                    continue
                dirs.sort(key=lambda e: nat_sort_key(e["name"]), reverse=True)
                latest_dir = dirs[0]
                m_num = re.search(r"_(\d+[a-z]*)$", latest_dir["name"], re.IGNORECASE)
                if m_num and mt_cfg.get("wg_name"):
                    detected_code = f"{mt_cfg['wg_name']}#{m_num.group(1)}"
                for sd in sub_dirs:
                    full_sd = urllib.parse.urljoin(latest_dir["url"], sd)
                    if full_sd not in urls_to_scan:
                        urls_to_scan.append(full_sd)
            except Exception as ex:
                print(f"  [WARN] 探测父目录失败 {parent_u}: {ex}")
    else:
        for u in (mt_cfg.get("remote_urls") or []):
            if u not in urls_to_scan:
                urls_to_scan.append(u)

    candidates: List[Dict[str, str]] = []
    seen_urls = set()
    for u in urls_to_scan:
        u_clean = u.strip()
        if not u_clean:
            continue
        low_u = u_clean.lower()
        if any(low_u.endswith(ext) for ext in ALLOWED_EXTS):
            if u_clean not in seen_urls:
                seen_urls.add(u_clean)
                candidates.append({
                    "name": urllib.parse.unquote(u_clean.split("/")[-1]),
                    "url": u_clean,
                    "date_str": "",
                })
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
            if any(k in nl for k in keywords):
                if e["url"] not in seen_urls:
                    seen_urls.add(e["url"])
                    candidates.append(e)

    if not candidates:
        return [], detected_code

    buckets: Dict[str, List[Dict[str, str]]] = {}
    for c in candidates:
        b = classify_schedule_bucket(c["name"])
        buckets.setdefault(b, []).append(c)

    picked: List[Dict[str, str]] = []
    for b_name in ("online", "offline"):
        lst = buckets.get(b_name) or []
        if not lst:
            continue
        lst.sort(key=lambda x: (x.get("date_str", ""), version_rank(x["name"], x.get("date_str", ""))), reverse=True)
        top = dict(lst[0])
        top["bucket"] = b_name
        picked.append(top)

    if picked and mt_cfg.get("wg_name"):
        detected_code = _infer_meeting_code_from_filename(picked[0]["name"], mt_cfg["wg_name"], detected_code)
    return picked, detected_code


def _decode_zip_name(zi: zipfile.ZipInfo) -> str:
    try:
        return zi.filename if (zi.flag_bits & 0x800) else zi.filename.encode("cp437").decode("gbk")
    except Exception:
        return zi.filename


def unpack_file_bytes(filename: str, raw_bytes: bytes) -> List[Tuple[str, bytes]]:
    if not filename.lower().endswith(".zip"):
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
    s = str(text or "").strip().lower()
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
    m = TIME_SLOT_RE.search(compact)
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
    m_single = re.match(r"^([01]?\d|2[0-3])[:\.h]([0-5]\d)(?::[0-5]\d)?\s*(am|pm)?$", compact, re.IGNORECASE)
    if m_single:
        sh = _to_24h(int(m_single.group(1)), m_single.group(3))
        return f"{sh:02d}:{m_single.group(2)}"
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
        has_single_t = any(normalize_time_slot(r[0]) for r in cleaned_rows[1:] if r)
        has_split_se = any(("start" in " ".join(r).lower() and "end" in " ".join(r).lower()) for r in cleaned_rows[:4])
        if not ((has_wd_hdr and has_single_t) or has_split_se):
            return []

    header_idx = 0
    best_score = -1
    for i in range(min(6, len(cleaned_rows))):
        joined = " ".join(cleaned_rows[i]).lower()
        score = 0
        for kw in ("time", "start", "end", "venue", "day", "date", "room", "session", "agenda", "topic", "main", "breakout", "brk", "chair", "mon", "tue", "wed", "thu", "fri"):
            if kw in joined:
                score += 1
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
    if col_topic != -1 and (col_room != -1 or col_agenda != -1):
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
        for tbl in tables:
            grid = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            all_items.extend(parse_2d_table(grid, start_date, default_type, forced_day_hint=day_hint))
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
            all_items.extend(parse_2d_table(grid, start_date, s_type))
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

    # 5) 匹配 "City, Country" 地点行（剥离后方附带的日期区间，如 "Calgary, Canada, Nov. 16-20, 2026"）
    for line in txt.splitlines()[:18]:
        ln = line.strip()
        if not ln or len(ln) > 110:
            continue
        # 剔除行尾日期部分再匹配 City, Country
        ln_nodate = re.sub(
            r"[,\s]+(?:(?:\d{1,2}\s*[-–—~]|\d{1,2}\s*(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec))|"
            r"(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*\d{1,2})|20\d{2}-).*$",
            "",
            ln,
            flags=re.IGNORECASE,
        ).strip().rstrip(",")
        ml = re.match(r"^([A-Z][A-Za-z\s\-]{1,30},\s*[A-Z][A-Za-z\s\-]{1,30})$", ln_nodate)
        if ml and not re.search(r"(3GPP|TSG|Agenda|Source|Title|Document|Approval|Meeting|Session|Deadline|Schedule)", ml.group(1), re.IGNORECASE):
            out["location"] = ml.group(1).strip()
            break
    return out


def extract_file_meeting_meta(filename: str, raw_bytes: bytes) -> Dict[str, str]:
    meta = {"start_date": "", "end_date": "", "location": ""}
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
        if str(oi.get("room") or "").strip().lower() in NON_ROOM_HEADERS:
            continue
        if not (str(oi.get("day_display") or "").strip() or str(oi.get("schedule_date") or "").strip()) and not str(oi.get("time_slot") or "").strip():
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


def sync_one_meeting(
    sess: requests.Session,
    mt_cfg: Dict[str, Any],
    default_keywords: List[str],
    force: bool = False,
) -> Optional[Dict[str, Any]]:
    mt_id = re.sub(r"[^\w\-]+", "_", str(mt_cfg.get("id") or mt_cfg.get("meeting_code") or "MEETING"))
    out_file = DATA_DIR / f"{mt_id}.json"

    old_payload: Dict[str, Any] = {}
    if out_file.is_file():
        try:
            old_payload = json.loads(out_file.read_text(encoding="utf-8"))
        except Exception:
            old_payload = {}
    old_mt = old_payload.get("meeting") if isinstance(old_payload.get("meeting"), dict) else {}

    eff_start = str(mt_cfg.get("start_date") or old_mt.get("start_date") or "").strip()
    eff_end = str(mt_cfg.get("end_date") or old_mt.get("end_date") or "").strip()
    eff_loc = str(mt_cfg.get("location") or old_mt.get("location") or "").strip()
    if eff_loc == "3GPP FTP Auto":
        eff_loc = ""

    picked_files, detected_code = discover_candidate_files(sess, mt_cfg, default_keywords)
    if not picked_files:
        print(f"  [SKIP] {mt_id}: 未在目标 3GPP FTP 目录找到匹配 Schedule 文件（保留现有数据）")
        if old_payload:
            return {
                "id": mt_id,
                "meeting_code": old_mt.get("meeting_code") or mt_cfg.get("meeting_code") or mt_id,
                "wg_name": old_mt.get("wg_name") or mt_cfg.get("wg_name", ""),
                "start_date": eff_start,
                "end_date": eff_end,
                "location": eff_loc,
                "file": f"data/{mt_id}.json",
                "source_files": old_payload.get("source_files", []),
                "item_count": len(old_payload.get("items", [])),
                "last_synced_at": old_payload.get("last_synced_at", ""),
                "managed_by": "github_actions",
            }
        return None

    source_sig = "|".join(f"{f['name']}@{f.get('date_str','')}" for f in picked_files)
    if not force and old_payload.get("source_sig") == source_sig and old_payload.get("items"):
        print(f"  [UNCHANGED] {mt_id}: 源文件未变 ({source_sig})，跳过下载解析")
        return {
            "id": mt_id,
            "meeting_code": old_mt.get("meeting_code") or detected_code or mt_id,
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

    # 重新抓取时以配置 + 文档抬头元数据优先（避免继承旧错误日期）
    eff_start = str(mt_cfg.get("start_date") or "").strip()
    eff_end = str(mt_cfg.get("end_date") or "").strip()
    eff_loc = str(mt_cfg.get("location") or "").strip()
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
        if not eff_start or not eff_loc:
            fmeta = extract_file_meeting_meta(f["name"], resp.content)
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

    # 若日程条目中提取到了具体 YYYY-MM-DD 日期，反推整场会议的 start_date / end_date，并回填无日期的 Mon~Fri 条目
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
        print(f"  [WARN] {mt_id}: 文件下载成功但解析出 0 条有效日程，保留旧版以防误清")
        return None

    merged_items, diff_stats = compute_diff_merge(old_payload.get("items", []), parsed_all)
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
                "meeting_code": detected_code or mt_cfg.get("meeting_code") or mt_id,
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
        "meeting_code": detected_code or mt_cfg.get("meeting_code") or mt_id,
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


def update_manifest(synced_entries: List[Dict[str, Any]]) -> None:
    existing_other: List[Dict[str, Any]] = []
    synced_ids = {e["id"] for e in synced_entries}
    if MANIFEST_PATH.is_file():
        try:
            old_m = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
            for item in old_m.get("meetings", []):
                if item.get("id") not in synced_ids and (ROOT_DIR / item.get("file", "")).is_file():
                    existing_other.append(item)
        except Exception:
            pass

    all_entries = [_apply_auto_experimental(e) for e in (synced_entries + existing_other)]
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
    print(f"[MANIFEST] 已更新 {MANIFEST_PATH}（共 {len(all_entries)} 场会议）")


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
    synced: List[Dict[str, Any]] = []
    for mt in meetings_list:
        print(f"=== 处理会议: {mt.get('meeting_code') or mt.get('id')} ===")
        try:
            entry = sync_one_meeting(sess, mt, default_kws, force=args.force)
            if entry:
                synced.append(entry)
        except Exception as ex:
            print(f"  [ERROR] {mt.get('id')} 同步异常: {ex}")

    update_manifest(synced)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
