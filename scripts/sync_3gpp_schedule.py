#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
sync_3gpp_schedule.py — GitHub Actions 定时直连 3GPP FTP 自动抓取并解析会议 Schedule
====================================================================================
支持全系列工作组主流格式：
  - RAN1: 多轨道并行矩阵表（Online 3轨 / Offline 2轨 × Mon~Fri 合并表头 + 表格前标题识别 Online/Offline）
  - RAN2: 单日分组行（Monday~Friday 整行横跨）× Main room / Brk 1~3 room
  - RAN3: Agenda 文档内嵌简洁 Schedule 矩阵（排除大段 TDoc 列表与颜色图例表）
  - RAN4: PowerPoint (.pptx) 每页一天矩阵表（幻灯片标题含 Monday~Friday + Venue/Time 表头）
  - SA/CT: 标准清单表与 Excel 多 Sheet 日程表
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
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from html.parser import HTMLParser as _StdHTMLParser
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
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph
except ImportError:
    DocxDocument = None  # type: ignore
    DocxTable = None  # type: ignore
    DocxParagraph = None  # type: ignore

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

TIME_SLOT_RE = re.compile(
    r"(?:^|\b)([01]?\d|2[0-3])[:\.]([0-5]\d)\s*[-–—~to]+\s*([01]?\d|2[0-3])[:\.]([0-5]\d)(?:\b|$)",
    re.IGNORECASE,
)
AGENDA_RE = re.compile(
    r"(?:(?:AI|Agenda(?:\s*Item)?)\s*[:#]?\s*|\[)(\d+(?:\.\d+){1,4})(?:\])?",
    re.IGNORECASE,
)
BARE_AGENDA_RE = re.compile(r"(?:^|[\s\.])([1-9]\d?(?:\.\d+){1,3})\b")
DATE_ISO_RE = re.compile(r"\b(20\d{2})[-/\.](\d{1,2})[-/\.](\d{1,2})\b")
DATE_MD_RE = re.compile(
    r"\b(\d{1,2})\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\b|"
    r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})\b",
    re.IGNORECASE,
)
MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def now_bj_str() -> str:
    bj = timezone(timedelta(hours=8))
    return datetime.now(bj).strftime("%Y-%m-%d %H:%M (UTC+8)")


def nat_sort_key(s: str) -> List[Any]:
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(s or ""))]


def make_session() -> requests.Session:
    sess = requests.Session()
    sess.headers.update({
        "User-Agent": "Mozilla/5.0 (compatible; 3GPP-Schedule-AutoSync/1.1; +https://github.com/)"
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
            tl = tag.lower()
            if tl == "a":
                if self._cur_href is not None:
                    self.rows.append((self._cur_href, " ".join(self._cur_buf)))
                self._cur_href = (dict(attrs).get("href") or "").strip()
                self._cur_buf = []
        def handle_endtag(self, tag):
            tl = tag.lower()
            if tl in ("tr", "li", "p", "br") and self._cur_href is not None:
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
    # 若文件名同时包含 online 和 offline（如 "Draft RAN1#127 online and offline schedules - v02.docx"），归入 online 主合并文件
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
    # 匹配如 RAN2#137 / RAN2-136 / R2_136 / R2-135bis / TSGR2_137
    m = re.search(
        rf"(?:^|[^A-Za-z0-9])(?:TSG)?(?:{re.escape(wg)}|R{re.escape(wg[3:]) if wg.startswith('RAN') and len(wg)>3 else re.escape(wg)}|S{re.escape(wg[2:]) if wg.startswith('SA') and len(wg)>2 else re.escape(wg)})[#_\-\s]?(\d{{2,4}}[a-z]*)(?:[^A-Za-z0-9]|$)",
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
        # 综合比较文件修改日期与版本号（vXX / rXX），会中临时目录若版本更新自动胜出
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
# 通用 Schedule 表格解析引擎（全面适配 RAN1 / RAN2 / RAN3 / RAN4 / SA 格式）
# ==============================================================================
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
    md_m = DATE_MD_RE.search(s)
    if md_m:
        if md_m.group(1) and md_m.group(2):
            day_n, mon_n = int(md_m.group(1)), MONTH_MAP[md_m.group(2).lower()[:3]]
        else:
            mon_n, day_n = MONTH_MAP[md_m.group(3).lower()[:3]], int(md_m.group(4))
        try:
            dt = datetime(ref_year, mon_n, day_n)
            return WEEKDAY_CANON[dt.weekday()], dt.strftime("%Y-%m-%d")
        except ValueError:
            pass

    wd = detect_weekday(s)
    if wd is not None:
        day_lbl = WEEKDAY_CANON[wd]
        if re.match(r"^20\d{2}-\d{2}-\d{2}$", meeting_start_date or ""):
            try:
                base = datetime.strptime(meeting_start_date, "%Y-%m-%d")
                delta = (wd - base.weekday()) % 7
                dt = base + timedelta(days=delta)
                return day_lbl, dt.strftime("%Y-%m-%d")
            except ValueError:
                pass
        return day_lbl, ""
    return s[:16], ""


def normalize_time_slot(text: str) -> str:
    # 将换行、空格压缩后再匹配跨行时间（如 RAN1 的 "08:00\n~\n10:30"）
    compact = re.sub(r"\s+", " ", str(text or "")).strip()
    m = TIME_SLOT_RE.search(compact)
    if m:
        sh, sm, eh, em = int(m.group(1)), m.group(2), int(m.group(3)), m.group(4)
        return f"{sh:02d}:{sm}-{eh:02d}:{em}"
    # 兼容 RAN3 的 "08:00 / 08:30" 或 "19:00 / 20:00"
    m_slash = re.match(r"^([01]?\d|2[0-3])[:\.]([0-5]\d)\s*/\s*([01]?\d|2[0-3])[:\.]([0-5]\d)$", compact)
    if m_slash:
        return f"{int(m_slash.group(1)):02d}:{m_slash.group(2)}-{int(m_slash.group(3)):02d}:{m_slash.group(4)}"
    # 兼容 RAN3/RAN4 的 "09:00" 或 "14:00-EOM" 单点/收尾时间
    m_eom = re.search(r"\b([01]?\d|2[0-3])[:\.]([0-5]\d)\s*[-–—~]\s*(EOM|End)\b", compact, re.IGNORECASE)
    if m_eom:
        return f"{int(m_eom.group(1)):02d}:{m_eom.group(2)}-EOM"
    m_single = re.match(r"^([01]?\d|2[0-3])[:\.]([0-5]\d)$", compact)
    if m_single:
        return f"{int(m_single.group(1)):02d}:{m_single.group(2)}"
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
        # 兼容 RAN1 Offline 单元格首行如 "Xiaodong (80)" 或 "Sorour (150)"
        m_lead = re.match(r"^([A-Z][a-z]{2,18})\s*\(\d+\)", first_line)
        if m_lead and m_lead.group(1).lower() not in ("break", "lunch", "sweep", "note", "offline", "online"):
            chair = m_lead.group(1).strip()
        else:
            mp = re.search(r"\(([A-Z][a-z]{2,18})\)\s*$", first_line)
            if mp:
                chair = mp.group(1).strip()
    return ", ".join(agendas[:6]), chair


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

    # 跳过非日程表（如 Agenda 主文档中的 TDoc 审批表、重要日期/注册截止表、颜色图例表、Future meeting dates 表）
    first_row_joined = " ".join(cleaned_rows[0]).lower()
    if ("tdoc" in first_row_joined and "comments" in first_row_joined) or ("venue" in first_row_joined and "dates" in first_row_joined and "location" in first_row_joined):
        return []
    if "registration" in first_row_joined and "time" not in first_row_joined:
        return []
    if len(cleaned_rows[0]) == 1 and len(cleaned_rows) <= 8:
        return []
    if any("r3-xxxxxx" in r[0].lower() or "r2-xxxxxx" in r[0].lower() or "r1-xxxxxx" in r[0].lower() for r in cleaned_rows[:3] if r):
        return []

    # 严格日程表门禁：整张表必须至少包含 2 个有效时间段（如 09:00-10:30 或 09:00），否则视为普通行政/日期说明表直接跳过
    all_cells_text = " ".join(" ".join(r) for r in cleaned_rows)
    time_hits = TIME_SLOT_RE.findall(re.sub(r"\s+", " ", all_cells_text))
    if len(time_hits) < 2:
        # 仅当存在多列 Mon~Fri 表头且有单点时间（如 RAN3 的 09:00）时放行
        has_wd_hdr = any(sum(1 for c in r if detect_weekday(c) is not None) >= 3 for r in cleaned_rows[:3])
        if not has_wd_hdr:
            return []

    header_idx = 0
    best_score = -1
    for i in range(min(6, len(cleaned_rows))):
        joined = " ".join(cleaned_rows[i]).lower()
        score = 0
        for kw in ("time", "venue", "day", "date", "room", "session", "agenda", "topic", "main", "breakout", "brk", "chair", "mon", "tue", "wed", "thu", "fri"):
            if kw in joined:
                score += 1
        if score > best_score:
            best_score = score
            header_idx = i

    headers = cleaned_rows[header_idx]
    h_low = [h.lower() for h in headers]

    def find_col(kws: Tuple[str, ...]) -> int:
        for idx, h in enumerate(h_low):
            if any(k in h for k in kws):
                return idx
        return -1

    col_day = find_col(("day", "date", "日期", "星期"))
    col_time = find_col(("time", "slot", "venue", "时间", "时段"))
    col_room = find_col(("room", "location", "会场", "track"))
    col_agenda = find_col(("agenda", "ai ", "议题号"))
    col_topic = find_col(("topic", "subject", "title", "content", "discussion", "课题", "内容"))
    col_chair = find_col(("chair", "lead", "moderator", "主持"))
    col_type = find_col(("type", "mode", "online", "offline", "类型"))

    items: List[Dict[str, Any]] = []

    # ==========================================================================
    # 模式 B：列为 Mon ~ Fri 的日程矩阵（支持 RAN1 多轨道合并表头如 Monday×3 & RAN3 单列 Mon~Fri）
    # ==========================================================================
    header_weekdays = [detect_weekday(h) for h in headers]
    if sum(1 for w in header_weekdays if w is not None) >= 3:
        # 统计每个星期几在表头中连续出现的列数（用于给 RAN1 的 3 轨分配 Track 1/2/3）
        wd_total_cols: Dict[int, int] = {}
        for w in header_weekdays:
            if w is not None:
                wd_total_cols[w] = wd_total_cols.get(w, 0) + 1
        wd_col_seq: Dict[int, int] = {}
        col_track_name: Dict[int, str] = {}
        for ci, w in enumerate(header_weekdays):
            if w is None:
                continue
            seq = wd_col_seq.get(w, 0) + 1
            wd_col_seq[w] = seq
            if wd_total_cols.get(w, 1) > 1:
                if default_session_type == "Offline":
                    col_track_name[ci] = f"Offline Track {seq}"
                else:
                    col_track_name[ci] = "Main Room" if seq == 1 else f"Breakout {seq - 1}"
            else:
                col_track_name[ci] = "Offline Room" if default_session_type == "Offline" else "Main Room"

        cur_time = ""
        for row in cleaned_rows[header_idx + 1:]:
            row_joined = " ".join(c for c in row if c).strip()
            if not row_joined:
                continue
            # 过滤全行横跨的茶歇、午休、晚宴与结束声明行
            if re.match(r"^(morning coffee|afternoon coffee|lunch|coffee|tea|early dinner|all sessions end|blue\s+6g)\b", row_joined, re.IGNORECASE):
                continue

            ts = normalize_time_slot(row[0]) if row else ""
            if not ts and len(row) > 1:
                ts = normalize_time_slot(row[1])
            if ts:
                cur_time = ts

            seen_in_row = set()
            for ci, wd in enumerate(header_weekdays):
                if wd is None or ci >= len(row):
                    continue
                val = row[ci].strip()
                if not val or val in ("-", "—", "/", "N/A", "6GR"):
                    continue
                if re.match(r"^(lunch|coffee|tea|break|early dinner|end of meeting)\b", val, re.IGNORECASE):
                    continue
                # 合并单元格在 python-docx 中会复制到每一列，同一时段相同内容仅保留一次（保留最早轨道）
                dedup_sig = (wd, cur_time, val)
                if dedup_sig in seen_in_row:
                    continue
                seen_in_row.add(dedup_sig)

                day_lbl, sch_date = infer_schedule_date(headers[ci], meeting_start_date)
                ext_ag, ext_ch = extract_agenda_and_chair(val)
                room_lbl = col_track_name.get(ci, "Main Room")
                s_type = "Offline" if ("offline" in val.lower() or "offline" in room_lbl.lower() or default_session_type == "Offline") else "Online"
                items.append({
                    "day_label": day_lbl,
                    "schedule_date": sch_date,
                    "day_display": f"{sch_date} {day_lbl}".strip() if sch_date else day_lbl,
                    "time_slot": normalize_time_slot(val) or cur_time,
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
    # 模式 A：清单列表（显式有 Topic 列且有 Room/Agenda 列）
    # ==========================================================================
    if col_topic != -1 and (col_room != -1 or col_agenda != -1):
        cur_day_raw = forced_day_hint
        cur_time = ""
        for row in cleaned_rows[header_idx + 1:]:
            def cell(ci: int) -> str:
                return row[ci] if (0 <= ci < len(row)) else ""
            d_raw = cell(col_day) or cur_day_raw
            if cell(col_day):
                cur_day_raw = cell(col_day)
            t_raw = normalize_time_slot(cell(col_time)) or cell(col_time) or cur_time
            if cell(col_time):
                cur_time = normalize_time_slot(cell(col_time)) or cell(col_time)
            topic = cell(col_topic)
            agenda = cell(col_agenda)
            if not topic and not agenda:
                continue
            if re.match(r"^(lunch|coffee|break|tea)\b", topic, re.IGNORECASE):
                continue
            if not normalize_time_slot(t_raw):
                continue
            if re.search(r"\b(document number request|tdoc submission deadline|meeting registration|start of meeting|close of meeting)\b", topic, re.IGNORECASE):
                continue
            day_lbl, sch_date = infer_schedule_date(d_raw, meeting_start_date)
            room = normalize_room_label(cell(col_room)) if cell(col_room) else ("Offline Room" if default_session_type == "Offline" else "Main Room")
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
    skip_cols = {c for c in (col_day, col_time) if c >= 0}
    if not skip_cols:
        skip_cols = {0}
        if len(headers) >= 3 and any(normalize_time_slot(r[1]) for r in cleaned_rows[header_idx + 1:header_idx + 6] if len(r) > 1):
            skip_cols.add(1)
            col_day, col_time = 0, 1
        else:
            col_time = 0

    non_room_headers = {"", "no", "#", "registration", "deadline", "comments", "comment", "notes", "note", "status", "remark", "remarks", "1", "2", "3", "4", "5"}
    room_cols = [
        (i, normalize_room_label(headers[i] or f"Room {i}"))
        for i in range(len(headers))
        if i not in skip_cols and headers[i].strip().lower() not in non_room_headers
    ]
    cur_day_raw = forced_day_hint
    cur_time = ""

    for row in cleaned_rows[header_idx + 1:]:
        non_empty = [c for c in row if c]
        if not non_empty:
            continue
        # 整行合并的星期标题行（如 RAN2 的 "Monday" ~ "Friday"）
        if len(set(non_empty)) == 1 and (detect_weekday(non_empty[0]) is not None or DATE_ISO_RE.search(non_empty[0]) or DATE_MD_RE.search(non_empty[0])):
            cur_day_raw = non_empty[0]
            continue

        if col_day >= 0 and col_day < len(row) and row[col_day]:
            if detect_weekday(row[col_day]) is not None or DATE_ISO_RE.search(row[col_day]) or DATE_MD_RE.search(row[col_day]):
                cur_day_raw = row[col_day]
        if col_time >= 0 and col_time < len(row) and row[col_time]:
            ts = normalize_time_slot(row[col_time])
            if ts:
                cur_time = ts
            elif re.match(r"^(lunch|coffee|tea|break)\b", row[col_time], re.IGNORECASE):
                continue
        elif row and normalize_time_slot(row[0]):
            cur_time = normalize_time_slot(row[0])

        day_lbl, sch_date = infer_schedule_date(cur_day_raw, meeting_start_date)
        seen_in_row = set()

        for ci, room_name in room_cols:
            if ci >= len(row):
                continue
            val = row[ci].strip()
            if not val or val in ("-", "—", "/", "N/A"):
                continue
            if re.match(r"^(lunch|coffee|tea|break|plenary break|no session)\b", val, re.IGNORECASE):
                continue
            if (cur_time, val) in seen_in_row:
                continue
            seen_in_row.add((cur_time, val))

            eff_time = normalize_time_slot(val) or cur_time
            if not eff_time:
                continue
            if re.search(r"\b(document number request|tdoc submission deadline|meeting registration|start of meeting|close of meeting)\b", val, re.IGNORECASE):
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

    # 按文档实际流式顺序遍历段落与表格，识别每个表格上方最近的标题（区分 RAN1 的 Online vs Offline 表格）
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
        # 收集当前页所有非表格文本框的星期标题（RAN4 PPTX 每页顶部写着 Monday / Tuesday ...）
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
                row_vals = []
                for c_i in range(1, max_c + 1):
                    v = merged_val.get((r_i, c_i), ws.cell(r_i, c_i).value)
                    if isinstance(v, datetime):
                        row_vals.append(v.strftime("%Y-%m-%d"))
                    else:
                        row_vals.append("" if v is None else str(v).strip())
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
    """从文档抬头段落提取真实会期（start_date / end_date）与地点（location）"""
    out = {"start_date": "", "end_date": "", "location": ""}
    txt = str(text or "")
    # 1) 匹配同月跨日：如 "24 – 28 Aug 2026" / "16-20 Nov 2026" / "Nov. 16-20, 2026" / "7 - 10 December 2026"
    m1 = re.search(
        r"\b(\d{1,2})\s*[-–—~to]+\s*(\d{1,2})\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[,\s]+(20\d{2})\b",
        txt,
        re.IGNORECASE,
    )
    if m1:
        d1, d2, mon_s, yr_s = int(m1.group(1)), int(m1.group(2)), m1.group(3).lower()[:3], int(m1.group(4))
        mo = MONTH_MAP.get(mon_s, 0)
        if mo and 1 <= d1 <= d2 <= 31:
            try:
                out["start_date"] = datetime(yr_s, mo, d1).strftime("%Y-%m-%d")
                out["end_date"] = datetime(yr_s, mo, d2).strftime("%Y-%m-%d")
            except ValueError:
                pass
    if not out["start_date"]:
        m2 = re.search(
            r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s*(\d{1,2})\s*[-–—~to]+\s*(\d{1,2})[,\s]+(20\d{2})\b",
            txt,
            re.IGNORECASE,
        )
        if m2:
            mon_s, d1, d2, yr_s = m2.group(1).lower()[:3], int(m2.group(2)), int(m2.group(3)), int(m2.group(4))
            mo = MONTH_MAP.get(mon_s, 0)
            if mo and 1 <= d1 <= d2 <= 31:
                try:
                    out["start_date"] = datetime(yr_s, mo, d1).strftime("%Y-%m-%d")
                    out["end_date"] = datetime(yr_s, mo, d2).strftime("%Y-%m-%d")
                except ValueError:
                    pass
    # 2) 匹配 "City, Country" 地点行（在日期之前或同一行）
    for line in txt.splitlines()[:12]:
        ln = line.strip()
        if not ln or len(ln) > 90:
            continue
        ml = re.search(r"^([A-Z][A-Za-z\s\-]+,\s*[A-Z][A-Za-z\s\-]+?)(?:[,\s]+\d{1,2}\s*[-–]|$)", ln)
        if ml and not re.search(r"(3GPP|TSG|Agenda|Source|Title|Document|Approval)", ml.group(1), re.IGNORECASE):
            out["location"] = ml.group(1).strip().rstrip(",")
            break
    return out


def extract_file_meeting_meta(filename: str, raw_bytes: bytes) -> Dict[str, str]:
    meta = {"start_date": "", "end_date": "", "location": ""}
    for sub_name, sub_bytes in unpack_file_bytes(filename, raw_bytes):
        low = sub_name.lower()
        head_txt = ""
        if low.endswith(".docx") and DocxDocument is not None:
            try:
                doc = DocxDocument(io.BytesIO(sub_bytes))
                head_txt = "\n".join(p.text.strip() for p in doc.paragraphs[:15] if p.text.strip())
            except Exception:
                pass
        elif low.endswith(".pptx") and PptxPresentation is not None:
            try:
                prs = PptxPresentation(io.BytesIO(sub_bytes))
                if prs.slides:
                    head_txt = "\n".join(sh.text_frame.text.strip() for sh in prs.slides[0].shapes if sh.has_text_frame)
            except Exception:
                pass
        if head_txt:
            cand = extract_meeting_meta_from_text(head_txt)
            if cand["start_date"] and not meta["start_date"]:
                meta["start_date"] = cand["start_date"]
                meta["end_date"] = cand["end_date"]
            if cand["location"] and not meta["location"]:
                meta["location"] = cand["location"]
    return meta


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
# 稳定指纹 + 智能增量 Diff
# ==============================================================================
def item_fingerprint(it: Dict[str, Any]) -> str:
    ag = str(it.get("agenda_item") or "").strip().lower()
    head = str(it.get("topic") or "").splitlines()[0].strip().lower()[:64] if it.get("topic") else ""
    st = str(it.get("session_type") or "Online").lower()
    return f"{st}|{ag}|{head}"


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
    if not old_items:
        for it in new_items:
            it["change_flag"] = ""
            it["prev_schedule_info"] = ""
        return new_items, {"new": len(new_items), "updated": 0, "cancelled": 0}

    old_by_fp: Dict[str, Dict[str, Any]] = {}
    for oi in old_items:
        if oi.get("status") == "Cancelled":
            continue
        old_by_fp[item_fingerprint(oi)] = oi

    new_types = {str(it.get("session_type") or "Online") for it in new_items}
    matched_fps = set()
    merged: List[Dict[str, Any]] = []
    stats = {"new": 0, "updated": 0, "cancelled": 0}

    for ni in new_items:
        fp = item_fingerprint(ni)
        prev = old_by_fp.get(fp)
        if not prev:
            ni["change_flag"] = "NEW"
            ni["prev_schedule_info"] = ""
            stats["new"] += 1
        else:
            matched_fps.add(fp)
            old_slot = f"{prev.get('day_display', '')} {prev.get('time_slot', '')} · {prev.get('room', '')}".strip()
            new_slot = f"{ni.get('day_display', '')} {ni.get('time_slot', '')} · {ni.get('room', '')}".strip()
            if old_slot != new_slot:
                ni["change_flag"] = "UPDATED"
                ni["status"] = "Changed"
                ni["prev_schedule_info"] = f"Prev: {old_slot}"
                stats["updated"] += 1
            else:
                ni["change_flag"] = ""
                ni["prev_schedule_info"] = ""
        merged.append(ni)

    for fp, oi in old_by_fp.items():
        if fp in matched_fps:
            continue
        # 跳过旧版遗留的“无日期且无时间段”大纲/杂项条目，避免产生大量 Unscheduled 已取消噪音
        if not (str(oi.get("day_display") or "").strip() or str(oi.get("schedule_date") or "").strip()) and not str(oi.get("time_slot") or "").strip():
            continue
        if str(oi.get("session_type") or "Online") not in new_types:
            merged.append(oi)
            continue
        cancelled = dict(oi)
        cancelled["status"] = "Cancelled"
        cancelled["change_flag"] = "CANCELLED"
        old_slot = f"{oi.get('day_display', '')} {oi.get('time_slot', '')} · {oi.get('room', '')}".strip()
        cancelled["prev_schedule_info"] = f"Prev: {old_slot} (removed)"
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

    picked_files, detected_code = discover_candidate_files(sess, mt_cfg, default_keywords)
    if not picked_files:
        print(f"  [SKIP] {mt_id}: 未在目标 3GPP FTP 目录找到匹配 Schedule 文件（保留现有数据）")
        if old_payload:
            return {
                "id": mt_id,
                "meeting_code": old_payload.get("meeting", {}).get("meeting_code") or mt_cfg.get("meeting_code") or mt_id,
                "wg_name": old_payload.get("meeting", {}).get("wg_name") or mt_cfg.get("wg_name", ""),
                "start_date": old_payload.get("meeting", {}).get("start_date") or mt_cfg.get("start_date", ""),
                "end_date": old_payload.get("meeting", {}).get("end_date") or mt_cfg.get("end_date", ""),
                "location": old_payload.get("meeting", {}).get("location") or mt_cfg.get("location", ""),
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
            "meeting_code": old_payload.get("meeting", {}).get("meeting_code") or detected_code or mt_id,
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

    parsed_all: List[Dict[str, Any]] = []
    source_names: List[str] = []
    source_urls: List[str] = []
    eff_start = str(mt_cfg.get("start_date") or "").strip()
    eff_end = str(mt_cfg.get("end_date") or "").strip()
    eff_loc = str(mt_cfg.get("location") or "").strip()
    if eff_loc == "3GPP FTP Auto":
        eff_loc = ""

    for f in picked_files:
        print(f"  [FETCH] {mt_id} <- {f['name']} ({f['url']})")
        resp = sess.get(f["url"], timeout=35)
        resp.raise_for_status()
        if not eff_start or not eff_loc:
            fmeta = extract_file_meeting_meta(f["name"], resp.content)
            if not eff_start and fmeta["start_date"]:
                eff_start = fmeta["start_date"]
            if not eff_end and fmeta["end_date"]:
                eff_end = fmeta["end_date"]
            if not eff_loc and fmeta["location"]:
                eff_loc = fmeta["location"]
        items = parse_schedule_file(f["name"], resp.content, eff_start, f.get("bucket", "online"))
        print(f"          解析出 {len(items)} 条日程")
        parsed_all.extend(items)
        source_names.append(f["name"])
        source_urls.append(f["url"])

    # 若日程条目中提取到了具体 YYYY-MM-DD 日期，自动反推并补全整场会议的 start_date / end_date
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
    default_kws = cfg.get("default_keywords") or ["schedule", "offline", "timeplan"]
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
