# tdnet_mgmt_overview_scrape_v7.py
# -*- coding: utf-8 -*-
"""
TDnet開示一覧から「決算短信」かつ「XBRL(ZIP)あり」を対象に、
ZIP内の定性情報（qualitative.htm 等）から「経営成績等の概況」相当テキストを抽出してCSV出力する。

v7 (accumulation + GitHub auto-push + JPX ticker filter):
- --accumulate (default ON): 既存CSVにzip_urlで重複排除しながら追記
- --since-last: 既存CSVの最新日翌日から今日まで自動で期間を決定
- --gh-push / --gh-token / --gh-owner / --gh-repo / --gh-branch / --gh-csv-path:
    実行後にGitHub Contents APIでCSVを自動コミット&プッシュ。
    push前にGitHub上の最新CSVをpullしてからマージするため、複数端末から実行しても重複しない。
- HTTP 429 (Too Many Requests) への Retry-After 対応
- デフォルト出力ファイル名を accumulate ON 時は tdnet_mgmt_overview.csv に統一
- --jpx-filter (default ON): JPX上場銘柄リスト(data_j.xls)を参照し、以下の区分を取得対象から除外:
    ETF・ETN / PRO Market / プライム（外国株式）/ スタンダード（外国株式）/
    グロース（外国株式）/ REIT・ベンチャーファンド・カントリーファンド・インフラファンド / 出資証券

v6 (inherited):
- 期間取得（--start-date/--end-date, --days）対応
- tableレイアウト本文の取りこぼし対策
- 目次（点線リーダ）誤ヒット対策
- STOP判定の誤発火対策（開始見出し自身の語に反応しない）
- ローカルZIP一括検証（--local-zip-glob）対応
- source_html / extract_method / note 列を追加
- 回帰修正: 「経営成績及び財政状態」「当期の概況」「業績全般の概況」等の見出しを追加対応
- 複合見出し（経営成績・財政状態）でSTOP誤発火して空抽出になる不具合を修正
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import io
import os
import random
import re
import sys
import time
import zipfile
from pathlib import Path
from typing import Dict, Iterable, List, Optional

import pandas as pd
import requests
from bs4 import BeautifulSoup
from bs4.element import Tag

BASE = "https://www.release.tdnet.info/inbs/"
UA = "Mozilla/5.0 (compatible; tdnet-mgmt-overview-scraper/7.0; +https://example.invalid)"

JPX_LISTED_URL = (
    "https://www.jpx.co.jp/markets/statistics-equities/misc/"
    "tvdivq0000001vg2-att/data_j.xls"
)

# 市場・商品区分のうち取得対象から除外するカテゴリ
JPX_EXCLUDE_TYPES: frozenset = frozenset([
    "ETF・ETN",
    "PRO Market",
    "プライム（外国株式）",
    "スタンダード（外国株式）",
    "グロース（外国株式）",
    "REIT・ベンチャーファンド・カントリーファンド・インフラファンド",
    "出資証券",
])

_FIN_RESULTS_PATTERNS = [
    re.compile(r"決算短信"),
    re.compile(r"\bFinancial\s+Results\b", re.IGNORECASE),
    re.compile(r"\bConsolidated\s+Financial\s+Results\b", re.IGNORECASE),
    re.compile(r"\bQuarterly\s+Financial\s+Results\b", re.IGNORECASE),
]

PERF_SECTION_PATTERNS = [
    re.compile(r"経営成績等の概況"),
    re.compile(r"経営成績の概況"),
    re.compile(r"業績(?:等)?の概況"),
    re.compile(r"経営成績に関する説明"),
    re.compile(r"経営成績に関する分析"),
    re.compile(r"経営成績の状況"),
    re.compile(r"経営成績に関する概要"),
    re.compile(r"経営成績(?:及び|・)財政状態"),
    re.compile(r"経営成績(?:・|及び)財政状態に関する概要"),
    re.compile(r"当期の概況"),
    re.compile(r"業績全般の概況"),
    re.compile(r"連結経営成績"),
    re.compile(r"当四半期.*経営成績"),
    re.compile(r"当第.*経営成績"),
    re.compile(r"当連結会計年度.*経営成績"),
    re.compile(r"当四半期決算の概況"),
    re.compile(r"^\s*[（(]?[0-9０-９一二三四五六七八九十]+[)）]?\s*経営成績\s*$"),
    re.compile(r"Results\s+of\s+operations", re.IGNORECASE),
    re.compile(r"Operating\s+results", re.IGNORECASE),
    re.compile(r"Business\s+performance", re.IGNORECASE),
]

QUAL_TOP_PATTERNS = [
    re.compile(r"当四半期決算に関する定性的情報"),
    re.compile(r"当四半期(?:連結)?決算に関する定性的情報"),
    re.compile(r"定性的情報"),
    re.compile(r"経営成績(?:及び|・)財政状態"),
    re.compile(r"^\s*[0-9０-９一二三四五六七八九十]+[\.．]\s*経営成績\s*$"),
    re.compile(r"^\s*経営成績\s*$"),
]

STOP_PATTERNS = [
    re.compile(r"財政状態"),
    re.compile(r"キャッシュ[・･\-－]フロー"),
    re.compile(r"キャッシュフロー"),
    re.compile(r"連結財政状態"),
    re.compile(r"セグメント"),
    re.compile(r"業績予想"),
    re.compile(r"配当"),
    re.compile(r"重要事象"),
    re.compile(r"継続企業"),
]

TOC_LONG_DOTS = re.compile(r"(?:\u2026|…){2,}|(?:\.){3,}|(?:・){5,}")
TOC_PAGE_END = re.compile(r"(?:\u2026|…|\.|・){2,}\s*\d+\s*$")


# ──────────────────────────────────────────
# Text utilities
# ──────────────────────────────────────────

def normalize_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\r\n?", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def is_financial_results_title(title: str) -> bool:
    t = normalize_text(title)
    return bool(t and any(p.search(t) for p in _FIN_RESULTS_PATTERNS))


# ──────────────────────────────────────────
# HTTP helpers
# ──────────────────────────────────────────

def request_with_retry(
    session: requests.Session,
    url: str,
    timeout: int = 30,
    retries: int = 5,
    backoff: float = 2.0,
) -> requests.Response:
    """GET with retry.  Handles HTTP 429 via Retry-After header."""
    last_exc: Optional[Exception] = None
    for i in range(retries):
        try:
            r = session.get(url, timeout=timeout)
            if r.status_code == 429:
                # Respect Retry-After if present, otherwise exponential backoff
                wait = float(r.headers.get("Retry-After", backoff ** (i + 2)))
                time.sleep(wait + random.random())
                continue
            if r.status_code >= 500:
                raise requests.HTTPError(f"HTTP {r.status_code}", response=r)
            return r
        except requests.HTTPError:
            raise
        except Exception as e:
            last_exc = e
            if i == retries - 1:
                raise
            time.sleep((backoff ** i) + random.random() * 0.4)
    raise last_exc or RuntimeError("max retries exceeded")


def fetch_text(session: requests.Session, url: str, timeout: int = 30) -> str:
    r = request_with_retry(session, url, timeout=timeout)
    r.raise_for_status()
    r.encoding = r.apparent_encoding or "utf-8"
    return r.text


def fetch_bytes(session: requests.Session, url: str, timeout: int = 60) -> bytes:
    r = request_with_retry(session, url, timeout=timeout)
    r.raise_for_status()
    return r.content


# ──────────────────────────────────────────
# GitHub Contents API helpers
# ──────────────────────────────────────────

def gh_get_file_sha(token: str, owner: str, repo: str, path: str, branch: str) -> Optional[str]:
    """Return SHA of an existing file, or None if the file does not exist."""
    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github.v3+json",
    }
    r = requests.get(url, headers=headers, params={"ref": branch}, timeout=30)
    if r.status_code == 404:
        return None
    r.raise_for_status()
    return r.json().get("sha")


def gh_download_csv(token: str, owner: str, repo: str, path: str, branch: str) -> Optional[bytes]:
    """Download raw file content from GitHub.  Returns None if the file does not exist."""
    url = f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/{path}"
    headers = {}
    if token:
        headers["Authorization"] = f"token {token}"
    r = requests.get(url, headers=headers, timeout=60)
    if r.status_code == 404:
        return None
    r.raise_for_status()
    return r.content


def gh_push_csv(
    token: str,
    owner: str,
    repo: str,
    path: str,
    content: bytes,
    branch: str,
    message: str,
) -> None:
    """Create or update a file in GitHub via Contents API."""
    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github.v3+json",
    }
    sha = gh_get_file_sha(token, owner, repo, path, branch)
    payload: Dict = {
        "message": message,
        "content": base64.b64encode(content).decode(),
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha
    r = requests.put(url, headers=headers, json=payload, timeout=60)
    r.raise_for_status()


# ──────────────────────────────────────────
# JPX ticker filter
# ──────────────────────────────────────────

def _normalize_ticker_str(v) -> Optional[str]:
    """Convert ticker value from XLS (float like 1301.0 or string like '130A') to 4-char string."""
    if v is None:
        return None
    s = str(v).strip().upper()
    if not s or s in ("NAN", "NONE", ""):
        return None
    # Excel numeric artifact: 1301.0 → "1301"
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d{4}", s):
        return s
    if re.fullmatch(r"\d{3}[A-Z0-9]", s):
        return s
    if re.fullmatch(r"\d{4}[A-Z]", s):
        return s
    return None


def build_excluded_tickers(
    url: str = JPX_LISTED_URL,
    session: Optional[requests.Session] = None,
    exclude_types: frozenset = JPX_EXCLUDE_TYPES,
    verbose: bool = True,
) -> frozenset:
    """JPX上場銘柄リスト(data_j.xls)をダウンロードし、除外対象ticker集合を返す。

    - Column B (index 1): 証券コード
    - Column D (index 3): 市場・商品区分
    Row 0 はヘッダ行、Row 1 以降がデータ。

    xlrd が未インストールの場合は空の frozenset を返し、警告を出す。
    """
    try:
        import xlrd  # noqa: F401 – optional dependency
    except ImportError:
        print(
            "[warn] JPX filter: xlrd not installed. "
            "Run `pip install xlrd` to enable ticker filtering. "
            "Proceeding without filter.",
            file=sys.stderr,
        )
        return frozenset()

    try:
        import xlrd as _xlrd

        sess = session or requests.Session()
        sess.headers.setdefault("User-Agent", UA)
        r = sess.get(url, timeout=60)
        r.raise_for_status()

        wb = _xlrd.open_workbook(file_contents=r.content)
        ws = wb.sheet_by_index(0)

        excluded: set = set()
        for i in range(1, ws.nrows):  # row 0 = header
            raw_code = ws.cell_value(i, 1)   # Column B
            raw_type = ws.cell_value(i, 3)   # Column D
            mtype = str(raw_type).strip() if raw_type else ""
            if mtype not in exclude_types:
                continue
            t = _normalize_ticker_str(raw_code)
            if t:
                excluded.add(t)

        result = frozenset(excluded)
        if verbose:
            print(
                f"[JPX filter] loaded {ws.nrows - 1} listings → "
                f"{len(result)} tickers excluded "
                f"({', '.join(sorted(exclude_types)[:3])}…)"
            )
        return result

    except Exception as e:
        print(f"[warn] JPX filter: failed to load excluded tickers: {e}", file=sys.stderr)
        return frozenset()


# ──────────────────────────────────────────
# TDNet scraping
# ──────────────────────────────────────────

def iter_daily_xbrl_zip_links(session: requests.Session, day: dt.date, max_pages: int = 120) -> List[dict]:
    ymd = day.strftime("%Y%m%d")
    out: List[dict] = []

    def clean(s: str) -> str:
        return normalize_text(s)

    code_pat = re.compile(r"^\d{4}[0-9A-Z]?$", re.IGNORECASE)
    time_pat = re.compile(r"^\d{2}:\d{2}$")

    for p in range(1, max_pages + 1):
        url = f"{BASE}I_list_{p:03d}_{ymd}.html"
        try:
            html = fetch_text(session, url)
        except requests.HTTPError as e:
            resp = getattr(e, "response", None)
            if resp is not None and resp.status_code == 404:
                break
            raise
        except Exception:
            break

        soup = BeautifulSoup(html, "html.parser")
        had_rows = False
        for tr in soup.find_all("tr"):
            tds = [clean(td.get_text(" ", strip=True)) for td in tr.find_all("td")]
            if len(tds) < 4:
                continue
            time_txt, code_txt, company_txt, title_txt = tds[0], tds[1], tds[2], tds[3]
            if not time_pat.match(time_txt):
                continue
            if not code_pat.match(code_txt):
                continue
            if not company_txt or not title_txt:
                continue
            had_rows = True

            if not is_financial_results_title(title_txt):
                continue

            zips = [a for a in tr.find_all("a", href=True) if a["href"].lower().endswith(".zip")]
            if not zips:
                continue

            for a in zips:
                out.append(
                    {
                        "date": day.isoformat(),
                        "time": time_txt,
                        "code": code_txt,
                        "company": company_txt,
                        "title": title_txt,
                        "zip_url": f"{BASE}{a['href']}".replace(f"{BASE}{BASE}", BASE),
                    }
                )
        if not had_rows:
            break

    # dedupe by zip_url
    d = {}
    for row in out:
        d[row["zip_url"]] = row
    return list(d.values())


# ──────────────────────────────────────────
# HTML parsing helpers
# ──────────────────────────────────────────

def make_soup(html: str) -> BeautifulSoup:
    try:
        return BeautifulSoup(html, "lxml")
    except Exception:
        return BeautifulSoup(html, "html.parser")


def decode_html_bytes(b: bytes) -> str:
    for enc in ("utf-8", "cp932", "shift_jis", "euc_jp"):
        try:
            return b.decode(enc)
        except Exception:
            pass
    return b.decode("utf-8", errors="ignore")


def _tag_text(tag: Tag) -> str:
    return normalize_text(tag.get_text(" ", strip=True))


def _is_toc_like(text: str) -> bool:
    t = normalize_text(text)
    if not t:
        return False
    if "前へ" in t and "次へ" in t:
        return True
    if TOC_PAGE_END.search(t):
        return True
    if TOC_LONG_DOTS.search(t) and re.search(r"\d+\s*$", t):
        return True
    return False


def _heading_level(tag: Tag) -> Optional[int]:
    name = (tag.name or "").lower()
    if re.fullmatch(r"h[1-6]", name):
        return int(name[1])

    classes = tag.get("class") or []
    for c in classes:
        m = re.search(r"(?:^|_)(?:smt_head|head)(\d)(?:$|_)", c, re.IGNORECASE)
        if m:
            return int(m.group(1))

    t = _tag_text(tag)
    if not t:
        return None

    if re.match(r"^[0-9０-９一二三四五六七八九十]+\s*[\.．]", t):
        return 2
    if re.match(r"^[（(][0-9０-９一二三四五六七八九十]+[)）]", t):
        return 3

    if len(t) <= 100 and any(p.search(t) for p in PERF_SECTION_PATTERNS + QUAL_TOP_PATTERNS):
        return 3

    return None


def _iter_heading_like_tags(soup: BeautifulSoup) -> Iterable[Tag]:
    skip_names = {"html", "body", "table", "tbody", "thead", "tfoot", "tr", "span", "a", "font"}
    for tag in soup.find_all(True):
        if (tag.name or "").lower() in skip_names:
            continue
        lvl = _heading_level(tag)
        if lvl is not None:
            yield tag
            continue
        cls = " ".join(tag.get("class") or [])
        if cls and re.search(r"(head|title|ttl|section)", cls, re.IGNORECASE):
            t = _tag_text(tag)
            if t and len(t) <= 120:
                yield tag


def _score_heading_candidate(tag: Tag, order_idx: int) -> float:
    t = _tag_text(tag)
    if not t:
        return -1e9
    score = 0.0
    lvl = _heading_level(tag)
    if lvl is not None:
        score += 120 - lvl * 8
    cls = " ".join(tag.get("class") or [])
    if re.search(r"head|title|ttl|section", cls, re.IGNORECASE):
        score += 35
    if tag.name in {"h1", "h2", "h3", "h4", "strong", "b"}:
        score += 10
    if _is_toc_like(t):
        score -= 220
    if len(t) > 120:
        score -= 20
    if re.search(r"経営成績|業績|Results|Operating", t, re.IGNORECASE):
        score += 18
    if re.search(r"見通し|予想|次期|来期|Outlook|Forecast", t, re.IGNORECASE):
        score -= 60
    score += order_idx / 200000.0
    return score


def _find_best_heading(soup: BeautifulSoup, patterns: List[re.Pattern]) -> Optional[Tag]:
    all_tags = soup.find_all(True)
    order = {id(t): i for i, t in enumerate(all_tags)}

    cands = []
    for tag in _iter_heading_like_tags(soup):
        txt = _tag_text(tag)
        if txt and any(p.search(txt) for p in patterns):
            cands.append(tag)

    if not cands:
        return None

    uniq = []
    seen = set()
    for t in cands:
        if id(t) in seen:
            continue
        seen.add(id(t))
        uniq.append(t)

    scored = [(_score_heading_candidate(t, order.get(id(t), 0)), t) for t in uniq]
    scored.sort(key=lambda x: x[0], reverse=True)
    return scored[0][1]


def _normalize_heading_for_compare(s: str) -> str:
    s = normalize_text(s or "")
    s = re.sub(r"[\u2026…\.・]{2,}\s*\d+\s*$", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _find_end_heading(start: Tag) -> Optional[Tag]:
    start_lvl = _heading_level(start) or 3
    start_txt_norm = _normalize_heading_for_compare(_tag_text(start))
    for nxt in start.find_all_next(True):
        if nxt is start:
            continue
        if start in list(nxt.parents):
            continue
        lvl = _heading_level(nxt)
        if lvl is None:
            continue

        nxt_txt = _tag_text(nxt)
        if not nxt_txt:
            continue
        nxt_txt_norm = _normalize_heading_for_compare(nxt_txt)

        if start_txt_norm and nxt_txt_norm == start_txt_norm:
            continue

        if lvl <= start_lvl:
            if any(p.search(nxt_txt_norm) for p in PERF_SECTION_PATTERNS):
                continue
            return nxt
    return None


def _is_noise_line(t: str) -> bool:
    if not t:
        return True
    if _is_toc_like(t):
        return True
    if re.fullmatch(r"[（(]単位[:：]?\s*百万円[)）]", t):
        return True
    if re.fullmatch(r"[0-9,\.\-\+\(\) ]{1,30}", t):
        return True
    if len(t) <= 1:
        return True
    return False


def _collect_text_between(start: Tag, end: Optional[Tag], stop_patterns: Optional[List[re.Pattern]] = None) -> str:
    blocks: List[str] = []
    seen = set()
    start_txt = _tag_text(start)

    for el in start.find_all_next(True):
        if el is end:
            break
        if not isinstance(el, Tag):
            continue
        if start in list(el.parents):
            continue

        if stop_patterns and _heading_level(el) is not None:
            ht = _tag_text(el)
            if ht and ht != start_txt and any(p.search(ht) for p in stop_patterns):
                if not re.search(r"経営成績|業績", ht):
                    break

        if el.name not in ("p", "li", "div", "td"):
            continue

        txt = normalize_text(el.get_text(" ", strip=True))
        if _is_noise_line(txt):
            continue

        if _heading_level(el) is not None and len(txt) < 16:
            continue

        key = txt[:220]
        if key in seen:
            continue
        seen.add(key)
        blocks.append(txt)

    return normalize_text("\n\n".join(blocks))


def _find_best_heading_within(start: Tag, end: Optional[Tag], patterns: List[re.Pattern]) -> Optional[Tag]:
    best = None
    best_score = -1e18
    idx = 0
    for tag in start.find_all_next(True):
        if tag is end:
            break
        if start in list(tag.parents):
            continue
        txt = _tag_text(tag)
        if not txt:
            continue
        if not any(p.search(txt) for p in patterns):
            continue
        if _is_toc_like(txt):
            continue
        lvl = _heading_level(tag)
        if lvl is None and tag.name not in {"p", "div", "td", "strong", "b"}:
            continue
        score = _score_heading_candidate(tag, idx)
        if score > best_score:
            best_score = score
            best = tag
        idx += 1
    return best


def _find_keyword_heading_within(start: Tag, end: Optional[Tag]) -> Optional[Tag]:
    """patterns一致が弱い会社向けの救済"""
    best = None
    best_score = -1e18
    idx = 0
    for tag in start.find_all_next(True):
        if tag is end:
            break
        if start in list(tag.parents):
            continue
        txt = _tag_text(tag)
        if not txt or _is_toc_like(txt):
            continue
        if not re.search(r"経営成績|業績全般|当期の概況|Results\s+of\s+operations|Operating\s+results", txt, re.IGNORECASE):
            continue
        if re.search(r"見通し|予想|次期|来期|Outlook|Forecast", txt, re.IGNORECASE):
            continue
        lvl = _heading_level(tag)
        if lvl is None and tag.name not in {"p", "div", "td", "strong", "b", "h1", "h2", "h3", "h4"}:
            continue
        score = _score_heading_candidate(tag, idx) + 12
        if score > best_score:
            best_score = score
            best = tag
        idx += 1
    return best


# ──────────────────────────────────────────
# Section extraction (DOM + line fallback)
# ──────────────────────────────────────────

def _extract_by_dom(soup: BeautifulSoup) -> Dict[str, str]:
    start = _find_best_heading(soup, PERF_SECTION_PATTERNS)
    if start:
        end = _find_end_heading(start)
        text = _collect_text_between(start, end, stop_patterns=STOP_PATTERNS)
        if text:
            return {"found": "1", "heading": _tag_text(start), "text": text, "method": "dom_perf_direct"}

        sub = _find_keyword_heading_within(start, end)
        if sub:
            sub_end = _find_end_heading(sub)
            text = _collect_text_between(sub, sub_end, stop_patterns=STOP_PATTERNS)
            if text:
                return {"found": "1", "heading": _tag_text(sub), "text": text, "method": "dom_perf_sub_within_perf"}

    top = _find_best_heading(soup, QUAL_TOP_PATTERNS)
    if top:
        top_end = _find_end_heading(top)
        sub = _find_best_heading_within(top, top_end, PERF_SECTION_PATTERNS)
        if not sub:
            sub = _find_keyword_heading_within(top, top_end)
        if sub:
            sub_end = _find_end_heading(sub)
            text = _collect_text_between(sub, sub_end, stop_patterns=STOP_PATTERNS)
            if text:
                return {"found": "1", "heading": _tag_text(sub), "text": text, "method": "dom_qual_sub"}

        text = _collect_text_between(top, top_end, stop_patterns=STOP_PATTERNS)
        if text:
            return {"found": "1", "heading": _tag_text(top), "text": text, "method": "dom_qual_top"}

    return {"found": "", "heading": "", "text": "", "method": ""}


def _extract_by_lines(html: str) -> Dict[str, str]:
    lines = [normalize_text(x) for x in re.split(r"\n+", html)]
    lines = [x for x in lines if x]
    cleaned = []
    for ln in lines:
        ln2 = re.sub(r"<[^>]+>", " ", ln)
        ln2 = normalize_text(ln2)
        if ln2:
            cleaned.append(ln2)
    lines = cleaned

    start_idx = -1
    start_heading = ""
    for i, ln in enumerate(lines):
        if _is_toc_like(ln):
            continue
        if any(p.search(ln) for p in PERF_SECTION_PATTERNS):
            if re.search(r"見通し|予想|次期|来期", ln):
                continue
            start_idx = i
            start_heading = ln
            break

    if start_idx < 0:
        for i, ln in enumerate(lines):
            if _is_toc_like(ln):
                continue
            if any(p.search(ln) for p in QUAL_TOP_PATTERNS):
                start_idx = i
                start_heading = ln
                break

    if start_idx < 0:
        for ln in lines:
            if re.search(r"当第[0-9０-９一二三四五六七八九十]+四半期.*累計期間", ln):
                return {"found": "1", "heading": "", "text": ln, "method": "line_fallback_last"}
        return {"found": "", "heading": "", "text": "", "method": ""}

    buf = []
    for j in range(start_idx + 1, len(lines)):
        ln = lines[j]
        if _is_toc_like(ln):
            continue
        if any(p.search(ln) for p in STOP_PATTERNS):
            if ln != start_heading and not re.search(r"経営成績|業績", ln):
                break
        if _is_noise_line(ln):
            continue
        buf.append(ln)

    text = normalize_text("\n\n".join(buf))
    if text:
        return {"found": "1", "heading": start_heading, "text": text, "method": "line_fallback"}
    return {"found": "", "heading": "", "text": "", "method": ""}


def extract_section_text_from_html(html_bytes: bytes) -> Dict[str, str]:
    html = decode_html_bytes(html_bytes)
    soup = make_soup(html)

    dom = _extract_by_dom(soup)
    if dom.get("found"):
        return dom

    line = _extract_by_lines(html)
    if line.get("found"):
        return line

    return {"found": "", "heading": "", "text": "", "method": ""}


def _choose_html_candidates(zf: zipfile.ZipFile, allow_summary_fallback: bool = False):
    infos = zf.infolist()

    def is_html(name: str) -> bool:
        low = name.lower()
        return low.endswith(".htm") or low.endswith(".html") or low.endswith(".xhtml")

    html_infos = [i for i in infos if is_html(i.filename)]
    if not html_infos:
        return []

    pri = []
    for i in html_infos:
        low = i.filename.lower()
        score = 0
        if re.search(r"qualitative\.(htm|html|xhtml)$", low):
            score += 1000
        if "qualitative" in low:
            score += 400
        if "/xbrldata/attachment/" in low.replace("\\", "/").lower():
            score += 120
        if re.search(r"(teisei|teiseijouhou|management|overview|result)", low):
            score += 60
        if re.search(r"(summary|s100|ixbrl)", low):
            score += 20 if allow_summary_fallback else -100
        score += min(i.file_size, 500000) / 100000.0
        pri.append((score, i))

    pri.sort(key=lambda x: x[0], reverse=True)
    return [x[1] for x in pri]


def extract_mgmt_overview_from_zip(
    zip_bytes: bytes,
    allow_summary_fallback: bool = False,
) -> Dict[str, str]:
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            cands = _choose_html_candidates(zf, allow_summary_fallback=allow_summary_fallback)
            if not cands:
                return {"found": "", "heading": "", "text": "", "method": "", "source_html": "", "note": "no_html_in_zip"}

            has_qual = any("qualitative" in i.filename.lower() for i in cands)

            for info in cands:
                low = info.filename.lower()
                if (not allow_summary_fallback) and ("summary" in low or "s100" in low):
                    continue
                try:
                    b = zf.read(info)
                except Exception:
                    continue
                res = extract_section_text_from_html(b)
                if res.get("found"):
                    return {
                        "found": res.get("found", ""),
                        "heading": res.get("heading", ""),
                        "text": res.get("text", ""),
                        "method": res.get("method", ""),
                        "source_html": info.filename,
                        "note": "",
                    }

            return {
                "found": "",
                "heading": "",
                "text": "",
                "method": "",
                "source_html": cands[0].filename if cands else "",
                "note": "qualitative_attachment_not_found_or_section_missing" if not has_qual else "section_not_found_in_candidate_html",
            }

    except Exception as e:
        return {"found": "", "heading": "", "text": "", "method": "", "source_html": "", "note": f"zip_error:{type(e).__name__}"}


# ──────────────────────────────────────────
# Run helpers
# ──────────────────────────────────────────

def jst_today() -> dt.date:
    return (dt.datetime.utcnow() + dt.timedelta(hours=9)).date()


def iter_dates(start: dt.date, end: dt.date, descending: bool = False):
    if start > end:
        start, end = end, start
    days = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
    if descending:
        days.reverse()
    for d in days:
        yield d


def run_range(
    start: dt.date,
    end: dt.date,
    sleep_sec: float = 0.8,
    max_pages: int = 120,
    descending_days: bool = False,
    verbose: bool = True,
    allow_summary_fallback: bool = False,
    excluded_tickers: Optional[frozenset] = None,
) -> pd.DataFrame:
    session = requests.Session()
    session.headers.update({"User-Agent": UA})

    all_items: List[dict] = []
    for day in iter_dates(start, end, descending=descending_days):
        items = iter_daily_xbrl_zip_links(session, day=day, max_pages=max_pages)
        if verbose:
            print(f"[{day.isoformat()}] target zip links: {len(items)}")
        all_items.extend(items)

    dedup = {}
    for x in all_items:
        dedup[x["zip_url"]] = x
    items = list(dedup.values())

    # JPX filter: exclude ETF・ETN / REITs / foreign stocks / etc.
    if excluded_tickers:
        before = len(items)
        items = [it for it in items if _normalize_ticker_str(it["code"]) not in excluded_tickers]
        if verbose:
            print(f"[JPX filter] {before} → {len(items)} items (excluded {before - len(items)})")

    rows = []
    total = len(items)
    for i, it in enumerate(items, 1):
        try:
            zb = fetch_bytes(session, it["zip_url"], timeout=60)
            sec = extract_mgmt_overview_from_zip(zb, allow_summary_fallback=allow_summary_fallback)
            rows.append({
                "date": it["date"],
                "time": it["time"],
                "code": it["code"],
                "company": it["company"],
                "title": it["title"],
                "zip_url": it["zip_url"],
                "mgmt_overview_found": sec.get("found", ""),
                "mgmt_overview_heading": sec.get("heading", ""),
                "mgmt_overview_text": sec.get("text", ""),
                "source_html": sec.get("source_html", ""),
                "extract_method": sec.get("method", ""),
                "note": sec.get("note", ""),
                "error": "",
            })
        except Exception as e:
            rows.append({
                "date": it.get("date", ""),
                "time": it.get("time", ""),
                "code": it.get("code", ""),
                "company": it.get("company", ""),
                "title": it.get("title", ""),
                "zip_url": it.get("zip_url", ""),
                "mgmt_overview_found": "",
                "mgmt_overview_heading": "",
                "mgmt_overview_text": "",
                "source_html": "",
                "extract_method": "",
                "note": "",
                "error": repr(e),
            })
        if verbose and (i % 20 == 0 or i == total):
            print(f"  processed {i}/{total}")
        time.sleep(max(0.0, sleep_sec) + random.random() * 0.4)

    df = pd.DataFrame(rows).fillna("")
    if not df.empty:
        df = df.sort_values(["date", "time", "code"]).reset_index(drop=True)
    return df


def run_local_zip_files(zip_paths: List[str], allow_summary_fallback: bool = False) -> pd.DataFrame:
    rows: List[dict] = []
    for p in zip_paths:
        pth = Path(p)
        try:
            zb = pth.read_bytes()
            sec = extract_mgmt_overview_from_zip(zb, allow_summary_fallback=allow_summary_fallback)
            rows.append({
                "zip_path": str(pth),
                "mgmt_overview_found": sec.get("found", ""),
                "mgmt_overview_heading": sec.get("heading", ""),
                "mgmt_overview_text": sec.get("text", ""),
                "source_html": sec.get("source_html", ""),
                "extract_method": sec.get("method", ""),
                "note": sec.get("note", ""),
                "error": "",
            })
        except Exception as e:
            rows.append({
                "zip_path": str(pth),
                "mgmt_overview_found": "",
                "mgmt_overview_heading": "",
                "mgmt_overview_text": "",
                "source_html": "",
                "extract_method": "",
                "note": "",
                "error": repr(e),
            })
    return pd.DataFrame(rows).fillna("")


# ──────────────────────────────────────────
# CSV accumulation helpers
# ──────────────────────────────────────────

def load_csv_bytes(csv_bytes: bytes) -> pd.DataFrame:
    """BOM-aware CSV loader from raw bytes."""
    for enc in ("utf-8-sig", "utf-8", "cp932"):
        try:
            return pd.read_csv(io.BytesIO(csv_bytes), encoding=enc, dtype=str).fillna("")
        except Exception:
            continue
    return pd.DataFrame()


def merge_accumulate(existing: pd.DataFrame, new: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Append new rows not already in existing (dedup by zip_url).

    Returns (merged_df, n_added).
    """
    if existing.empty:
        return new.copy(), len(new)
    if new.empty:
        return existing.copy(), 0

    existing_urls = set(existing["zip_url"].astype(str))
    df_add = new[~new["zip_url"].astype(str).isin(existing_urls)].copy()

    # Align columns (keep all columns from both; fill missing with "")
    all_cols = list(existing.columns)
    for c in new.columns:
        if c not in all_cols:
            all_cols.append(c)
    merged = pd.concat([existing.reindex(columns=all_cols, fill_value=""),
                        df_add.reindex(columns=all_cols, fill_value="")],
                       ignore_index=True)
    merged = merged.sort_values(["date", "time", "code"]).reset_index(drop=True)
    return merged, len(df_add)


# ──────────────────────────────────────────
# Argument parsing / date resolution
# ──────────────────────────────────────────

def _normalize_date_args(args, existing_df: Optional[pd.DataFrame] = None) -> tuple[dt.date, dt.date]:
    # --since-last: derive start from the latest date already in the CSV
    if getattr(args, "since_last", False) and existing_df is not None and not existing_df.empty:
        if "date" in existing_df.columns:
            try:
                max_date = pd.to_datetime(existing_df["date"]).max().date()
                s = max_date + dt.timedelta(days=1)
                e = jst_today()
                if s > e:
                    return s, s  # caller will detect "nothing to do"
                return s, e
            except Exception:
                pass  # fall through to normal logic

    if args.start_date or args.end_date:
        if args.start_date and args.end_date:
            s = dt.date.fromisoformat(args.start_date)
            e = dt.date.fromisoformat(args.end_date)
        elif args.start_date:
            s = dt.date.fromisoformat(args.start_date)
            e = s
        else:
            e = dt.date.fromisoformat(args.end_date)
            s = e
        return (s, e) if s <= e else (e, s)

    if args.date:
        d = dt.date.fromisoformat(args.date)
        return d, d

    e = jst_today()
    n = max(1, int(args.days))
    s = e - dt.timedelta(days=n - 1)
    return s, e


# ──────────────────────────────────────────
# Main
# ──────────────────────────────────────────

def main(argv=None):
    ap = argparse.ArgumentParser(
        description="TDNet決算短信から「経営成績等の概況」を抽出してCSVに蓄積する",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用例:
  # 直近7日分を取得してGitHubに自動push（累積）
  python tdnet_mgmt_overview_scrape.py --days 7 \\
      --gh-push --gh-token $GH_TOKEN --gh-owner yukizi1113 --gh-repo TDNet_mgmt_overview

  # 前回取得以降を自動判定して追記
  python tdnet_mgmt_overview_scrape.py --since-last \\
      --gh-push --gh-token $GH_TOKEN --gh-owner yukizi1113 --gh-repo TDNet_mgmt_overview

  # 特定期間を指定
  python tdnet_mgmt_overview_scrape.py \\
      --start-date 2026-01-19 --end-date 2026-02-17 \\
      --out my_output.csv --no-accumulate

  # ローカルZIPで検証
  python tdnet_mgmt_overview_scrape.py --local-zip-glob "/data/*.zip" --out result.csv
""",
    )

    # Date range
    ap.add_argument("--date", type=str, default="", help="単日指定 YYYY-MM-DD")
    ap.add_argument("--start-date", type=str, default="", help="期間開始 YYYY-MM-DD")
    ap.add_argument("--end-date", type=str, default="", help="期間終了 YYYY-MM-DD")
    ap.add_argument("--days", type=int, default=31, help="date/start/end未指定時の遡及日数（default: 31）")
    ap.add_argument("--since-last", action="store_true",
                    help="既存CSVの最新日翌日から今日まで自動取得（--accumulateと組み合わせて使う）")

    # Output
    ap.add_argument("--out", type=str, default="",
                    help="出力CSVパス（--accumulate時デフォルト: tdnet_mgmt_overview.csv）")

    # Accumulation
    ap.add_argument("--accumulate", default=True, action="store_true",
                    help="既存CSVに追記（zip_urlで重複排除）【default: ON】")
    ap.add_argument("--no-accumulate", dest="accumulate", action="store_false",
                    help="追記せず新規CSVとして保存")

    # GitHub push
    ap.add_argument("--gh-push", action="store_true",
                    help="実行後にGitHub Contents APIでCSVを自動コミット&プッシュ")
    ap.add_argument("--gh-token", type=str, default=os.environ.get("GH_TOKEN", ""),
                    help="GitHub Personal Access Token（環境変数 GH_TOKEN でも可）")
    ap.add_argument("--gh-owner", type=str, default="",
                    help="GitHubオーナー名（例: yukizi1113）")
    ap.add_argument("--gh-repo", type=str, default="",
                    help="GitHubリポジトリ名（例: TDNet_mgmt_overview）")
    ap.add_argument("--gh-branch", type=str, default="main", help="GitHubブランチ（default: main）")
    ap.add_argument("--gh-csv-path", type=str, default="tdnet_mgmt_overview.csv",
                    help="GitHub上のCSVファイルパス（default: tdnet_mgmt_overview.csv）")

    # Scraping behavior
    ap.add_argument("--sleep", type=float, default=0.8, help="リクエスト間隔（秒）")
    ap.add_argument("--max-pages", type=int, default=120, help="1日あたりの最大ページ数")
    ap.add_argument("--desc", action="store_true", help="新しい日→古い日の順で取得")
    ap.add_argument("--allow-summary-fallback", action="store_true",
                    help="qualitative不在時にsummary系HTMLも抽出対象化")
    ap.add_argument("--quiet", action="store_true", help="進捗メッセージを抑制")

    # JPX ticker filter
    ap.add_argument("--jpx-filter", default=True, action="store_true",
                    help="JPX上場銘柄リストを参照してETF・REIT・外国株等を除外【default: ON】")
    ap.add_argument("--no-jpx-filter", dest="jpx_filter", action="store_false",
                    help="JPXフィルターを無効化（全銘柄を対象にする）")
    ap.add_argument("--jpx-url", type=str, default=JPX_LISTED_URL,
                    help="JPX上場銘柄リストのURL（通常変更不要）")

    # Local ZIP mode
    ap.add_argument("--local-zip-glob", type=str, default="",
                    help="ローカルZIPをglob指定して検証（TDNetアクセス不要）")

    args, _unknown = ap.parse_known_args(argv)

    # ── Local ZIP mode (unchanged from v6) ──
    if args.local_zip_glob:
        paths = [str(p) for p in Path(".").glob(args.local_zip_glob)]
        if not paths:
            import glob
            paths = glob.glob(args.local_zip_glob)
        df = run_local_zip_files(paths, allow_summary_fallback=args.allow_summary_fallback)
        out = args.out or "tdnet_local_zip_extract.csv"
        df.to_csv(out, index=False, encoding="utf-8-sig")
        print(f"saved: {out} (rows={len(df)})")
        return df

    # ── Determine accumulation output path ──
    gh_enabled = bool(args.gh_push and args.gh_token and args.gh_owner and args.gh_repo)
    accum_out = args.out or ("tdnet_mgmt_overview.csv" if args.accumulate else "")

    # ── Step 1: Load existing CSV ──
    existing_df: pd.DataFrame = pd.DataFrame()
    if args.accumulate:
        if gh_enabled:
            # Pull from GitHub first (source of truth)
            csv_bytes = gh_download_csv(
                args.gh_token, args.gh_owner, args.gh_repo,
                args.gh_csv_path, args.gh_branch,
            )
            if csv_bytes:
                existing_df = load_csv_bytes(csv_bytes)
                if not args.quiet:
                    print(f"[GitHub] pulled existing CSV: {len(existing_df)} rows")
        if existing_df.empty and accum_out and Path(accum_out).exists():
            # Fall back to local file
            try:
                existing_df = pd.read_csv(accum_out, encoding="utf-8-sig", dtype=str).fillna("")
                if not args.quiet:
                    print(f"[local] loaded existing CSV: {len(existing_df)} rows")
            except Exception as e:
                print(f"[warn] could not load existing CSV ({e}); starting fresh", file=sys.stderr)

    # ── Step 2: Determine date range ──
    start, end = _normalize_date_args(args, existing_df if args.accumulate else None)

    if args.since_last and start > jst_today():
        if not args.quiet:
            print(f"[since-last] already up to date. Nothing to fetch.")
        return existing_df

    if not args.quiet:
        print(f"Scraping {start.isoformat()} to {end.isoformat()} ...")

    # ── Step 2.5: Build JPX exclusion set ──
    excluded_tickers: Optional[frozenset] = None
    if args.jpx_filter:
        excluded_tickers = build_excluded_tickers(
            url=args.jpx_url,
            verbose=not args.quiet,
        )

    # ── Step 3: Scrape new data ──
    df_new = run_range(
        start=start,
        end=end,
        sleep_sec=args.sleep,
        max_pages=args.max_pages,
        descending_days=args.desc,
        verbose=not args.quiet,
        allow_summary_fallback=args.allow_summary_fallback,
        excluded_tickers=excluded_tickers,
    )

    # ── Step 4: Merge ──
    if args.accumulate and not existing_df.empty:
        df, n_added = merge_accumulate(existing_df, df_new)
        if not args.quiet:
            print(f"[accumulate] +{n_added} new rows (total={len(df)})")
    else:
        df = df_new
        n_added = len(df_new)

    # ── Step 5: Save locally ──
    if not accum_out:
        # no-accumulate かつ --out 未指定 → 日付付きファイル名
        accum_out = (
            f"tdnet_mgmt_overview_{start.isoformat()}.csv"
            if start == end
            else f"tdnet_mgmt_overview_{start.isoformat()}_to_{end.isoformat()}.csv"
        )
    df.to_csv(accum_out, index=False, encoding="utf-8-sig")
    if not args.quiet:
        print(f"saved: {accum_out} (rows={len(df)})")

    # ── Step 6: Push to GitHub ──
    if gh_enabled:
        content = Path(accum_out).read_bytes()
        commit_msg = (
            f"Update {args.gh_csv_path}: {start.isoformat()} to {end.isoformat()} "
            f"(+{n_added} new rows, total={len(df)})"
        )
        try:
            gh_push_csv(
                args.gh_token, args.gh_owner, args.gh_repo,
                args.gh_csv_path, content, args.gh_branch, commit_msg,
            )
            if not args.quiet:
                print(f"[GitHub] pushed: {args.gh_csv_path} (commit: \"{commit_msg}\")")
        except Exception as e:
            print(f"[GitHub] push failed: {e}", file=sys.stderr)

    return df


if __name__ == "__main__":
    if "ipykernel" in sys.modules:
        print(
            "Detected Jupyter/Colab.\n"
            "Examples:\n"
            "  # 直近7日を取得してGitHubに蓄積\n"
            "  df = main(['--days','7','--gh-push','--gh-token','<TOKEN>',\n"
            "             '--gh-owner','yukizi1113','--gh-repo','TDNet_mgmt_overview'])\n\n"
            "  # 前回以降を自動判定して追記\n"
            "  df = main(['--since-last','--gh-push','--gh-token','<TOKEN>',\n"
            "             '--gh-owner','yukizi1113','--gh-repo','TDNet_mgmt_overview'])\n\n"
            "  # 特定期間を指定（蓄積なし）\n"
            "  df = main(['--start-date','2026-01-19','--end-date','2026-02-17',\n"
            "             '--no-accumulate','--out','tdnet_20260119_20260217.csv'])\n"
        )
    else:
        main()
