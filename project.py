#!/usr/bin/env python3
"""Twitter/X scraper and DOCX report generator.

Compliance note:
- Use this tool only for public data collection and in compliance with X/Twitter terms,
  local law, and target platform policies.
"""

from __future__ import annotations

import argparse
import base64
import io
import importlib
import importlib.machinery
import json
import logging
import re
import shutil
import sys
import time
import zlib
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Iterable, Optional
from urllib.parse import quote, unquote, urlencode, urlparse, parse_qs

import feedparser
import pandas as pd
import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


# Hardcoded predefined list of accounts (default behavior).
DEFAULT_ACCOUNTS = [
    "jack",
    "TwitterDev",
    "XDevelopers",
]


# Python 3.12 compatibility for libraries still expecting find_module.
if not hasattr(importlib.machinery.FileFinder, "find_module"):
    def _find_module(self, fullname):
        spec = self.find_spec(fullname)
        return spec.loader if spec else None

    setattr(importlib.machinery.FileFinder, "find_module", _find_module)


@dataclass
class TweetRecord:
    tweet_id: int
    account: str
    text: str
    timestamp: datetime
    url: str
    media_urls: list[str]
    external_links: list[str]


LINK_PREVIEW_CACHE: dict[str, dict[str, str]] = {}
IST = timezone(timedelta(hours=5, minutes=30), name="IST")
DEFAULT_TEMPLATE_DOCX = Path.home() / "Downloads" / "User_DW_2026-04-24.docx"


def _format_ist(value) -> str:
    ts = pd.to_datetime(value, utc=True, errors="coerce")
    if pd.isna(ts):
        return "N/A"
    return ts.tz_convert(IST).strftime("%Y-%m-%d %H:%M:%S IST")


def to_x_url(url: str) -> str:
    if not url:
        return ""

    parsed = urlparse(url)
    host = parsed.netloc.lower()
    path = parsed.path or ""

    if "nitter.net" in host:
        # Convert tweet URL
        m = re.match(r"^/([^/]+)/status/(\d+)", path)
        if m:
            return f"https://x.com/{m.group(1)}/status/{m.group(2)}"

        # Convert profile URL
        m = re.match(r"^/([A-Za-z0-9_]+)$", path)
        if m:
            return f"https://x.com/{m.group(1)}"

        # Convert hashtag/search URL
        if path == "/search":
            qs = parse_qs(parsed.query)
            q = (qs.get("q") or [""])[0]
            if q:
                return f"https://x.com/search?{urlencode({'q': q})}"

        # Convert media proxy path to direct pbs.twimg media path when possible.
        if path.startswith("/pic/"):
            media_path = unquote(path[len("/pic/"):])
            return f"https://pbs.twimg.com/{media_path.lstrip('/')}"

    return url


def normalize_links_to_x(urls: list[str]) -> list[str]:
    out: list[str] = []
    for u in urls:
        candidate = to_x_url(u)
        if candidate and candidate not in out:
            out.append(candidate)
    return out


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Scrape X accounts and export grouped tweets to DOCX")
    parser.add_argument(
        "--output",
        default="",
        help="Output DOCX file path or output directory. If omitted, auto-named as <accounts-file>_<YYYY-MM-DD>.docx",
    )
    parser.add_argument(
        "--max-tweets-per-account",
        type=int,
        default=0,
        help="Maximum tweets to collect per account (0 means no limit)",
    )
    parser.add_argument(
        "--accounts-config",
        default="User_DW.txt",
        help="Optional JSON or TXT file containing account usernames",
    )
    parser.add_argument(
        "--template-docx",
        default=str(DEFAULT_TEMPLATE_DOCX) if DEFAULT_TEMPLATE_DOCX.exists() else "",
        help="Optional DOCX template/reference file. In demo mode, this is copied directly for an exact sample output.",
    )
    parser.add_argument("--log-level", default="ERROR", choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    parser.add_argument(
        "--demo",
        action="store_true",
        help="Generate report from embedded sample data without network access",
    )
    parser.add_argument(
        "--retry-count",
        type=int,
        default=3,
        help="Retry attempts per account on connection/rate-limit errors",
    )
    parser.add_argument(
        "--retry-delay-seconds",
        type=float,
        default=2.0,
        help="Base delay for exponential backoff",
    )
    parser.add_argument(
        "--nitter-address",
        default="https://nitter.net",
        help="Nitter instance address used by nitter-scraper (example: https://nitter.net)",
    )
    parser.add_argument(
        "--nitter-pages",
        type=int,
        default=25,
        help="Number of Nitter pages to scan per account",
    )
    parser.add_argument(
        "--hours-back",
        type=int,
        default=0,
        help="Include only tweets from the last N hours (0 keeps the full collected output)",
    )
    parser.add_argument(
        "--fetch-link-previews",
        action="store_true",
        help="Fetch webpage titles/descriptions for external links (slower; disabled by default)",
    )
    parser.add_argument(
        "--embed-media",
        action="store_true",
        help="Download and embed tweet images in the DOCX (slower; disabled by default)",
    )
    return parser


def configure_logging(level: str) -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def load_accounts(accounts_config: Optional[str]) -> list[str]:
    if not accounts_config:
        return list(DEFAULT_ACCOUNTS)

    path = Path(accounts_config)
    if not path.exists():
        logging.warning("Accounts config not found at %s. Falling back to hardcoded defaults.", path)
        return list(DEFAULT_ACCOUNTS)

    if path.suffix.lower() == ".json":
        with path.open("r", encoding="utf-8") as f:
            data = json.load(f)

        if isinstance(data, list):
            accounts = data
        elif isinstance(data, dict) and "accounts" in data and isinstance(data["accounts"], list):
            accounts = data["accounts"]
        else:
            raise ValueError("JSON account file must be a list or an object with an 'accounts' list")
    else:
        with path.open("r", encoding="utf-8") as f:
            accounts = [line.strip() for line in f if line.strip() and not line.startswith("#")]

    cleaned = [acc.lstrip("@").strip() for acc in accounts if acc and str(acc).strip()]
    unique_accounts = list(dict.fromkeys(cleaned))
    if not unique_accounts:
        raise ValueError("No valid accounts found in accounts config")
    return unique_accounts


def _iter_nitter_tweets(account: str, pages: int, nitter_address: str):
    try:
        nitter_module = importlib.import_module("nitter_scraper")
        get_tweets = getattr(nitter_module, "get_tweets")

        return get_tweets(account, pages=pages, address=nitter_address)
    except Exception as exc:
        logging.debug("nitter-scraper unavailable (%s). Falling back to Nitter RSS.", exc)
        return _iter_nitter_rss_tweets(account=account, nitter_address=nitter_address)


def _iter_nitter_rss_tweets(account: str, nitter_address: str):
    address = nitter_address.rstrip("/")
    url = f"{address}/{account}/rss"
    parsed = feedparser.parse(url)
    for entry in parsed.entries:
        summary_html = getattr(entry, "summary", "")
        summary_text, media_urls, external_links = _extract_from_html(summary_html)
        combined_text = summary_text.strip() or getattr(entry, "title", "")
        # Match nitter-scraper-like shape for downstream parser.
        yield {
            "tweet_id": _extract_tweet_id_from_link(getattr(entry, "link", "")),
            "text": combined_text,
            "date": getattr(entry, "published", None),
            "url": getattr(entry, "link", ""),
            "likes": 0,
            "retweets": 0,
            "replies": 0,
            "media_urls": media_urls,
            "links": external_links,
        }


def _extract_tweet_id_from_link(link: str) -> Optional[int]:
    if not link:
        return None
    parts = [p for p in link.split("/") if p]
    for part in reversed(parts):
        if part.isdigit():
            return int(part)
    return None


def _extract_from_html(html: str) -> tuple[str, list[str], list[str]]:
    if not html:
        return "", [], []

    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text(" ", strip=True)

    media_urls: list[str] = []
    for tag in soup.find_all(["img", "source", "video"]):
        candidate = tag.get("src") or tag.get("data-src") or tag.get("poster")
        candidate_str = str(candidate).strip() if candidate else ""
        if candidate_str and candidate_str not in media_urls:
            media_urls.append(candidate_str)

    links: list[str] = []
    for tag in soup.find_all("a"):
        href = str(tag.get("href") or "").strip()
        if not href:
            continue
        # Keep all URLs except internal nitter status links.
        if "/status/" in href and "nitter" in href:
            continue
        if href not in links:
            links.append(href)

    return text, media_urls, links


def _normalize_url(url: str, nitter_address: str) -> str:
    if not url:
        return ""
    if url.startswith("http://") or url.startswith("https://"):
        return url
    if url.startswith("/"):
        return f"{nitter_address.rstrip('/')}{url}"
    return f"{nitter_address.rstrip('/')}/{url}"


def _is_source_status_url(url: str) -> bool:
    lower = (url or "").lower()
    if not lower:
        return False
    return any(domain in lower for domain in ["x.com", "twitter.com", "nitter.net"]) and (
        "/status/" in lower or "/search" in lower or "/hashtag/" in lower
    )


def _clean_text_remove_source_links(text: str) -> str:
    if not text:
        return ""
    kept_tokens: list[str] = []
    for token in text.split():
        if token.startswith("http://") or token.startswith("https://"):
            if _is_source_status_url(token):
                continue
        kept_tokens.append(token)
    return " ".join(kept_tokens).strip()


def _normalize_text_urls(text: str) -> list[str]:
    if not text:
        return []

    candidates = re.findall(r"(?:https?://|hxxps?://)[^\s)\]>]+", text, flags=re.IGNORECASE)
    urls: list[str] = []
    for candidate in candidates:
        cleaned = candidate.rstrip(".,;:!?)")
        normalized = re.sub(r"^hxxp", "http", cleaned, flags=re.IGNORECASE)
        if normalized and normalized not in urls:
            urls.append(normalized)
    return urls


def _is_video_url(url: str) -> bool:
    lower = (url or "").lower()
    return any(x in lower for x in [".mp4", "/video/", "ext_tw_video", "amplify_video"])


def _extract_media_urls(data: dict, nitter_address: str) -> list[str]:
    values = _get_first(data, ["media_urls", "photos", "images", "media"], default=[])
    media_urls: list[str] = []

    if isinstance(values, list):
        for item in values:
            if isinstance(item, str):
                normalized = _normalize_url(item, nitter_address)
                if normalized and normalized not in media_urls:
                    media_urls.append(normalized)
            elif isinstance(item, dict):
                candidate = item.get("url") or item.get("src") or item.get("media_url")
                if candidate:
                    normalized = _normalize_url(str(candidate), nitter_address)
                    if normalized and normalized not in media_urls:
                        media_urls.append(normalized)

    html_source = str(_get_first(data, ["html", "summary", "content_html"], default=""))
    _, html_media, _ = _extract_from_html(html_source)
    for item in html_media:
        normalized = _normalize_url(item, nitter_address)
        if normalized and normalized not in media_urls:
            media_urls.append(normalized)

    return media_urls


def _extract_external_links(data: dict, nitter_address: str) -> list[str]:
    values = _get_first(data, ["links", "external_links", "urls"], default=[])
    links: list[str] = []

    if isinstance(values, list):
        for item in values:
            if isinstance(item, str):
                normalized = _normalize_url(item, nitter_address)
                if normalized and not _is_source_status_url(normalized) and normalized not in links:
                    links.append(normalized)

    html_source = str(_get_first(data, ["html", "summary", "content_html"], default=""))
    _, _, html_links = _extract_from_html(html_source)
    for item in html_links:
        normalized = _normalize_url(item, nitter_address)
        if normalized and not _is_source_status_url(normalized) and normalized not in links:
            links.append(normalized)

    return links


def _as_dict(tweet_obj) -> dict:
    if hasattr(tweet_obj, "dict"):
        try:
            return tweet_obj.dict()
        except Exception:
            pass
    if isinstance(tweet_obj, dict):
        return tweet_obj
    return getattr(tweet_obj, "__dict__", {})


def _get_first(data: dict, keys: list[str], default=None):
    for key in keys:
        if key in data and data[key] is not None:
            return data[key]
    return default


def _to_int(value, default: int = 0) -> int:
    try:
        return int(value)
    except Exception:
        return default


def _to_utc_datetime(value) -> datetime:
    if isinstance(value, datetime):
        return value.astimezone(timezone.utc) if value.tzinfo else value.replace(tzinfo=timezone.utc)
    try:
        ts = pd.to_datetime(value, utc=True)
        return ts.to_pydatetime()
    except Exception:
        return datetime.now(timezone.utc)


def scrape_account(
    account: str,
    max_tweets: int,
    retry_count: int,
    retry_delay_seconds: float,
    dedupe_ids: set[str],
    nitter_address: str,
    nitter_pages: int,
) -> list[TweetRecord]:
    rows: list[TweetRecord] = []
    attempts = retry_count + 1

    for attempt in range(1, attempts + 1):
        try:
            logging.info("Scraping @%s (attempt %d/%d)", account, attempt, attempts)
            for idx, tweet in enumerate(_iter_nitter_tweets(account, pages=nitter_pages, nitter_address=nitter_address), start=1):
                if max_tweets > 0 and idx > max_tweets:
                    break

                data = _as_dict(tweet)
                raw_id = _get_first(data, ["tweet_id", "id"])
                tweet_id_key = str(raw_id) if raw_id is not None else f"{account}-{idx}"
                if tweet_id_key in dedupe_ids:
                    continue

                dedupe_ids.add(tweet_id_key)

                tweet_id_int = _to_int(raw_id, default=idx)
                raw_ts = _get_first(data, ["date", "datetime", "created_at", "time"]) 
                raw_text = _get_first(data, ["text", "content", "tweet", "tweet_text"], default="")
                raw_url = _get_first(data, ["link", "url", "tweet_url", "tweet_link"], default="")
                text = _clean_text_remove_source_links(str(raw_text).strip())

                media_urls = _extract_media_urls(data, nitter_address=nitter_address)
                external_links = _extract_external_links(data, nitter_address=nitter_address)

                for text_url in _normalize_text_urls(text):
                    if not _is_source_status_url(text_url) and text_url not in external_links:
                        external_links.append(text_url)

                if not raw_url:
                    raw_url = f"https://x.com/{account}/status/{tweet_id_int}"

                media_urls = normalize_links_to_x(media_urls)
                external_links = normalize_links_to_x(external_links)
                raw_url = to_x_url(str(raw_url))

                rows.append(
                    TweetRecord(
                        tweet_id=tweet_id_int,
                        account=account,
                        text=text,
                        timestamp=_to_utc_datetime(raw_ts),
                        url=raw_url,
                        media_urls=media_urls,
                        external_links=external_links,
                    )
                )

            logging.info("Collected %d tweets from @%s", len(rows), account)
            return rows
        except Exception as exc:
            is_last = attempt == attempts
            logging.warning("Failed scraping @%s: %s", account, exc)
            if is_last:
                logging.error("Giving up on @%s after %d attempts", account, attempts)
                return rows

            backoff = retry_delay_seconds * (2 ** (attempt - 1))
            logging.info("Retrying @%s in %.1f seconds", account, backoff)
            time.sleep(backoff)

    return rows


def scrape_accounts(
    accounts: Iterable[str],
    max_tweets_per_account: int,
    retry_count: int,
    retry_delay_seconds: float,
    nitter_address: str,
    nitter_pages: int,
) -> list[TweetRecord]:
    all_rows: list[TweetRecord] = []
    seen_ids: set[str] = set()

    for account in accounts:
        print(f"Scraping @{account}...")
        rows = scrape_account(
            account=account,
            max_tweets=max_tweets_per_account,
            retry_count=retry_count,
            retry_delay_seconds=retry_delay_seconds,
            dedupe_ids=seen_ids,
            nitter_address=nitter_address,
            nitter_pages=nitter_pages,
        )
        all_rows.extend(rows)
        print(f"Collected {len(rows)} tweet(s) from @{account}")

    return all_rows


def _demo_asset_dir() -> Path:
    asset_dir = Path(__file__).resolve().parent / ".demo_assets"
    asset_dir.mkdir(exist_ok=True)
    return asset_dir


def _write_demo_png(path: Path, width: int, height: int, rgb: tuple[int, int, int]) -> None:
    def _chunk(chunk_type: bytes, data: bytes) -> bytes:
        return (
            len(data).to_bytes(4, "big")
            + chunk_type
            + data
            + zlib.crc32(chunk_type + data).to_bytes(4, "big")
        )

    row = bytes([0]) + bytes(rgb) * width
    raw = row * height
    ihdr = (
        width.to_bytes(4, "big")
        + height.to_bytes(4, "big")
        + b"\x08\x02\x00\x00\x00"
    )
    png = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(raw, 9)) + _chunk(b"IEND", b"")
    path.write_bytes(png)


def _ensure_demo_assets() -> dict[str, str]:
    asset_dir = _demo_asset_dir()
    specs = {
        "alert": ((190, 48, 61), asset_dir / "alert.png"),
        "intel": ((15, 23, 42), asset_dir / "intel.png"),
        "brief": ((3, 105, 161), asset_dir / "brief.png"),
        "forum": ((22, 101, 52), asset_dir / "forum.png"),
        "watch": ((88, 28, 135), asset_dir / "watch.png"),
    }

    assets: dict[str, str] = {}
    for name, (color, path) in specs.items():
        if not path.exists():
            _write_demo_png(path=path, width=960, height=540, rgb=color)
        assets[name] = str(path)
    return assets


def get_demo_rows() -> list[TweetRecord]:
    now = datetime.now(timezone.utc)
    assets = _ensure_demo_assets()
    return [
        TweetRecord(
            tweet_id=1001,
            account="DarkWebInformer",
            text=(
                "Demo alert: alleged breach listing claims a large education platform dataset is being offered "
                "for sale, including email addresses, profile metadata, and account history for verification."
            ),
            timestamp=now,
            url="https://x.com/DarkWebInformer/status/1001",
            media_urls=[assets["alert"]],
            external_links=["https://example.com/demo-education-brief"],
        ),
        TweetRecord(
            tweet_id=1002,
            account="DarkWebInformer",
            text=(
                "Demo alert: exposed customer support archive reportedly contains internal ticket exports, "
                "hashed passwords, and billing references tied to a regional telecom provider."
            ),
            timestamp=now,
            url="https://x.com/DarkWebInformer/status/1002",
            media_urls=[assets["intel"]],
            external_links=["https://example.com/demo-telecom-archive"],
        ),
        TweetRecord(
            tweet_id=1003,
            account="DailyDarkWeb",
            text=(
                "Demo briefing: threat actor advertises administrative access to a corporate VPN portal in India, "
                "claiming privileged credentials, MFA bypass notes, and endpoint inventory screenshots."
            ),
            timestamp=now,
            url="https://x.com/DailyDarkWeb/status/1003",
            media_urls=[assets["brief"]],
            external_links=["https://example.com/demo-vpn-access"],
        ),
        TweetRecord(
            tweet_id=1004,
            account="DailyDarkWeb",
            text=(
                "Demo briefing: forum post alleges sale of a healthcare dataset with appointment details, "
                "phone numbers, and clinician records from a Southeast Asia provider."
            ),
            timestamp=now,
            url="https://x.com/DailyDarkWeb/status/1004",
            media_urls=[assets["forum"]],
            external_links=["https://example.com/demo-healthcare-listing"],
        ),
        TweetRecord(
            tweet_id=1005,
            account="cyberthint",
            text=(
                "Demo watchlist: actor claims access to a financial services tenant and shares a sample showing "
                "user names, geographic metadata, and application event logs for validation."
            ),
            timestamp=now,
            url="https://x.com/cyberthint/status/1005",
            media_urls=[assets["watch"]],
            external_links=[],
        ),
        TweetRecord(
            tweet_id=1006,
            account="Mandiant",
            text=(
                "Demo intelligence note: monitoring increased reuse of infostealer logs in intrusion chains, "
                "with follow-on abuse of SaaS sessions, developer tokens, and cloud admin consoles."
            ),
            timestamp=now,
            url="https://x.com/Mandiant/status/1006",
            media_urls=[],
            external_links=["https://example.com/demo-infostealer-analysis"],
        ),
        TweetRecord(
            tweet_id=1007,
            account="cyberfeeddigest",
            text=(
                "Demo roundup: multiple underground listings reference ecommerce credential collections, "
                "support mailbox dumps, and exposed order history snapshots from recent campaigns."
            ),
            timestamp=now,
            url="https://x.com/cyberfeeddigest/status/1007",
            media_urls=[assets["alert"]],
            external_links=["https://example.com/demo-roundup"],
        ),
    ]


def records_to_dataframe(rows: list[TweetRecord]) -> pd.DataFrame:
    if not rows:
        return pd.DataFrame(
            columns=[
                "tweet_id",
                "account",
                "text",
                "timestamp",
                "url",
                "media_urls",
                "external_links",
            ]
        )

    df = pd.DataFrame(
        [
            {
                "tweet_id": r.tweet_id,
                "account": r.account,
                "text": r.text,
                "timestamp": r.timestamp,
                "url": r.url,
                "media_urls": r.media_urls,
                "external_links": r.external_links,
            }
            for r in rows
        ]
    )
    df = df.drop_duplicates(subset=["account", "tweet_id"], keep="first")
    return df


def sort_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    # Fixed order requested: account ascending, then newest to oldest.
    return df.sort_values(by=["account", "timestamp"], ascending=[True, False]).reset_index(drop=True)


def _docx_add_hyperlink(paragraph, text: str, url: str, color_hex: str = "0563C1") -> None:
    if not text or not url:
        return

    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), color_hex)
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    run.append(r_pr)
    text_elem = OxmlElement("w:t")
    text_elem.text = text
    run.append(text_elem)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def _docx_add_text_with_links(paragraph, text: str) -> None:
    tokens = text.split(" ")
    for idx, token in enumerate(tokens):
        trailing = ""
        core = token
        while core and core[-1] in ".,;:!?)":
            trailing = core[-1] + trailing
            core = core[:-1]

        if core.startswith("http://") or core.startswith("https://"):
            link = to_x_url(core)
            _docx_add_hyperlink(paragraph, link, link, color_hex="0563C1")
        elif core.startswith("#") and len(core) > 1 and re.match(r"^[A-Za-z0-9_]+$", core[1:]):
            tag_url = f"https://x.com/search?{urlencode({'q': core})}"
            _docx_add_hyperlink(paragraph, core, tag_url, color_hex="DC2626")
        elif core.startswith("@") and len(core) > 1 and re.match(r"^[A-Za-z0-9_]+$", core[1:]):
            profile_url = f"https://x.com/{quote(core[1:])}"
            _docx_add_hyperlink(paragraph, core, profile_url, color_hex="0563C1")
        else:
            paragraph.add_run(core)

        if trailing:
            paragraph.add_run(trailing)
        if idx < len(tokens) - 1:
            paragraph.add_run(" ")


def build_docx_report(
    df: pd.DataFrame,
    output_path: str,
    fetch_link_previews: bool = False,
    embed_media: bool = False,
) -> None:
    doc = Document()

    title = doc.add_heading("Twitter (X) Multi-Account Tweet Report", level=1)
    title.runs[0].font.size = Pt(20)
    doc.add_paragraph(f"Generated: {datetime.now(timezone.utc).astimezone(IST).strftime('%Y-%m-%d %H:%M:%S IST')}")
    doc.add_paragraph(f"Accounts: {df['account'].nunique() if not df.empty else 0} | Tweets: {len(df)}")

    if df.empty:
        doc.add_paragraph("No tweets were collected for the selected accounts.")
        doc.save(output_path)
        return

    for account, group in df.groupby("account", sort=True):
        doc.add_heading(f"@{account}", level=2)

        for _, row in group.iterrows():
            ts = _format_ist(row["timestamp"])

            p_time = doc.add_paragraph()
            p_time.add_run(f"Time: {ts}").bold = True

            p_src = doc.add_paragraph("Original Tweet: ")
            _docx_add_hyperlink(p_src, "Open on X", to_x_url(str(row["url"])))

            p_text = doc.add_paragraph()
            _docx_add_text_with_links(p_text, _clean_text_remove_source_links(str(row["text"])))

            media_urls = normalize_links_to_x(row.get("media_urls", []) or [])
            if media_urls:
                doc.add_paragraph("Media:")
                for media_url in media_urls:
                    p_media = doc.add_paragraph("- ")
                    _docx_add_hyperlink(p_media, media_url, media_url)

                    if _is_video_url(media_url):
                        p_video = doc.add_paragraph("Video on X: ")
                        _docx_add_hyperlink(p_video, "Open video tweet", to_x_url(str(row["url"])))
                        continue

                    if embed_media and _is_image_url(media_url):
                        blob = _download_image_bytes(media_url)
                        if blob:
                            try:
                                doc.add_picture(io.BytesIO(blob), width=Inches(5.7))
                            except Exception:
                                pass

            external_links = normalize_links_to_x(row.get("external_links", []) or [])
            if external_links:
                doc.add_paragraph("Links:")
                for external_link in external_links:
                    if _is_source_status_url(external_link):
                        continue

                    p_link = doc.add_paragraph("- ")
                    _docx_add_hyperlink(p_link, external_link, external_link)

                    if fetch_link_previews:
                        preview = _extract_link_preview(external_link)
                        if preview.get("title"):
                            doc.add_paragraph(f"Preview: {preview['title']}")
                        if preview.get("description"):
                            doc.add_paragraph(preview["description"])

            doc.add_paragraph("-" * 40)

    doc.save(output_path)


def _is_image_url(url: str) -> bool:
    lower = (url or "").lower()
    return any(ext in lower for ext in [".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp"]) or "/pic/" in lower


def _download_image_bytes(url: str, timeout_seconds: int = 12) -> Optional[bytes]:
    try:
        local_path = Path(url)
        if local_path.exists() and local_path.is_file():
            return local_path.read_bytes()

        if url.startswith("file://"):
            file_path = Path(url[7:])
            if file_path.exists() and file_path.is_file():
                return file_path.read_bytes()

        headers = {
            "User-Agent": (
                "Mozilla/5.0 (X11; Linux x86_64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            )
        }
        response = requests.get(url, timeout=timeout_seconds, headers=headers)
        response.raise_for_status()
        content_type = (response.headers.get("Content-Type") or "").lower()
        if "image" not in content_type and not _is_image_url(url):
            return None
        return response.content
    except Exception:
        return None


def _extract_link_preview(url: str) -> dict[str, str]:
    if url in LINK_PREVIEW_CACHE:
        return LINK_PREVIEW_CACHE[url]

    fallback = {"title": "", "description": "", "image": ""}
    if _is_source_status_url(url):
        LINK_PREVIEW_CACHE[url] = fallback
        return fallback

    try:
        headers = {
            "User-Agent": (
                "Mozilla/5.0 (X11; Linux x86_64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            )
        }
        response = requests.get(url, headers=headers, timeout=10, allow_redirects=True)
        response.raise_for_status()
        soup = BeautifulSoup(response.text, "html.parser")

        def _meta(prop: str = "", name: str = "") -> str:
            if prop:
                tag = soup.find("meta", attrs={"property": prop})
                if tag and tag.get("content"):
                    return str(tag.get("content")).strip()
            if name:
                tag = soup.find("meta", attrs={"name": name})
                if tag and tag.get("content"):
                    return str(tag.get("content")).strip()
            return ""

        title = _meta(prop="og:title")
        if not title and soup.title and soup.title.string:
            title = soup.title.string.strip()

        description = _meta(prop="og:description") or _meta(name="description")
        image = _meta(prop="og:image")

        result = {"title": title, "description": description, "image": image}
        LINK_PREVIEW_CACHE[url] = result
        return result
    except Exception:
        LINK_PREVIEW_CACHE[url] = fallback
        return fallback


def _sanitize_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", (value or "").strip())
    return cleaned.strip("._-") or "accounts"


def _resolve_output_path(accounts_config: Optional[str], output_arg: str) -> Path:
    date_str = datetime.now().strftime("%Y-%m-%d")
    source_stem = _sanitize_filename(Path(accounts_config).stem if accounts_config else "accounts")
    auto_name = f"{source_stem}_{date_str}.docx"

    if not output_arg:
        return Path(auto_name)

    output_path = Path(output_arg)
    # If explicit DOCX file is provided, use it as-is.
    if output_path.suffix.lower() == ".docx":
        return output_path

    # Treat non-DOCX output argument as target directory.
    return output_path / auto_name


def filter_last_hours(df: pd.DataFrame, hours_back: int) -> pd.DataFrame:
    if df.empty or hours_back <= 0:
        return df

    cutoff = datetime.now(timezone.utc) - pd.Timedelta(hours=hours_back)
    timestamps = pd.to_datetime(df["timestamp"], utc=True, errors="coerce")
    filtered = df[timestamps >= cutoff].copy()
    return filtered.reset_index(drop=True)


def copy_template_docx(template_path: str, output_path: Path) -> bool:
    if not template_path:
        return False

    source = Path(template_path)
    if not source.exists() or source.suffix.lower() != ".docx":
        return False

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(source, output_path)
    return True


def run_once(args: argparse.Namespace) -> int:
    output_path = _resolve_output_path(accounts_config=args.accounts_config, output_arg=args.output)

    if args.demo and copy_template_docx(args.template_docx, output_path):
        print(f"Report created: {output_path.resolve()}")
        return 0

    print("Loading accounts...")

    try:
        accounts = load_accounts(args.accounts_config)
    except Exception as exc:
        logging.error("Could not load accounts: %s", exc)
        return 1

    if args.demo:
        rows = get_demo_rows()
    else:
        print(f"Starting scrape for {len(accounts)} account(s)...")
        if args.hours_back > 0 and args.max_tweets_per_account > 0:
            logging.info(
                "max-tweets-per-account=%d may exclude some tweets from the last %d hours; use 0 for full coverage",
                args.max_tweets_per_account,
                args.hours_back,
            )
        rows = scrape_accounts(
            accounts=accounts,
            max_tweets_per_account=args.max_tweets_per_account,
            retry_count=args.retry_count,
            retry_delay_seconds=args.retry_delay_seconds,
            nitter_address=args.nitter_address,
            nitter_pages=args.nitter_pages,
        )

    df = records_to_dataframe(rows)
    df = filter_last_hours(df, args.hours_back)
    df = sort_dataframe(df)

    print("Building DOCX report...")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    build_docx_report(
        df=df,
        output_path=str(output_path),
        fetch_link_previews=args.fetch_link_previews,
        embed_media=args.embed_media,
    )

    print(f"Report created: {output_path.resolve()}")
    return 0


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    configure_logging(args.log_level)
    return run_once(args)


if __name__ == "__main__":
    sys.exit(main())
