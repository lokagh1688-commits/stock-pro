#!/usr/bin/env python3
"""
StockPro Cloud AI Brief Generator & Emailer
Runs on GitHub Actions (Python 3 stdlib only — zero third-party dependencies).
Features:
  - Live overnight US market quotes via Yahoo Finance (SOX, NVDA, TSM, IXIC, GSPC, TNX, USD/TWD)
  - Live past-24h Taiwan/US tech, CCL, AI & X(Twitter) market headlines via Google News RSS
  - Local StockPro CSV chip/screener context
  - AI synthesis via Gemini API (auto-fallback across models & search grounding)
    with automatic FREE fallback to GitHub Models API (using built-in GITHUB_TOKEN)
  - Clean inline-CSS HTML email delivery via Gmail SMTP SSL
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import os
import re
import smtplib
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from email.header import Header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

TAIPEI_TZ = dt.timezone(dt.timedelta(hours=8))
ROOT_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT_DIR / "data"
REPORTS_DIR = ROOT_DIR / "reports"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"


def read_csv_excerpt(filename: str, max_lines: int = 35) -> str:
    path = DATA_DIR / filename
    if not path.exists():
        return f"（{filename} 尚無本機資料）"
    try:
        text = path.read_text(encoding="utf-8-sig", errors="replace").strip()
    except Exception as exc:
        return f"（讀取 {filename} 失敗：{exc}）"
    lines = text.splitlines()
    if len(lines) > max_lines:
        lines = lines[:max_lines] + [f"...（共 {len(text.splitlines())} 列，僅擷取前 {max_lines} 列）"]
    return "\n".join(lines)


def fetch_yahoo_quotes() -> str:
    symbols = [
        ("^SOX", "費城半導體 SOX"),
        ("NVDA", "NVIDIA"),
        ("TSM", "台積電 ADR"),
        ("^IXIC", "那斯達克 NASDAQ"),
        ("^GSPC", "標普 500 S&P500"),
        ("^TNX", "美債 10 年期殖利率 (%)"),
        ("TWD=X", "美元/新台幣 USD/TWD"),
    ]
    rows = ["| 指標 | 最新收盤/報價 | 漲跌幅 | 資料時間 |", "| :--- | ---: | ---: | :--- |"]
    for sym, label in symbols:
        try:
            url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(sym)}?interval=1d&range=5d"
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=12) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            meta = data["chart"]["result"][0]["meta"]
            price = meta.get("regularMarketPrice")
            prev = meta.get("chartPreviousClose") or meta.get("previousClose")
            ts = meta.get("regularMarketTime")
            t_str = dt.datetime.fromtimestamp(ts, TAIPEI_TZ).strftime("%m/%d %H:%M") if ts else "-"
            if price is not None and prev:
                chg_pct = ((price - prev) / prev) * 100.0
                rows.append(f"| {label} (`{sym}`) | {price:,.2f} | {chg_pct:+.2f}% | {t_str} |")
            elif price is not None:
                rows.append(f"| {label} (`{sym}`) | {price:,.2f} | - | {t_str} |")
        except Exception:
            rows.append(f"| {label} (`{sym}`) | 暫無法取得 | - | - |")
    return "\n".join(rows)


def fetch_google_news_rss(queries: list[tuple[str, str, str]]) -> tuple[str, list[tuple[str, str]]]:
    """Fetch fresh headlines from Google News RSS (free, no key)."""
    sections: list[str] = []
    sources: list[tuple[str, str]] = []
    seen_titles: set[str] = set()

    for label, q, locale in queries:
        hl, gl, ceid = ("zh-TW", "TW", "TW:zh-Hant") if locale == "zh" else ("en-US", "US", "US:en")
        url = (
            "https://news.google.com/rss/search?"
            + urllib.parse.urlencode({"q": q, "hl": hl, "gl": gl, "ceid": ceid})
        )
        items_out: list[str] = []
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=15) as resp:
                xml_bytes = resp.read()
            root = ET.fromstring(xml_bytes)
            for item in root.findall(".//item")[:8]:
                title = (item.findtext("title") or "").strip()
                link = (item.findtext("link") or "").strip()
                pub = (item.findtext("pubDate") or "").strip()
                if not title or title in seen_titles:
                    continue
                seen_titles.add(title)
                items_out.append(f"- {title} ({pub})")
                if link:
                    sources.append((title, link))
        except Exception as exc:
            items_out.append(f"- （擷取失敗：{exc}）")
        if items_out:
            sections.append(f"#### {label}\n" + "\n".join(items_out))

    return "\n\n".join(sections), sources


def build_prompt(mode: str, now_tw: dt.datetime) -> tuple[str, str, list[tuple[str, str]]]:
    date_str = now_tw.strftime("%Y-%m-%d")
    weekday_map = ["一", "二", "三", "四", "五", "六", "日"]
    weekday_zh = weekday_map[now_tw.weekday()]

    print("[INFO] Fetching live Yahoo Finance quotes & Google News RSS headlines...")
    quotes_md = fetch_yahoo_quotes()

    if mode == "morning":
        news_md, rss_sources = fetch_google_news_rss(
            [
                ("台股與半導體/AI產業最新新聞（24h）", "台股 OR 台積電 OR AI伺服器 OR 矽光子 when:1d", "zh"),
                ("CCL 銅箔基板與 PCB 供應鏈動態（3d）", "台光電 OR 台燿 OR 聯茂 OR CCL OR 銅箔基板 OR 富喬 OR 金居 when:3d", "zh"),
                ("美股費半 / NVIDIA / Fed 總經要聞（24h）", "Nvidia OR TSMC OR semiconductor OR Fed stock market when:1d", "en"),
                ("X (Twitter) 市場討論與分析師觀點（2d）", "(TSMC OR Nvidia OR Taiwan stocks OR AI server) (X OR Twitter OR analyst OR bull OR bear) when:2d", "en"),
            ]
        )
        strong_sectors = read_csv_excerpt("strong_sectors_latest.csv", 35)
        ccl_screener = read_csv_excerpt("ccl_screener_latest.csv", 25)
        inst_top10 = read_csv_excerpt("institutional_top10_latest.csv", 25)

        subject = f"台股產業與 X 評論晨報 ({date_str})"
        prompt = f"""你是一位頂尖的台灣股市專業產業分析師與買方研究員。今天是台灣時間 {date_str}（星期{weekday_zh}）早上。
請綜合以下**即時抓取的隔夜美股行情、最新新聞與本機台股籌碼資料**（若你有開啟搜尋工具亦可補充最新資訊），撰寫一份結構清晰、可直接閱讀、高資訊密度的繁體中文《台股產業與 X 評論晨報》。

【一、即時隔夜美股與匯率行情（Yahoo Finance 實盤抓取）】
{quotes_md}

【二、過去 24–48 小時最新台美股產業與市場新聞摘要】
{news_md}

【三、前一日盤面與籌碼基準資料（系統自動抓取）】
### 1. 強勢族群雷達 (strong_sectors_latest.csv)
```csv
{strong_sectors}
```

### 2. CCL 四維量化選股 (ccl_screener_latest.csv)
```csv
{ccl_screener}
```

### 3. 外資與投信籌碼排行 (institutional_top10_latest.csv)
```csv
{inst_top10}
```

【請依以下四大核心章節撰寫】
1. **隔夜美股與盤前風向**：以表格呈現費半、NVIDIA、台積電 ADR、那斯達克、美債殖利率與新台幣匯率，解讀對今日台股開盤的影響（多空定調與資金風險偏好）。
2. **今日台股產業焦點 Top 5**：聚焦 AI 伺服器、CCL 銅箔基板供應鏈（台光電 2383、台燿 6274、聯茂 6213、富喬 1815、金居 8358）、半導體與 CoWoS、矽光子 CPO、記憶體／機器人及今日熱門催化劑。
3. **X（Twitter）與外資／市場多空輿情精選**：歸納目前市場對 AI 硬體、NVIDIA、台積電與 CCL/PCB 供應鏈的**看多主軸**與**風險／分歧點**。
4. **CCL 供應鏈與強勢族群今日盤前觀察重點**：結合上方 CSV 評分、強勢族群與外資投信連買資料，點名今日重點觀察標的與操作風控提醒。

【輸出格式規定】
- 請直接輸出乾淨的 **繁體中文 Markdown**，不要加多餘開場白或寒暄。
- 善用 `##` 標題、條列重點與 Markdown 表格。
- 嚴禁編造未出現在資料中的數字或新聞；若遇美股休市或資料不足請如實標註。
- 文末附簡短免責聲明（僅供研究參考，不構成投資建議）。
"""
        return subject, prompt, rss_sources

    # mode == "weekend"
    sat_date = (now_tw - dt.timedelta(days=1)).strftime("%Y-%m-%d")
    news_md, rss_sources = fetch_google_news_rss(
        [
            ("週末國際政經、關稅與 Fed 動態（3d）", "Fed OR tariff OR Trump OR geopolitics OR stock market outlook when:3d", "en"),
            ("週末台美科技與半導體重訊（3d）", "台積電 OR NVIDIA OR AI伺服器 OR CCL OR 財報 OR 法說會 when:3d", "zh"),
            ("下週財經行事曆與美股前瞻（3d）", "week ahead CPI OR PPI OR FOMC OR earnings calendar Taiwan US stocks when:3d", "en"),
            ("X 週末投資社群與期指前瞻（3d）", "stock market Monday open OR futures OR Nvidia OR TSMC analyst view when:3d", "en"),
        ]
    )
    whales = read_csv_excerpt("whales_top10_latest.csv", 30)
    warrants = read_csv_excerpt("warrants_top10_latest.csv", 30)
    ccl_screener = read_csv_excerpt("ccl_screener_latest.csv", 25)

    subject = f"週末股市財經重點摘要與週一開盤前瞻 ({date_str})"
    prompt = f"""你是一位頂尖的台灣股市策略師與跨市場宏觀研究員。今天是台灣時間 {date_str}（星期日）晚間，請彙整本週末（{sat_date} 至 {date_str}）影響台美股市的所有關鍵事件，撰寫一份可直接作為週一開盤作戰指南的繁體中文《週末股市財經重點摘要與週一開盤前瞻》。

【一、最新美股收盤與匯率基準（Yahoo Finance）】
{quotes_md}

【二、本週末關鍵財經、科技與下週前瞻新聞】
{news_md}

【三、本週籌碼與量化背景資料（系統自動抓取）】
### 1. 本週集保大戶增減前 10 名 (whales_top10_latest.csv)
```csv
{whales}
```

### 2. 最新權證買賣前 10 名與分點 (warrants_top10_latest.csv)
```csv
{warrants}
```

### 3. CCL 四維選股最新狀態 (ccl_screener_latest.csv)
```csv
{ccl_screener}
```

【請依以下五大核心章節撰寫】
1. **週末五大核心政經與產業新聞（附週一開盤影響研判：利多／利空／中性）**
2. **X（Twitter）與市場週末多空輿情焦點**
3. **本週集保大戶與權證籌碼異動重點**（結合上方 CSV，點出千張大戶增持、權證分點焦點及 CCL 核心追蹤股動向）
4. **下週台美股重磅財經行事曆**（以 Markdown 表格整理）
5. **週一開盤作戰策略與風控提醒**

【輸出格式規定】
- 請直接輸出乾淨的 **繁體中文 Markdown**，不要加多餘開場白或寒暄。
- 嚴禁編造未查證之數據或新聞，文末附簡短免責聲明。
"""
    return subject, prompt, rss_sources


def discover_gemini_models(api_key: str) -> list[str]:
    url = f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}"
    try:
        with urllib.request.urlopen(url, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        found: list[str] = []
        for m in data.get("models") or []:
            methods = m.get("supportedGenerationMethods") or []
            name = (m.get("name") or "").removeprefix("models/")
            if "generateContent" in methods and ("flash" in name or "gemma-3" in name):
                if not any(x in name for x in ("tts", "image", "audio", "live", "computer-use")):
                    found.append(name)
        found.sort(reverse=True)
        return found[:8]
    except Exception as exc:
        print(f"[WARN] Could not list Gemini models: {exc}")
        return []


def try_gemini(prompt: str, api_key: str, preferred_model: str) -> tuple[str, list[tuple[str, str]], str] | None:
    if not api_key:
        return None
    models: list[str] = []
    for m in [preferred_model, "gemini-3.5-flash-lite", "gemini-2.5-flash-lite", "gemini-2.0-flash"]:
        if m and m not in models:
            models.append(m)
    for dm in discover_gemini_models(api_key):
        if dm not in models:
            models.append(dm)

    for cur_model in models:
        # Try with google_search first only for gemini-* models, then without tools if grounding hits quota/unsupported
        tool_modes = [True, False] if cur_model.startswith("gemini-") else [False]
        for use_search in tool_modes:
            payload: dict = {
                "contents": [{"role": "user", "parts": [{"text": prompt}]}],
                "generationConfig": {"temperature": 0.35, "maxOutputTokens": 8192},
            }
            if use_search:
                payload["tools"] = [{"google_search": {}}]
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{cur_model}:generateContent?key={api_key}"
            data = json.dumps(payload).encode("utf-8")
            try:
                req = urllib.request.Request(
                    url, data=data, headers={"Content-Type": "application/json; charset=utf-8"}, method="POST"
                )
                with urllib.request.urlopen(req, timeout=90) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                candidates = body.get("candidates") or []
                if not candidates:
                    continue
                parts = candidates[0].get("content", {}).get("parts") or []
                md_text = "\n".join(p.get("text", "") for p in parts if "text" in p).strip()
                if not md_text:
                    continue
                sources: list[tuple[str, str]] = []
                seen: set[str] = set()
                gm = candidates[0].get("groundingMetadata") or {}
                for chunk in gm.get("groundingChunks") or []:
                    web = chunk.get("web") or {}
                    uri = (web.get("uri") or "").strip()
                    title = (web.get("title") or uri).strip()
                    if uri and uri not in seen:
                        seen.add(uri)
                        sources.append((title, uri))
                tag = f"{cur_model} (+Google Search)" if use_search else cur_model
                return md_text, sources, tag
            except urllib.error.HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")[:300]
                print(f"[WARN] Gemini {cur_model} (search={use_search}) HTTP {exc.code}: {err_body}")
                if exc.code == 404:
                    break  # Try next model
                if exc.code == 429:
                    # If grounding hit quota, still try use_search=False once; otherwise move to next model
                    continue
                if exc.code == 400 and use_search:
                    continue
                break
            except Exception as exc:
                print(f"[WARN] Gemini {cur_model} (search={use_search}) error: {exc}")
                break
    return None


def try_github_models(prompt: str, gh_token: str) -> tuple[str, list[tuple[str, str]], str] | None:
    if not gh_token:
        return None
    gh_models = ["openai/gpt-4.1-mini", "openai/gpt-4o-mini", "meta/llama-4-scout-17b-16e-instruct"]
    url = "https://models.github.ai/inference/chat/completions"
    for m in gh_models:
        payload = {
            "model": m,
            "messages": [
                {"role": "system", "content": "你是專業的台灣股市買方研究分析師，請使用繁體中文撰寫結構嚴謹、資訊密度高的市場報告。"},
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.35,
            "max_tokens": 4096,
        }
        try:
            req = urllib.request.Request(
                url,
                data=json.dumps(payload).encode("utf-8"),
                headers={
                    "Accept": "application/vnd.github+json",
                    "Authorization": f"Bearer {gh_token}",
                    "X-GitHub-Api-Version": "2022-11-28",
                    "Content-Type": "application/json",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=90) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            choices = body.get("choices") or []
            if choices:
                md_text = (choices[0].get("message", {}).get("content") or "").strip()
                if md_text:
                    return md_text, [], f"GitHub Models ({m})"
        except urllib.error.HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="replace")[:300]
            print(f"[WARN] GitHub Models {m} HTTP {exc.code}: {err_body}")
        except Exception as exc:
            print(f"[WARN] GitHub Models {m} error: {exc}")
    return None


def _inline_md_to_html(text: str) -> str:
    escaped = html.escape(text)
    escaped = re.sub(r"`([^`]+)`", r'<code style="background:#f1f5f9;padding:1px 5px;border-radius:4px;font-family:Consolas,monospace;font-size:0.9em;">\1</code>', escaped)
    escaped = re.sub(r"\*\*([^*]+)\*\*", r'<strong style="color:#0f172a;">\1</strong>', escaped)
    escaped = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", escaped)
    escaped = re.sub(
        r"\[([^\]]+)\]\((https?://[^)]+)\)",
        r'<a href="\2" style="color:#2563eb;text-decoration:none;">\1</a>',
        escaped,
    )
    return escaped


def markdown_to_email_html(md_text: str, title: str, subtitle: str, sources: list[tuple[str, str]]) -> str:
    lines = md_text.splitlines()
    blocks: list[str] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped:
            i += 1
            continue

        if re.match(r"^[-*_]{3,}$", stripped):
            blocks.append('<hr style="border:none;border-top:1px solid #e2e8f0;margin:18px 0;">')
            i += 1
            continue

        m_h = re.match(r"^(#{1,4})\s+(.*)$", stripped)
        if m_h:
            level = len(m_h.group(1))
            content = _inline_md_to_html(m_h.group(2))
            if level == 1:
                blocks.append(f'<h1 style="font-size:20px;color:#0f172a;margin:20px 0 10px;border-bottom:2px solid #2563eb;padding-bottom:6px;">{content}</h1>')
            elif level == 2:
                blocks.append(f'<h2 style="font-size:17px;color:#1e3a8a;margin:22px 0 10px;border-left:4px solid #2563eb;padding-left:10px;">{content}</h2>')
            else:
                blocks.append(f'<h3 style="font-size:15px;color:#0f172a;margin:14px 0 6px;">{content}</h3>')
            i += 1
            continue

        if stripped.startswith(">"):
            quote_lines = []
            while i < n and lines[i].strip().startswith(">"):
                quote_lines.append(_inline_md_to_html(lines[i].strip().lstrip(">").strip()))
                i += 1
            blocks.append(
                '<blockquote style="margin:12px 0;padding:10px 14px;background:#f8fafc;border-left:4px solid #94a3b8;color:#475569;font-size:13.5px;">'
                + "<br>".join(quote_lines)
                + "</blockquote>"
            )
            continue

        if "|" in stripped and i + 1 < n and re.match(r"^\|?[\s:|-]+\|[\s:|-]*$", lines[i + 1].strip()):
            header_cells = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            rows_html = []
            while i < n and "|" in lines[i].strip() and lines[i].strip():
                row_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(row_cells) < len(header_cells):
                    row_cells.append("")
                bg = "#ffffff" if len(rows_html) % 2 == 0 else "#f8fafc"
                tds = "".join(
                    f'<td style="padding:8px 10px;border:1px solid #e2e8f0;font-size:13px;color:#334155;vertical-align:top;">{_inline_md_to_html(c)}</td>'
                    for c in row_cells[: len(header_cells)]
                )
                rows_html.append(f'<tr style="background:{bg};">{tds}</tr>')
                i += 1
            ths = "".join(
                f'<th style="padding:8px 10px;border:1px solid #cbd5e1;background:#eff6ff;color:#1e3a8a;font-size:13px;text-align:left;font-weight:600;">{_inline_md_to_html(c)}</th>'
                for c in header_cells
            )
            blocks.append(
                '<div style="overflow-x:auto;margin:12px 0;">'
                '<table style="border-collapse:collapse;width:100%;font-family:inherit;">'
                f"<thead><tr>{ths}</tr></thead><tbody>{''.join(rows_html)}</tbody></table></div>"
            )
            continue

        if re.match(r"^([-*+]\s+|\d+\.\s+)", stripped):
            is_ol = bool(re.match(r"^\d+\.\s+", stripped))
            tag = "ol" if is_ol else "ul"
            items = []
            while i < n and re.match(r"^([-*+]\s+|\d+\.\s+)", lines[i].strip()):
                item_text = re.sub(r"^([-*+]\s+|\d+\.\s+)", "", lines[i].strip())
                items.append(f'<li style="margin:5px 0;line-height:1.65;">{_inline_md_to_html(item_text)}</li>')
                i += 1
            blocks.append(f'<{tag} style="margin:8px 0 12px;padding-left:22px;color:#334155;">{"".join(items)}</{tag}>')
            continue

        para_lines = []
        while i < n:
            cur = lines[i].strip()
            if not cur or cur.startswith(("#", ">", "-", "*", "+")) or re.match(r"^\d+\.\s+", cur):
                break
            if "|" in cur and i + 1 < n and re.match(r"^\|?[\s:|-]+\|[\s:|-]*$", lines[i + 1].strip()):
                break
            para_lines.append(_inline_md_to_html(cur))
            i += 1
        blocks.append(f'<p style="margin:8px 0 12px;line-height:1.7;color:#334155;">{"<br>".join(para_lines)}</p>')

    sources_html = ""
    if sources:
        src_items = "".join(
            f'<li style="margin:3px 0;"><a href="{html.escape(u)}" style="color:#2563eb;text-decoration:none;">{html.escape(t)}</a></li>'
            for t, u in sources[:12]
        )
        sources_html = (
            '<div style="margin-top:22px;padding-top:14px;border-top:1px solid #e2e8f0;">'
            '<div style="font-size:13px;font-weight:600;color:#475569;margin-bottom:6px;">新聞與參考來源</div>'
            f'<ul style="margin:0;padding-left:18px;font-size:12.5px;color:#64748b;">{src_items}</ul></div>'
        )

    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{html.escape(title)}</title>
</head>
<body style="margin:0;padding:16px;background:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI','Microsoft JhengHei',sans-serif;color:#1e293b;">
  <div style="max-width:780px;margin:0 auto;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 10px rgba(15,23,42,0.08);border:1px solid #e2e8f0;">
    <div style="background:linear-gradient(135deg,#0f172a 0%,#1d4ed8 100%);padding:22px 26px;color:#ffffff;">
      <div style="font-size:12px;letter-spacing:1px;opacity:0.85;text-transform:uppercase;">StockPro Cloud Automation</div>
      <div style="font-size:21px;font-weight:700;margin-top:4px;">{html.escape(title)}</div>
      <div style="font-size:13px;opacity:0.9;margin-top:4px;">{html.escape(subtitle)}</div>
    </div>
    <div style="padding:22px 26px;font-size:14.5px;">
      {"".join(blocks)}
      {sources_html}
    </div>
    <div style="background:#f8fafc;padding:12px 26px;border-top:1px solid #e2e8f0;font-size:12px;color:#64748b;text-align:center;">
      StockPro 雲端全自動排程系統（GitHub Actions 24/7）自動產出
    </div>
  </div>
</body>
</html>
"""


def send_gmail_html(subject: str, html_body: str, md_body: str) -> bool:
    gmail_user = os.environ.get("GMAIL_USER", "").strip()
    gmail_pass = os.environ.get("GMAIL_APP_PASSWORD", "").strip().replace(" ", "")
    gmail_to = os.environ.get("GMAIL_TO", gmail_user).strip()

    if not gmail_user or not gmail_pass:
        print("[WARN] GMAIL_USER or GMAIL_APP_PASSWORD not set — skipping email delivery.")
        return False

    msg = MIMEMultipart("alternative")
    msg["Subject"] = str(Header(subject, "utf-8"))
    msg["From"] = gmail_user
    msg["To"] = gmail_to
    msg.attach(MIMEText(md_body, "plain", "utf-8"))
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:
        server.login(gmail_user, gmail_pass)
        server.sendmail(gmail_user, [addr.strip() for addr in gmail_to.split(",") if addr.strip()], msg.as_string())
    print(f"[OK] Email sent to {gmail_to}: {subject}")
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="StockPro Cloud AI Brief Generator")
    parser.add_argument("--mode", choices=["morning", "weekend"], required=True)
    parser.add_argument("--no-email", action="store_true", help="Generate files without sending email")
    args = parser.parse_args()

    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    gh_token = os.environ.get("GITHUB_TOKEN", "").strip()
    preferred_model = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite"
    now_tw = dt.datetime.now(TAIPEI_TZ)
    date_str = now_tw.strftime("%Y-%m-%d")

    print(f"[INFO] Running StockPro cloud brief mode={args.mode}, preferred_model={preferred_model}, date={date_str} (Asia/Taipei)")
    subject, prompt, rss_sources = build_prompt(args.mode, now_tw)

    result = try_gemini(prompt, api_key, preferred_model)
    if result is None:
        print("[INFO] Falling back to GitHub Models API (built-in free tier)...")
        result = try_github_models(prompt, gh_token)
    if result is None:
        print("[ERROR] Both Gemini API and GitHub Models API failed to generate the brief.", file=sys.stderr)
        return 1

    md_text, ai_sources, used_model = result
    all_sources = ai_sources + [s for s in rss_sources if s[1] not in {u for _, u in ai_sources}]
    print(f"[OK] Generated brief via {used_model} ({len(md_text)} chars, {len(all_sources)} sources)")

    if all_sources:
        md_archive = md_text + "\n\n---\n### 新聞與參考來源\n" + "\n".join(f"- [{t}]({u})" for t, u in all_sources[:12]) + "\n"
    else:
        md_archive = md_text + "\n"

    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    prefix = "morning_brief" if args.mode == "morning" else "weekend_digest"
    md_path = REPORTS_DIR / f"{prefix}_{date_str}.md"
    html_path = REPORTS_DIR / f"{prefix}_latest.html"

    subtitle = f"產出時間：{now_tw.strftime('%Y-%m-%d %H:%M')}（台灣時間）｜模型：{used_model}"
    html_content = markdown_to_email_html(md_text, subject, subtitle, all_sources)

    md_path.write_text(md_archive, encoding="utf-8")
    html_path.write_text(html_content, encoding="utf-8")
    print(f"[OK] Saved Markdown: {md_path}")
    print(f"[OK] Saved HTML:     {html_path}")

    if not args.no_email:
        send_gmail_html(subject, html_content, md_archive)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
