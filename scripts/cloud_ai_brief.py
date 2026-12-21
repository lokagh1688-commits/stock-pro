#!/usr/bin/env python3
"""
StockPro Cloud AI Brief Generator & Emailer
Runs on GitHub Actions (Python 3 stdlib only — zero third-party dependencies).
Supports:
  - morning : Daily 08:00 Asia/Taipei Taiwan stock & X sentiment morning brief
  - weekend : Weekly Sunday 20:00 Asia/Taipei weekend finance digest & Monday outlook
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
import urllib.request
from email.header import Header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

TAIPEI_TZ = dt.timezone(dt.timedelta(hours=8))
ROOT_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT_DIR / "data"
REPORTS_DIR = ROOT_DIR / "reports"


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


def build_prompt(mode: str, now_tw: dt.datetime) -> tuple[str, str]:
    date_str = now_tw.strftime("%Y-%m-%d")
    weekday_map = ["一", "二", "三", "四", "五", "六", "日"]
    weekday_zh = weekday_map[now_tw.weekday()]

    if mode == "morning":
        strong_sectors = read_csv_excerpt("strong_sectors_latest.csv", 35)
        ccl_screener = read_csv_excerpt("ccl_screener_latest.csv", 25)
        inst_top10 = read_csv_excerpt("institutional_top10_latest.csv", 25)

        subject = f"台股產業與 X 評論晨報 ({date_str})"
        prompt = f"""你是一位頂尖的台灣股市專業產業分析師與買方研究員。今天是台灣時間 {date_str}（星期{weekday_zh}）早上。
請使用 Google Search 蒐集**過去 24 小時最新資訊**，撰寫一份結構清晰、可直接閱讀、高資訊密度的繁體中文《台股產業與 X 評論晨報》。

【前一日盤面與籌碼基準資料（來自系統自動抓取）】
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

【請使用 Google Search 全面檢索並整合以下三大區塊】
1. **隔夜美股與跨市場風向**：費半（SOX）、NVIDIA、台積電 ADR、那斯達克、標普 500、美債 10 年期殖利率、美元／新台幣匯率，以及重大總經或 Fed 官員談話（請標明最新收盤數據與漲跌幅；若遇美股休市請明確註明）。
2. **台股核心產業焦點 Top 5**：聚焦 AI 伺服器、CCL 銅箔基板供應鏈（台光電 2383、台燿 6274、聯茂 6213、富喬 1815、金居 8358 等）、先進封裝 CoWoS／半導體、矽光子 CPO、機器人、記憶體及當日熱門催化劑。
3. **X（Twitter）市場輿情與多空觀點精選**：搜尋 X 上針對台股、AI 硬體、NVIDIA、台積電與 CCL/PCB 供應鏈的熱門討論，整理**看多論點**與**風險／看空分歧**。
4. **CCL 供應鏈與強勢族群今日盤前觀察重點**：結合上方 CSV 籌碼／評分資料與隔夜美股消息，給出具體追蹤名單與盤中觀察指標（支撐／壓力／量能／法人動向）。

【輸出格式規定】
- 請直接輸出乾淨的 **繁體中文 Markdown**，不要加多餘開場白或寒暄。
- 使用清楚的 `##` 標題、重點條列、以及 Markdown 表格整理美股數據與焦點族群。
- 若某項數據查無最新值，請誠實標註「待確認／休市」，嚴禁編造數字。
- 文末附簡短免責聲明（僅供研究參考，不構成投資建議）。
"""
        return subject, prompt

    # mode == "weekend"
    sat_date = (now_tw - dt.timedelta(days=1)).strftime("%Y-%m-%d")
    whales = read_csv_excerpt("whales_top10_latest.csv", 30)
    warrants = read_csv_excerpt("warrants_top10_latest.csv", 30)
    ccl_screener = read_csv_excerpt("ccl_screener_latest.csv", 25)

    subject = f"週末股市財經重點摘要與週一開盤前瞻 ({date_str})"
    prompt = f"""你是一位頂尖的台灣股市策略師與跨市場宏觀研究員。今天是台灣時間 {date_str}（星期日）晚間，請彙整本週末（{sat_date} 至 {date_str}）影響台美股市的所有關鍵事件，撰寫一份可直接作為週一開盤作戰指南的繁體中文《週末股市財經重點摘要與週一開盤前瞻》。

【本週籌碼與量化背景資料（來自系統自動抓取）】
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

【請使用 Google Search 全面檢索並整合以下五大區塊】
1. **週末五大核心政經與產業新聞（附週一開盤影響研判：利多／利空／中性）**：
   - 國際政經與總經（白宮政策／關稅／出口管制、Fed 談話、地緣政治、原油／黃金／匯率或加密貨幣週末劇烈波動）。
   - 科技與產業週末重訊（NVIDIA、台積電、Apple、美系 CSP、AI 伺服器、CCL/PCB、半導體、矽光子、低軌衛星、機器人等週末法說、展會、重訊或營收財報）。
2. **X（Twitter）週末多空輿情焦點**：整理本週末 X 上針對週一美股期指前瞻、AI 供應鏈與台股焦點族群的熱門討論與多空分歧。
3. **本週集保大戶與權證籌碼異動重點**：結合上方 CSV，點出千張大戶明顯增持與權證避險／分點聚焦的核心標的，特別標註 CCL 核心追蹤股變化。
4. **下週台美股重磅財經行事曆**：以 Markdown 表格列出下週關鍵經濟數據（CPI/PPI/非農/FOMC 等）、重要美股財報、台股指標法說會與營收／除權息事件。
5. **週一開盤作戰策略與風控提醒**：條列開盤觀察重點、強勢族群輪動劇本與風險控管提醒。

【輸出格式規定】
- 請直接輸出乾淨的 **繁體中文 Markdown**，不要加多餘開場白或寒暄。
- 善用 `##` 標題、Markdown 表格與條列重點。
- 嚴禁編造未查證之數據或新聞，若週末消息較清淡請如實說明。
- 文末附簡短免責聲明（僅供研究參考，不構成投資建議）。
"""
    return subject, prompt


def discover_fallback_models(api_key: str) -> list[str]:
    url = f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}"
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        found: list[str] = []
        for m in data.get("models") or []:
            methods = m.get("supportedGenerationMethods") or []
            name = (m.get("name") or "").removeprefix("models/")
            if "generateContent" in methods and "flash" in name and "tts" not in name and "image" not in name and "audio" not in name:
                found.append(name)
        # Prefer newest version numbers first
        found.sort(reverse=True)
        return found[:5]
    except Exception as exc:
        print(f"[WARN] Could not auto-discover Gemini models: {exc}")
        return []


def call_gemini_with_search(prompt: str, api_key: str, model: str) -> tuple[str, list[tuple[str, str]], str]:
    candidates_order: list[str] = []
    for m in [model, "gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-2.5-flash-lite"]:
        if m and m not in candidates_order:
            candidates_order.append(m)

    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "tools": [{"google_search": {}}],
        "generationConfig": {
            "temperature": 0.35,
            "maxOutputTokens": 8192,
        },
    }
    data = json.dumps(payload).encode("utf-8")

    discovered = False
    idx = 0
    last_err: Exception | None = None
    while idx < len(candidates_order):
        cur_model = candidates_order[idx]
        idx += 1
        url = (
            f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{cur_model}:generateContent?key={api_key}"
        )
        for attempt in range(1, 4):
            try:
                req = urllib.request.Request(
                    url,
                    data=data,
                    headers={"Content-Type": "application/json; charset=utf-8"},
                    method="POST",
                )
                with urllib.request.urlopen(req, timeout=120) as resp:
                    body = json.loads(resp.read().decode("utf-8"))
                candidates = body.get("candidates") or []
                if not candidates:
                    raise RuntimeError(f"Gemini ({cur_model}) returned no candidates: {body}")
                parts = candidates[0].get("content", {}).get("parts") or []
                md_text = "\n".join(p.get("text", "") for p in parts if "text" in p).strip()
                if not md_text:
                    raise RuntimeError(f"Gemini ({cur_model}) returned empty text: {body}")

                sources: list[tuple[str, str]] = []
                seen_urls: set[str] = set()
                gm = candidates[0].get("groundingMetadata") or {}
                for chunk in gm.get("groundingChunks") or []:
                    web = chunk.get("web") or {}
                    uri = (web.get("uri") or "").strip()
                    title = (web.get("title") or uri).strip()
                    if uri and uri not in seen_urls:
                        seen_urls.add(uri)
                        sources.append((title, uri))
                return md_text, sources, cur_model
            except urllib.error.HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")
                last_err = RuntimeError(f"Gemini ({cur_model}) HTTP {exc.code}: {err_body[:600]}")
                if exc.code == 404:
                    print(f"[WARN] Model {cur_model} unavailable (HTTP 404), trying fallback...")
                    if not discovered and idx >= len(candidates_order):
                        discovered = True
                        for dm in discover_fallback_models(api_key):
                            if dm not in candidates_order:
                                candidates_order.append(dm)
                    break
                if exc.code in (429, 500, 502, 503, 504) and attempt < 3:
                    wait_s = attempt * 15
                    print(f"[WARN] {cur_model} attempt {attempt} got HTTP {exc.code}, retrying in {wait_s}s...")
                    time.sleep(wait_s)
                    continue
                raise last_err
            except Exception as exc:
                last_err = exc
                if attempt < 3:
                    wait_s = attempt * 10
                    print(f"[WARN] {cur_model} attempt {attempt} failed ({exc}), retrying in {wait_s}s...")
                    time.sleep(wait_s)
                    continue
                raise
    raise last_err or RuntimeError("Gemini call failed")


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

        # Horizontal rule
        if re.match(r"^[-*_]{3,}$", stripped):
            blocks.append('<hr style="border:none;border-top:1px solid #e2e8f0;margin:18px 0;">')
            i += 1
            continue

        # Headings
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

        # Blockquote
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

        # Markdown Table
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

        # Bullet or numbered list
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

        # Paragraph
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
            '<div style="font-size:13px;font-weight:600;color:#475569;margin-bottom:6px;">參考來源（Google Search Grounding）</div>'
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
      StockPro 雲端全自動排程系統（GitHub Actions + Gemini Search）自動產出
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
    if not api_key:
        print("[ERROR] GEMINI_API_KEY environment variable is required.", file=sys.stderr)
        return 1

    model = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite"
    now_tw = dt.datetime.now(TAIPEI_TZ)
    date_str = now_tw.strftime("%Y-%m-%d")

    print(f"[INFO] Running StockPro cloud brief mode={args.mode}, model={model}, date={date_str} (Asia/Taipei)")
    subject, prompt = build_prompt(args.mode, now_tw)
    md_text, sources, used_model = call_gemini_with_search(prompt, api_key, model)
    print(f"[OK] Generated brief via {used_model} ({len(md_text)} chars, {len(sources)} sources)")

    if sources:
        md_archive = md_text + "\n\n---\n### 參考來源\n" + "\n".join(f"- [{t}]({u})" for t, u in sources[:12]) + "\n"
    else:
        md_archive = md_text + "\n"

    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    prefix = "morning_brief" if args.mode == "morning" else "weekend_digest"
    md_path = REPORTS_DIR / f"{prefix}_{date_str}.md"
    html_path = REPORTS_DIR / f"{prefix}_latest.html"

    subtitle = f"產出時間：{now_tw.strftime('%Y-%m-%d %H:%M')}（台灣時間）｜模型：{used_model}"
    html_content = markdown_to_email_html(md_text, subject, subtitle, sources)

    md_path.write_text(md_archive, encoding="utf-8")
    html_path.write_text(html_content, encoding="utf-8")
    print(f"[OK] Saved Markdown: {md_path}")
    print(f"[OK] Saved HTML:     {html_path}")

    if not args.no_email:
        send_gmail_html(subject, html_content, md_archive)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
