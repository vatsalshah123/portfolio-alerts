"""
Portfolio P&L Alert — Telegram + Email (both free)
-----------------------------------------------------
Reads holdings from portfolio.xlsx, fetches live NSE/BSE prices,
computes P&L, and sends the summary to BOTH Telegram (nicely aligned
table via monospace) and Email (real HTML table, works great in
Hotmail/Outlook/Gmail).

SETUP:
1. pip install yfinance requests openpyxl
2. Telegram: create a bot via @BotFather, get BOT_TOKEN + CHAT_ID (see README)
3. Email: create a free Gmail account (or use existing) + an "App Password"
   (Google Account -> Security -> App Passwords). Regular Gmail password
   won't work for SMTP - must be an App Password.
4. Fill in credentials below (or set as env vars / GitHub Secrets)
5. Test: python portfolio_pnl_alert.py
6. Schedule hourly (see README)

portfolio.xlsx format (first sheet, header row required):
| symbol   | exchange | qty | buy_price |
|----------|----------|-----|-----------|
| RELIANCE | NSE      | 10  | 2450.50   |
| TCS      | BSE      | 5   | 3600.00   |
"""

import os
import smtplib
import sys
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

import requests
import yfinance as yf
from openpyxl import load_workbook

# ---------------- CONFIG ----------------
# All read from environment variables (set as GitHub Secrets in Actions).
# Falls back to placeholder strings for local editing/testing.
BOT_TOKEN = os.environ.get("BOT_TOKEN", "your_bot_token_here")
CHAT_ID = os.environ.get("CHAT_ID", "your_chat_id_here")

GMAIL_USER = os.environ.get("GMAIL_USER", "your_gmail_address@gmail.com")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD", "your_16_char_app_password")
EMAIL_TO = os.environ.get("EMAIL_TO", "your_address@hotmail.com")

PORTFOLIO_FILE = "portfolio.xlsx"
# ------------------------------------------

EXCHANGE_SUFFIX = {"NSE": ".NS", "BSE": ".BO"}


def load_portfolio(path):
    """Reads holdings from the first sheet of an .xlsx file.
    Expects header row: symbol | exchange | qty | buy_price"""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    header = [str(c).strip().lower() if c else "" for c in rows[0]]
    col = {name: idx for idx, name in enumerate(header)}

    required = {"symbol", "exchange", "qty", "buy_price"}
    missing = required - set(col)
    if missing:
        raise ValueError(f"portfolio.xlsx is missing column(s): {missing}")

    holdings = []
    for r in rows[1:]:
        if not r or r[col["symbol"]] in (None, ""):
            continue  # skip blank rows
        holdings.append({
            "symbol": str(r[col["symbol"]]).strip(),
            "exchange": str(r[col["exchange"]]).strip(),
            "qty": float(r[col["qty"]]),
            "buy_price": float(r[col["buy_price"]]),
        })
    return holdings


def fetch_price(symbol, exchange):
    ticker = symbol.strip().upper() + EXCHANGE_SUFFIX[exchange.upper()]
    data = yf.Ticker(ticker).history(period="1d")
    if data.empty:
        raise ValueError(f"No price data for {ticker}")
    return round(float(data["Close"].iloc[-1]), 2)


def compute_rows(holdings):
    """Fetch prices and compute P&L for each holding. Returns rows + totals."""
    rows = []
    total_invested = 0.0
    total_current = 0.0

    for h in holdings:
        try:
            ltp = fetch_price(h["symbol"], h["exchange"])
        except Exception as e:
            rows.append({"symbol": h["symbol"], "error": str(e)})
            continue

        invested = h["qty"] * h["buy_price"]
        current = h["qty"] * ltp
        pnl = current - invested
        pnl_pct = (pnl / invested) * 100 if invested else 0

        total_invested += invested
        total_current += current

        rows.append({
            "symbol": h["symbol"],
            "exchange": h["exchange"],
            "ltp": ltp,
            "pnl": pnl,
            "pnl_pct": pnl_pct,
        })

    total_pnl = total_current - total_invested
    total_pct = (total_pnl / total_invested) * 100 if total_invested else 0
    totals = {
        "invested": total_invested,
        "current": total_current,
        "pnl": total_pnl,
        "pnl_pct": total_pct,
    }
    return rows, totals


def build_telegram_message(rows, totals):
    timestamp = datetime.now().strftime("%d %b, %I:%M %p")
    name_w = max([len(r["symbol"]) for r in rows] + [5])

    lines = [f"📊 PORTFOLIO P&L — {timestamp}", ""]
    lines.append(f"{'Stock'.ljust(name_w)}  {'LTP':>8}  {'P&L':>10}  %")
    lines.append("─" * (name_w + 34))

    for r in rows:
        if "error" in r:
            lines.append(f"{r['symbol'].ljust(name_w)}  price fetch failed")
            continue
        arrow = "🟢" if r["pnl"] >= 0 else "🔴"
        lines.append(
            f"{r['symbol'].ljust(name_w)}  {r['ltp']:>8,.2f}  "
            f"{r['pnl']:>+10,.2f}  {r['pnl_pct']:>+.2f}% {arrow}"
        )

    lines.append("─" * (name_w + 34))
    lines.append(f"{'TOTAL'.ljust(name_w)}  {'':>8}  {totals['pnl']:>+10,.2f}  {totals['pnl_pct']:>+.2f}%")
    lines.append("")
    lines.append(f"Invested: ₹{totals['invested']:,.2f}")
    lines.append(f"Current:  ₹{totals['current']:,.2f}")

    body = "\n".join(lines)
    return f"```\n{body}\n```"


def build_email_html(rows, totals):
    timestamp = datetime.now().strftime("%d %b %Y, %I:%M %p")

    row_html = ""
    for r in rows:
        if "error" in r:
            row_html += (
                f"<tr><td style='padding:8px;border-bottom:1px solid #eee;'>{r['symbol']}</td>"
                f"<td colspan='3' style='padding:8px;border-bottom:1px solid #eee;color:#999;'>"
                f"price fetch failed</td></tr>"
            )
            continue
        color = "#1a7f37" if r["pnl"] >= 0 else "#cf222e"
        bg = "#f0fdf4" if r["pnl"] >= 0 else "#fef2f2"
        row_html += f"""
        <tr style="background:{bg};">
          <td style="padding:8px;border-bottom:1px solid #eee;">{r['symbol']} <span style="color:#888;font-size:12px;">({r['exchange']})</span></td>
          <td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">₹{r['ltp']:,.2f}</td>
          <td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:{color};font-weight:600;">₹{r['pnl']:+,.2f}</td>
          <td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:{color};font-weight:600;">{r['pnl_pct']:+.2f}%</td>
        </tr>"""

    total_color = "#1a7f37" if totals["pnl"] >= 0 else "#cf222e"

    html = f"""
    <html><body style="font-family:Segoe UI,Arial,sans-serif;background:#f6f6f6;padding:20px;">
      <div style="max-width:600px;margin:auto;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,0.1);">
        <div style="background:#1a1a2e;color:#fff;padding:16px 20px;">
          <h2 style="margin:0;font-size:18px;">📊 Portfolio P&amp;L</h2>
          <div style="font-size:12px;color:#aaa;margin-top:4px;">{timestamp}</div>
        </div>
        <table style="width:100%;border-collapse:collapse;font-size:14px;">
          <thead>
            <tr style="background:#f0f0f5;text-align:right;">
              <th style="padding:8px;text-align:left;">Stock</th>
              <th style="padding:8px;text-align:right;">LTP</th>
              <th style="padding:8px;text-align:right;">P&amp;L</th>
              <th style="padding:8px;text-align:right;">%</th>
            </tr>
          </thead>
          <tbody>
            {row_html}
            <tr style="background:#f0f0f5;font-weight:700;">
              <td style="padding:10px 8px;">TOTAL</td>
              <td></td>
              <td style="padding:10px 8px;text-align:right;color:{total_color};">₹{totals['pnl']:+,.2f}</td>
              <td style="padding:10px 8px;text-align:right;color:{total_color};">{totals['pnl_pct']:+.2f}%</td>
            </tr>
          </tbody>
        </table>
        <div style="padding:14px 20px;font-size:13px;color:#555;background:#fafafa;">
          Invested: ₹{totals['invested']:,.2f} &nbsp;→&nbsp; Current: ₹{totals['current']:,.2f}
        </div>
      </div>
    </body></html>
    """
    return html


def send_telegram(text):
    url = f"https://api.telegram.org/bot{BOT_TOKEN}/sendMessage"
    resp = requests.post(url, data={"chat_id": CHAT_ID, "text": text, "parse_mode": "Markdown"})
    resp.raise_for_status()


def send_email(html_body):
    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"Portfolio P&L — {datetime.now().strftime('%d %b, %I:%M %p')}"
    msg["From"] = GMAIL_USER
    msg["To"] = EMAIL_TO
    msg.attach(MIMEText(html_body, "html"))

    with smtplib.SMTP("smtp.gmail.com", 587) as server:
        server.starttls()
        server.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        server.sendmail(GMAIL_USER, EMAIL_TO, msg.as_string())


def main():
    holdings = load_portfolio(PORTFOLIO_FILE)
    rows, totals = compute_rows(holdings)

    telegram_text = build_telegram_message(rows, totals)
    email_html = build_email_html(rows, totals)

    print(telegram_text)  # for local testing visibility

    try:
        send_telegram(telegram_text)
        print("✅ Telegram sent.")
    except Exception as e:
        print(f"⚠️ Telegram failed: {e}", file=sys.stderr)

    try:
        send_email(email_html)
        print("✅ Email sent.")
    except Exception as e:
        print(f"⚠️ Email failed: {e}", file=sys.stderr)


if __name__ == "__main__":
    main()
