# stock_assistant_google_sheets.py
"""
ChatGPT-style Stock Assistant using Google Sheets + GOOGLEFINANCE for live prices.

Setup:
  1) Create Google Cloud project, enable Sheets API.
  2) Create Service Account, download JSON -> service_account.json
  3) Share your Google Sheet with the service account email (Editor).
  4) Put the sheet's Spreadsheet ID below in SPREADSHEET_ID.
  5) pip install gspread oauth2client yfinance pandas numpy requests

Run:
  python stock_assistant_google_sheets.py
"""

import time
import json
import requests
import threading
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import yfinance as yf
import pandas as pd
import numpy as np
import os

# ---------------- CONFIG ----------------
SERVICE_ACCOUNT_FILE = "service_account.json"   # path to your service account JSON
SPREADSHEET_ID = "1USwFgJBDwmbBlrkR54EThmaOoBJYkaGlSVFdiI2O3lw"  # <-- paste ID of Google Sheet here

# Where in the sheet we will write/read the live ticker (cells used below)
TICKER_CELL = "A2"
PRICE_CELL = "B2"
MARKETCAP_CELL = "C2"
CHANGE_CELL = "D2"

# UI theme (keeps same look as earlier)
BG = "#0b1020"
CHAT_BG = "#0b1220"
USER_BUBBLE = "#0b7cff"
ASSIST_BUBBLE = "#111318"
TEXT_COLOR = "#e6edf3"
TIMESTAMP_COLOR = "#9aa4b2"
INPUT_BG = "#0f1724"
FONT = ("Segoe UI", 11)
PLACEHOLDER = "Ask about a stock (name or ticker, e.g., Reliance, AAPL)..."

# yfinance history settings (for indicators)
HISTORY_DAYS = 365
RSI_PERIOD = 14

# ---------------- Google Sheets helper ----------------
def create_gspread_client(sa_file=SERVICE_ACCOUNT_FILE):
    if not os.path.exists(sa_file):
        raise FileNotFoundError(f"Service account JSON not found at {sa_file}.")
    scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    creds = ServiceAccountCredentials.from_json_keyfile_name(sa_file, scope)
    client = gspread.authorize(creds)
    return client

def open_sheet(client, spreadsheet_id=SPREADSHEET_ID):
    sh = client.open_by_key(spreadsheet_id)
    ws = sh.sheet1
    return ws

# ---------------- Yahoo autocomplete for name -> symbol ----------------
def search_yahoo_symbol(query, timeout=6):
    """
    Returns a list of candidate quote dictionaries from Yahoo's search.
    Each item contains keys: 'symbol', 'shortname'/'longname', 'exchDisp' (friendly exchange).
    """
    try:
        url = "https://query2.finance.yahoo.com/v1/finance/search"
        resp = requests.get(url, params={"q": query, "quotesCount": 6, "newsCount": 0}, timeout=timeout)
        data = resp.json()
        return data.get("quotes", [])
    except Exception:
        return []

def pick_best_symbol_from_yahoo(query):
    """
    Returns (symbol, exchDisp) best guess for a user query.
    """
    quotes = search_yahoo_symbol(query)
    if not quotes:
        return query.upper(), None
    q_lower = query.strip().lower()
    # try to find best match where name contains query
    for q in quotes:
        name = (q.get("shortname") or q.get("longname") or "").lower()
        if q_lower and q_lower in name and q.get("symbol"):
            return q.get("symbol"), q.get("exchDisp")
    # fallback to first symbol
    first = quotes[0]
    return first.get("symbol"), first.get("exchDisp")

# ---------------- Build GoogleFinance ticker string ----------------
def build_google_ticker(symbol, exchDisp):
    """
    GoogleFinance expects strings like:
    - US Nasdaq: 'NASDAQ:MSFT' (but 'MSFT' often works)
    - Indian NSE: 'NSE:RELIANCE' or 'NSE:RELIANCE.NS' (RELIANCE works too sometimes)
    This helper tries to choose a good prefix based on exchDisp.
    """
    if not symbol:
        return ""
    sym = symbol.upper()
    if exchDisp:
        ed = exchDisp.upper()
        # common Yahoo exchDisp mapping to Google Finance
        if "NSE" in ed or "NS" in ed or "NIFTY" in ed:
            return f"NSE:{sym}" if not sym.startswith("NSE:") else sym
        if "BSE" in ed or "BO" in ed:
            return f"BOM:{sym}" if not sym.startswith("BOM:") else sym
        if "NASDAQ" in ed or "NMS" in ed or "NASDAQGM" in ed:
            return f"NASDAQ:{sym}" if not sym.startswith("NASDAQ:") else sym
        if "NYSE" in ed:
            return f"NYSE:{sym}" if not sym.startswith("NYSE:") else sym
    # fallback heuristics:
    # if symbol endswith .NS or .BO, strip and prefix
    if sym.endswith(".NS"):
        return f"NSE:{sym.replace('.NS','')}"
    if sym.endswith(".BO"):
        return f"BOM:{sym.replace('.BO','')}"
    # default: return symbol (Google often resolves)
    return sym

# ---------------- Sheet write/read operations ----------------
def write_ticker_to_sheet(ws, google_ticker):
    """
    Write the google_ticker into TICKER_CELL and set GOOGLEFINANCE formulas in other cells.
    """
    # write the ticker text
    ws.update_acell(TICKER_CELL, google_ticker)
    # price formula
    ws.update_acell(PRICE_CELL, f'=IFERROR(GOOGLEFINANCE(A2,"price"), "")')
    # marketcap
    ws.update_acell(MARKETCAP_CELL, f'=IFERROR(GOOGLEFINANCE(A2,"marketcap"), "")')
    # change
    ws.update_acell(CHANGE_CELL, f'=IFERROR(GOOGLEFINANCE(A2,"changepct"), "")')

def read_price_from_sheet(ws, timeout=15, poll_interval=1.0):
    """
    Poll the sheet for PRICE_CELL until a non-empty value is returned or timeout (seconds) reached.
    Returns a dict: {"price": float or None, "marketcap": value or None, "change_pct": value or None}
    """
    start = time.time()
    while time.time() - start < timeout:
        try:
            price_val = ws.acell(PRICE_CELL).value
            marketcap_val = ws.acell(MARKETCAP_CELL).value
            change_val = ws.acell(CHANGE_CELL).value
            # price_val may be string; try to parse float
            if price_val not in (None, ""):
                try:
                    price = float(price_val.replace(",", ""))
                except:
                    price = None
                # parse marketcap (maybe scientific) keep raw
                mc = marketcap_val
                try:
                    ch = float(change_val.replace("%","")) if change_val not in (None,"") else None
                except:
                    ch = None
                return {"price": price, "marketcap": mc, "change_pct": ch}
        except Exception:
            pass
        time.sleep(poll_interval)
    # timed out
    return {"price": None, "marketcap": None, "change_pct": None}

# ---------------- yfinance helpers for indicators + details ----------------
def ema(series, period):
    return series.ewm(span=period, adjust=False).mean()

def compute_rsi(close, period=14):
    delta = close.diff()
    up = delta.clip(lower=0)
    down = -1 * delta.clip(upper=0)
    ma_up = up.ewm(alpha=1/period, adjust=False).mean()
    ma_down = down.ewm(alpha=1/period, adjust=False).mean()
    rs = ma_up / ma_down
    rsi = 100 - (100 / (1 + rs))
    return rsi

def compute_macd(close, fast=12, slow=26, signal=9):
    fast_ema = ema(close, fast)
    slow_ema = ema(close, slow)
    macd = fast_ema - slow_ema
    macd_signal = ema(macd, signal)
    macd_hist = macd - macd_signal
    return macd, macd_signal, macd_hist

def fetch_yfinance_details(symbol):
    """
    Uses yfinance to fetch history+fundamentals for the given symbol (symbol may be with exchange suffix).
    Returns a dict with fundamentals, indicators, last10 history, and news (if available).
    """
    tk = yf.Ticker(symbol)
    info = {}
    try:
        info = tk.info or {}
    except Exception:
        info = {}
    try:
        hist = tk.history(period=f"{HISTORY_DAYS}d", interval="1d", auto_adjust=False)
        if hist is None or hist.empty:
            hist = pd.DataFrame()
    except Exception:
        hist = pd.DataFrame()
    indicators = {}
    last10 = pd.DataFrame()
    if not hist.empty and "Close" in hist.columns:
        close = hist["Close"].astype(float).dropna()
        indicators["rsi"] = float(compute_rsi(close, RSI_PERIOD).dropna().iloc[-1]) if len(close) >= RSI_PERIOD else None
        macd, macd_sig, macd_hist = compute_macd(close)
        indicators["macd"] = float(macd.dropna().iloc[-1]) if len(macd.dropna())>0 else None
        indicators["macd_signal"] = float(macd_sig.dropna().iloc[-1]) if len(macd_sig.dropna())>0 else None
        indicators["macd_hist"] = float(macd_hist.dropna().iloc[-1]) if len(macd_hist.dropna())>0 else None
        indicators["sma_50"] = float(close.rolling(50).mean().dropna().iloc[-1]) if len(close)>=50 else None
        indicators["sma_200"] = float(close.rolling(200).mean().dropna().iloc[-1]) if len(close)>=200 else None
        indicators["last_price"] = float(close.iloc[-1])
        indicators["prev_close"] = float(close.iloc[-2]) if len(close)>=2 else indicators["last_price"]
        indicators["pct_change"] = (indicators["last_price"] - indicators["prev_close"]) / indicators["prev_close"] * 100 if indicators["prev_close"] else None
        last10 = hist.reset_index().loc[:, ["Date", "Open", "High", "Low", "Close", "Volume"]].tail(10)
    else:
        indicators = {k: None for k in ["rsi","macd","macd_signal","macd_hist","sma_50","sma_200","last_price","prev_close","pct_change"]}
    fundamentals = {
        "name": info.get("shortName") or info.get("longName"),
        "sector": info.get("sector"),
        "marketCap": info.get("marketCap"),
        "trailingPE": info.get("trailingPE"),
        "forwardPE": info.get("forwardPE"),
        "returnOnEquity": info.get("returnOnEquity"),
        "debtToEquity": info.get("debtToEquity"),
    }
    # yfinance news if present
    news = []
    try:
        raw_news = tk.news
        if raw_news:
            for n in raw_news:
                news.append({
                    "title": n.get("title"),
                    "publisher": n.get("publisher"),
                    "link": n.get("link"),
                    "summary": n.get("summary") if "summary" in n else None
                })
    except Exception:
        news = []
    return {"fundamentals": fundamentals, "indicators": indicators, "history": last10, "news": news}

# ---------------- Simple heuristic -> recommendation and buy/sell ----------------
def clamp(v, lo=0, hi=100):
    return max(lo, min(hi, v))

def make_recommendation(details):
    ind = details.get("indicators", {})
    fn = details.get("fundamentals", {})
    score = 0; reasons = []
    try:
        roe = fn.get("returnOnEquity")
        if roe is not None and float(roe) >= 0.10:
            score += 2; reasons.append(f"ROE {roe:.2f} strong")
    except: pass
    try:
        dte = fn.get("debtToEquity")
        if dte is not None:
            if float(dte) <= 2.0:
                score += 1; reasons.append(f"Debt/Equity {dte:.2f} OK")
            else:
                score -= 1; reasons.append(f"Debt/Equity {dte:.2f} high")
    except: pass
    rsi = ind.get("rsi")
    if rsi is not None:
        if rsi > 80:
            score -= 2; reasons.append(f"RSI {rsi:.1f} overbought")
        elif rsi < 25:
            score += 1; reasons.append(f"RSI {rsi:.1f} oversold")
    macd = ind.get("macd"); macd_sig = ind.get("macd_signal")
    if macd is not None and macd_sig is not None:
        if macd > macd_sig:
            score += 1; reasons.append("MACD bullish")
        else:
            score -= 1; reasons.append("MACD bearish")
    sma200 = ind.get("sma_200"); lastp = ind.get("last_price")
    if sma200 is not None and lastp is not None:
        if lastp > sma200:
            score += 1; reasons.append("Price > 200-SMA")
        else:
            score -= 1; reasons.append("Price < 200-SMA")
    if score >= 4:
        decision = "BUY_LONG"
    elif 1 <= score < 4:
        decision = "BUY_SWING"
    elif -1 <= score < 1:
        decision = "HOLD"
    else:
        decision = "SHORT"
    confidence = int(clamp(50 + score*10, 30, 98))
    buy_pct = int(round(clamp(50 + score*10, 0, 100)))
    sell_pct = 100 - buy_pct
    return {"decision": decision, "score": score, "confidence": confidence, "reasons": reasons, "buy_pct": buy_pct, "sell_pct": sell_pct}

# ---------------- UI helpers ----------------
def rounded_rect(canvas, x1, y1, x2, y2, r=12, **kwargs):
    points = [x1+r,y1, x2-r,y1, x2,y1, x2,y1+r, x2,y2-r, x2,y2, x2-r,y2, x1+r,y2, x1,y2, x1,y2-r, x1,y1+r, x1,y1]
    return canvas.create_polygon(points, smooth=True, **kwargs)

# ---------------- Main App (Tkinter) ----------------
class GoogleSheetsStockAssistant:
    def __init__(self, root):
        self.root = root
        root.title("Stock Assistant — Google Finance (Sheets)")
        root.geometry("900x700")
        root.configure(bg=BG)

        # prepare gspread client
        try:
            self.gc = create_gspread_client()
            self.ws = open_sheet(self.gc)
        except Exception as e:
            messagebox.showerror("Google Sheets error", f"Failed to connect to Google Sheets: {e}\nCheck SERVICE_ACCOUNT_FILE, SPREADSHEET_ID and that you shared the sheet with the service account email.")
            raise

        # layout
        title = tk.Label(root, text="Stock Assistant (Google Finance via Sheets)", font=("Segoe UI", 14, "bold"), bg=BG, fg=TEXT_COLOR)
        title.pack(pady=(8,4))

        frame = tk.Frame(root, bg=CHAT_BG)
        frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=8)
        self.canvas = tk.Canvas(frame, bg=CHAT_BG, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.canvas.yview)
        self.container = tk.Frame(self.canvas, bg=CHAT_BG)
        self.canvas.create_window((0,0), window=self.container, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.container.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        bottom = tk.Frame(root, bg=BG)
        bottom.pack(side="bottom", fill="x", padx=12, pady=12)
        self.entry_var = tk.StringVar()
        self.entry = tk.Entry(bottom, textvariable=self.entry_var, font=FONT, bg=INPUT_BG, fg=TEXT_COLOR, relief="flat")
        self.entry.pack(fill="x", side="left", expand=True, ipady=10, padx=(0,8))
        self.entry.insert(0, PLACEHOLDER)
        self.entry.bind("<FocusIn>", self._clear_placeholder)
        self.entry.bind("<Return>", self.on_send)
        send_btn = tk.Button(bottom, text="Send", command=self.on_send, bg="#2b3440", fg=TEXT_COLOR, relief="flat", padx=12, pady=6)
        send_btn.pack(side="right")

        # welcome
        self.add_assistant("Hi — type a company name or ticker (e.g., Reliance, AAPL). Press Enter to get a Google Finance price and recommendation.")

    def _clear_placeholder(self, _):
        if self.entry.get() == PLACEHOLDER:
            self.entry.delete(0, tk.END)

    def add_user(self, text):
        self._add_bubble(text, who="user")

    def add_assistant(self, text):
        wid = self._add_bubble(text, who="assist")
        return wid

    def _add_bubble(self, text, who="assist"):
        wrap = tk.Frame(self.container, bg=CHAT_BG)
        wrap.pack(fill="x", pady=8, padx=12, anchor="w" if who=="assist" else "e")
        canvas = tk.Canvas(wrap, bg=CHAT_BG, highlightthickness=0)
        canvas.pack(fill="x")
        max_width = 640; pad_x=14; pad_y=10
        words = text.split(); line=""; lines=[]
        for w in words:
            if len(line + " " + w) * 6 < max_width: line=(line+" "+w).strip()
            else: lines.append(line); line = w
        if line: lines.append(line)
        txt = "\n".join(lines)
        text_id = canvas.create_text(0,0, text=txt, anchor="nw", font=FONT, fill=TEXT_COLOR)
        bbox = canvas.bbox(text_id)
        text_w = bbox[2]-bbox[0] if bbox else 200
        text_h = bbox[3]-bbox[1] if bbox else 20
        canvas.delete(text_id)
        bubble_w = text_w + pad_x*2; bubble_h = text_h + pad_y*2
        if who=="assist":
            x1=6; x2=x1+bubble_w; color=ASSIST_BUBBLE; text_x = x1+pad_x
        else:
            x2 = (self.canvas.winfo_width() or 860) - 8; x1 = x2 - bubble_w; color = USER_BUBBLE; text_x = x1+pad_x
        rounded_rect(canvas, x1, 6, x2, 6 + bubble_h, r=12, fill=color, outline=color)
        canvas.create_text(text_x, 6 + pad_y, text=txt, anchor="nw", font=FONT, fill="white", width=max_width)
        ts = datetime.now().strftime("%H:%M")
        canvas.create_text(x2-6 if who=="assist" else x1+6, 6 + bubble_h + 12, text=ts, anchor="ne" if who=="assist" else "nw", font=("Segoe UI",8), fill=TIMESTAMP_COLOR)
        if who=="assist":
            btn_frame = tk.Frame(wrap, bg=CHAT_BG); btn_frame.pack(fill="x", padx=6, pady=(4,0), anchor="w")
            more_btn = tk.Button(btn_frame, text="More details", relief="flat", bg="#1f2937", fg="white")
            more_btn.pack(side="left", padx=(0,8))
            self.root.after(50, lambda: self.canvas.yview_moveto(1.0))
            return (wrap, canvas, more_btn)
        else:
            self.root.after(50, lambda: self.canvas.yview_moveto(1.0))
            return (wrap, canvas, None)

    def on_send(self, event=None):
        text = self.entry.get().strip()
        if not text or text == PLACEHOLDER:
            return
        self.entry.delete(0, tk.END)
        self.add_user(text)
        working = self.add_assistant("Resolving name → ticker, writing to Google Sheet, reading price...")
        threading.Thread(target=self._process_query, args=(text, working), daemon=True).start()

    def _process_query(self, query_text, working_id):
        # 1) Resolve via Yahoo
        sym, exch = pick_best_symbol_from_yahoo(query_text)
        google_ticker = build_google_ticker(sym, exch)
        # 2) write to sheet formulas and read the result
        try:
            write_ticker_to_sheet(self.ws, google_ticker)
        except Exception as e:
            self._replace_working(working_id, f"Failed to write to sheet: {e}")
            return
        # 3) read back (poll short while)
        vals = read_price_from_sheet(self.ws, timeout=20, poll_interval=1.0)
        # 4) fetch yfinance details for richer info
        # use symbol or google_ticker for yfinance; yfinance may accept plain sym or sym+'.NS'
        yfin_sym = sym
        # if google_ticker like 'NSE:RELIANCE' -> use 'RELIANCE.NS' for yfinance
        if google_ticker.startswith("NSE:"):
            yfin_sym = sym + ".NS" if not sym.endswith(".NS") else sym
        elif google_ticker.startswith("BOM:"):
            yfin_sym = sym + ".BO" if not sym.endswith(".BO") else sym
        # else keep sym
        details = fetch_yfinance_details(yfin_sym)
        # combine live price from sheets into details indicators for consistency
        if vals["price"] is not None:
            try:
                details["indicators"]["last_price"] = float(vals["price"])
            except:
                pass
            details["fundamentals"]["marketCap_google"] = vals["marketcap"]
            details["indicators"]["pct_change_google"] = vals["change_pct"]
        # make recommendation
        rec = make_recommendation(details)
        # build reply
        name = details["fundamentals"].get("name") or sym
        price = details["indicators"].get("last_price") or vals["price"]
        pct = details["indicators"].get("pct_change") or vals.get("change_pct")
        reply_lines = [
            f"{google_ticker}  —  {name}",
            f"Price (Google): {price if price is not None else 'N/A'}" + (f" ({pct:.2f}%)" if pct is not None else ""),
            f"Recommendation: {rec['decision']}  (confidence {rec['confidence']}%)",
            "",
            "Top reasons:"
        ]
        for r in rec["reasons"][:3]:
            reply_lines.append("• " + r)
        reply_text = "\n".join(reply_lines)
        self._replace_working(working_id, reply_text, details=details, rec=rec)

    def _replace_working(self, working_id, new_text, details=None, rec=None):
        try:
            wrap, canvas_widget, more_btn = working_id
            wrap.destroy()
        except:
            pass
        new_id = self._add_bubble_and_button(new_text, details, rec)
        return new_id

    def _add_bubble_and_button(self, text, details=None, rec=None):
        wrap = tk.Frame(self.container, bg=CHAT_BG)
        wrap.pack(fill="x", pady=8, padx=12, anchor="w")
        canvas = tk.Canvas(wrap, bg=CHAT_BG, highlightthickness=0)
        canvas.pack(fill="x")
        max_width = 640; pad_x=14; pad_y=10
        words = text.split(); line=""; lines=[]
        for w in words:
            if len(line + " " + w) * 6 < max_width: line=(line+" "+w).strip()
            else: lines.append(line); line=w
        if line: lines.append(line)
        txt = "\n".join(lines)
        text_id = canvas.create_text(0,0, text=txt, anchor="nw", font=FONT, fill=TEXT_COLOR)
        bbox = canvas.bbox(text_id)
        text_w = bbox[2]-bbox[0] if bbox else 200
        text_h = bbox[3]-bbox[1] if bbox else 20
        canvas.delete(text_id)
        bubble_w = text_w + pad_x*2; bubble_h = text_h + pad_y*2
        rounded_rect(canvas, 6, 6, 6 + bubble_w, 6 + bubble_h, r=12, fill=ASSIST_BUBBLE, outline=ASSIST_BUBBLE)
        canvas.create_text(6 + pad_x, 6 + pad_y, text=txt, anchor="nw", font=FONT, fill="white", width=max_width)
        ts = datetime.now().strftime("%H:%M")
        canvas.create_text(6 + bubble_w - 6, 6 + bubble_h + 12, text=ts, anchor="ne", font=("Segoe UI", 8), fill=TIMESTAMP_COLOR)
        btn_frame = tk.Frame(wrap, bg=CHAT_BG); btn_frame.pack(fill="x", padx=6, pady=(4,0), anchor="w")
        more_btn = tk.Button(btn_frame, text="More details", relief="flat", bg="#1f2937", fg="white")
        more_btn.pack(side="left", padx=(0,6))
        if details and rec:
            more_btn.config(command=lambda d=details, r=rec: self.show_details_modal(d, r))
        else:
            more_btn.config(state="disabled")
        self.root.after(50, lambda: self.canvas.yview_moveto(1.0))
        return (wrap, canvas, more_btn)

    def show_details_modal(self, details, rec):
        modal = tk.Toplevel(self.root)
        modal.title("Details")
        modal.geometry("820x600")
        modal.transient(self.root)
        modal.grab_set()
        modal.configure(bg=CHAT_BG)
        header = tk.Label(modal, text=f"{details.get('fundamentals', {}).get('name')}", font=("Segoe UI", 14, "bold"), bg=CHAT_BG, fg=TEXT_COLOR)
        header.pack(anchor="w", padx=12, pady=(8,4))
        rec_frame = tk.LabelFrame(modal, text="Recommendation", bg=CHAT_BG, fg=TEXT_COLOR, padx=8, pady=6)
        rec_frame.pack(fill="x", padx=12, pady=6)
        tk.Label(rec_frame, text=f"{rec['decision']}    (confidence {rec['confidence']}%)", bg=CHAT_BG, fg=TEXT_COLOR, font=("Segoe UI", 12, "bold")).pack(anchor="w")
        for r in rec.get("reasons", []):
            tk.Label(rec_frame, text="• " + r, bg=CHAT_BG, fg=TEXT_COLOR, anchor="w").pack(fill="x")
        bar_frame = tk.LabelFrame(modal, text="Buy vs Sell", bg=CHAT_BG, fg=TEXT_COLOR, padx=8, pady=6)
        bar_frame.pack(fill="x", padx=12, pady=6)
        canvas_bar = tk.Canvas(bar_frame, height=26, bg=CHAT_BG, highlightthickness=0)
        canvas_bar.pack(fill="x", padx=6, pady=6)
        w = 760
        buy_px = w * (rec["buy_pct"]/100.0)
        canvas_bar.create_rectangle(2, 2, buy_px, 24, fill=USER_BUBBLE, width=0)
        canvas_bar.create_rectangle(buy_px, 2, w-2, 24, fill="#ff6b6b", width=0)
        canvas_bar.create_text(w*0.25, 13, text=f"Buy {rec['buy_pct']}%", fill="white", font=("Segoe UI", 10, "bold"))
        canvas_bar.create_text(w*0.75, 13, text=f"Sell {rec['sell_pct']}%", fill="white", font=("Segoe UI", 10, "bold"))
        f_frame = tk.LabelFrame(modal, text="Fundamentals", bg=CHAT_BG, fg=TEXT_COLOR, padx=8, pady=6)
        f_frame.pack(fill="x", padx=12, pady=6)
        fn = details.get("fundamentals", {})
        for k, label in [("sector","Sector"), ("marketCap","Market Cap"), ("trailingPE","Trailing P/E"), ("forwardPE","Forward P/E"), ("returnOnEquity","ROE"), ("debtToEquity","Debt/Equity")]:
            v = fn.get(k)
            if isinstance(v, float):
                v = f"{v:.4f}" if abs(v) < 100 else f"{v:.0f}"
            tk.Label(f_frame, text=f"{label}: {v}", bg=CHAT_BG, fg=TEXT_COLOR, anchor="w").pack(fill="x")
        i_frame = tk.LabelFrame(modal, text="Technical Indicators (latest)", bg=CHAT_BG, fg=TEXT_COLOR, padx=8, pady=6)
        i_frame.pack(fill="x", padx=12, pady=6)
        ind = details.get("indicators", {})
        for k in ["last_price", "pct_change", "rsi", "macd", "macd_signal", "macd_hist", "sma_50", "sma_200"]:
            v = ind.get(k)
            if isinstance(v, float):
                if k == "pct_change": v = f"{v:.2f}%"
                elif k == "rsi": v = f"{v:.2f}"
                else: v = f"{v:.4f}"
            tk.Label(i_frame, text=f"{k}: {v}", bg=CHAT_BG, fg=TEXT_COLOR, anchor="w").pack(fill="x")
        h_frame = tk.LabelFrame(modal, text="Recent Price History (last 10 rows)", bg=CHAT_BG, fg=TEXT_COLOR, padx=8, pady=6)
        h_frame.pack(fill="both", padx=12, pady=6, expand=True)
        hist = details.get("history")
        if hist is not None and not hist.empty:
            text = tk.Text(h_frame, height=8, wrap="none", bg=ASSIST_BUBBLE, fg=TEXT_COLOR)
            text.pack(fill="both", expand=True)
            header = "{:12} {:>12} {:>12} {:>12} {:>12} {:>14}\n".format("Date","Open","High","Low","Close","Volume")
            text.insert("end", header)
            text.insert("end", "-"*90 + "\n")
            for _, row in hist.iterrows():
                d = row["Date"].strftime("%Y-%m-%d") if hasattr(row["Date"], "strftime") else str(row["Date"])
                text.insert("end", "{:12} {:12.4f} {:12.4f} {:12.4f} {:12.4f} {:14.0f}\n".format(
                    d, row["Open"], row["High"], row["Low"], row["Close"], row["Volume"]
                ))
            text.configure(state="disabled", font=("Consolas", 10))
        else:
            tk.Label(h_frame, text="No history available", bg=CHAT_BG, fg=TEXT_COLOR).pack()
        source = "Prices & live values via Google Finance (GOOGLEFINANCE in Google Sheets). History/fundamentals via Yahoo Finance (yfinance)."
        tk.Label(modal, text=source, bg=CHAT_BG, fg=TIMESTAMP_COLOR, wraplength=760).pack(padx=12, pady=(6,12))
        tk.Button(modal, text="Close", command=modal.destroy, bg="#1f2937", fg=TEXT_COLOR).pack(pady=(0,12))

# ---------------- Run ----------------
def main():
    root = tk.Tk()
    app = GoogleSheetsStockAssistant(root)
    root.mainloop()

if __name__ == "__main__":
    main()
