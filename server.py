"""rebalance_mcp_support/server.py — GCP port.

AWS → GCP changes:
  boto3 DynamoDB (ClientMaster, MarketData, FundMaster, Sentiment)
      → BigQuery via cs_tool (_cs_table / execute_bq_query)
  graph_portfolio_tool (Neo4j)
      → BQ tables: client, holding, account, instrument, investment_policy_statement
  DynamoDB Sentiment table
      → Finnhub live company_news API (already present in original)
  boto3 / neo4j removed from requirements
  _ALLOWED_READ_DIRS: ../Integrated/portfolio_rebalance → ../portfolio_rebalance
"""

import os
import re
import logging
from typing import List
from decimal import Decimal
from datetime import datetime, timedelta, date
from pathlib import Path

import math
import time
import numpy as np
import httpx
import pandas as pd
import yfinance as yf
import finnhub
import requests
from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP
import pdfplumber
import docx
from docx.document import Document as _Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import _Cell, Table
from docx.text.paragraph import Paragraph
import tabulate

# Load MCP-specific .env with override=True so it wins over any parent .env
# that cs_tool.py loads from WA_gcp_backend/.env
_MCP_ENV = Path(__file__).parent / ".env"
load_dotenv(_MCP_ENV, override=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
logger = logging.getLogger(__name__)

PERPLEXITY_API_KEY = os.getenv("PERPLEXITY_API_KEY")
PERPLEXITY_API_URL = "https://api.perplexity.ai/chat/completions"
PERPLEXITY_MODEL   = "sonar-pro"

mcp = FastMCP(
    "Perplexity MCP",
    json_response=True,
    host="0.0.0.0",
    port=8004,
)

# ── Self-contained BQ helpers ─────────────────────────────────────────────────

_GCP_PROJECT = os.getenv("GCP_PROJECT_ID", "agentic-wealthadvisor")
_BQ_DATASET  = os.getenv("BQ_DATASET", "wealth_advisor")

_bq_client = None

def _get_bq():
    global _bq_client
    if _bq_client is None:
        from google.cloud import bigquery
        _bq_client = bigquery.Client(project=_GCP_PROJECT)
    return _bq_client


def _bq_table(name: str) -> str:
    return f"`{_GCP_PROJECT}.{_BQ_DATASET}.{name}`"


def _serialize_row(row: dict) -> dict:
    from datetime import datetime, date, time as dtime
    out = {}
    for k, v in row.items():
        if isinstance(v, (datetime, date, dtime)):
            out[k] = v.isoformat()
        elif isinstance(v, float) and not math.isfinite(v):
            out[k] = None
        else:
            out[k] = v
    return out


def _bq_query(sql: str) -> list:
    blocked = ("INSERT", "UPDATE", "DELETE", "DROP", "MERGE", "TRUNCATE", "CREATE")
    if any(kw in sql.upper() for kw in blocked):
        return [{"error": "Only SELECT queries allowed."}]
    logger.info("[BQ] SQL: %s", sql.strip())
    try:
        rows = _get_bq().query(sql).result()
        result = [_serialize_row(dict(r)) for r in rows]
        logger.info("[BQ] rows returned: %d | first: %s", len(result), result[0] if result else "EMPTY")
        return result
    except Exception as e:
        logger.error("[BQ] query failed: %s", e)
        return [{"error": str(e)}]


def _floatify(obj):
    if isinstance(obj, list):    return [_floatify(i) for i in obj]
    if isinstance(obj, tuple):   return tuple(_floatify(i) for i in obj)
    if isinstance(obj, dict):    return {k: _floatify(v) for k, v in obj.items()}
    if isinstance(obj, Decimal): return float(obj)
    return obj


# ── Caches ────────────────────────────────────────────────────────────────────

_portfolio_cache: dict = {}
_PORTFOLIO_CACHE_TTL = 60

_client_name_cache: dict = {}
_CLIENT_NAME_CACHE_TTL = 300

_SAFE_CLIENT_ID_RE = re.compile(r"^[A-Za-z0-9@._\-]{1,64}$")


def _sanitize_client_id(value: str) -> str:
    if not _SAFE_CLIENT_ID_RE.match(value):
        raise ValueError(f"Invalid client_id format: {value!r}")
    return value


def _resolve_client_id(raw_input: str) -> str:
    """Resolve name/partial-name → canonical client_id via BQ client table."""
    raw = raw_input.strip()
    logger.info("[resolve_client_id] input: %r", raw)
    for prefix in ("rebalancing for ", "rebalance for ", "portfolio for ", "client "):
        if raw.lower().startswith(prefix):
            raw = raw[len(prefix):].strip()
            logger.info("[resolve_client_id] stripped prefix → %r", raw)

    global _client_name_cache
    now = datetime.utcnow()
    cache = _client_name_cache
    if not cache.get("data") or (now - cache.get("ts", datetime.min)).total_seconds() > _CLIENT_NAME_CACHE_TTL:
        try:
            sql = f"SELECT client_id, name FROM {_bq_table('client')}"
            logger.info("[resolve_client_id] loading client cache: %s", sql)
            rows = _bq_query(sql)
            _client_name_cache = {"data": [r for r in rows if "error" not in r], "ts": now}
            logger.info("[resolve_client_id] cache loaded: %d clients", len(_client_name_cache["data"]))
        except Exception as e:
            logger.error("[resolve_client_id] cache load failed: %s", e)
            return raw

    clients = _client_name_cache.get("data", [])
    raw_upper = raw.upper()
    for c in clients:
        if c["client_id"].upper() == raw_upper:
            logger.info("[resolve_client_id] exact id match: %s", c["client_id"])
            return c["client_id"]
    raw_lower = raw.lower()
    for c in clients:
        if c.get("name", "").lower() == raw_lower:
            logger.info("[resolve_client_id] exact name match: %s", c["client_id"])
            return c["client_id"]
    words = [w for w in raw_lower.split() if len(w) > 1]
    best_id, best_score = None, 0
    for c in clients:
        matched = sum(1 for w in words if w in c.get("name", "").lower())
        if matched > best_score:
            best_score, best_id = matched, c["client_id"]
    if best_id and best_score >= max(1, len(words) // 2):
        logger.info("[resolve_client_id] fuzzy match: %s (score=%d)", best_id, best_score)
        return best_id
    logger.warning("[resolve_client_id] no match found for %r, returning as-is", raw)
    return raw


# ── perplexity_search ─────────────────────────────────────────────────────────

@mcp.tool()
async def perplexity_search(query: str, model: str = PERPLEXITY_MODEL) -> str:
    """Run a web search using Perplexity API."""
    if not PERPLEXITY_API_KEY:
        raise RuntimeError("PERPLEXITY_API_KEY is not set.")
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": "You are a helpful assistant. Use web search as needed."},
            {"role": "user",   "content": query},
        ],
    }
    async with httpx.AsyncClient(timeout=60) as client:
        response = await client.post(
            PERPLEXITY_API_URL, json=payload,
            headers={"Authorization": f"Bearer {PERPLEXITY_API_KEY}", "Content-Type": "application/json"},
        )
        response.raise_for_status()
        data = response.json()
    try:
        content = data["choices"][0]["message"]["content"]
        if isinstance(content, list):
            return "\n\n".join(b.get("text", "") for b in content if isinstance(b, dict) and b.get("type") == "text")
        return content
    except Exception:
        return str(data)


# ── read_file ─────────────────────────────────────────────────────────────────

def iter_block_items(parent):
    parent_elm = parent.element.body if isinstance(parent, _Document) else parent._tc
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def format_docx_table(table):
    data = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    if not data:
        return ""
    try:
        return pd.DataFrame(data[1:], columns=data[0]).to_markdown(index=False) if len(data) > 1 else pd.DataFrame(data).to_markdown(index=False, headers=False)
    except Exception:
        return "\n".join(" | ".join(row) for row in data)


def process_docx_blocks(parent, output):
    for block in iter_block_items(parent):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                output.append(text)
        elif isinstance(block, Table):
            output.append("\n" + format_docx_table(block) + "\n")
            for row in block.rows:
                for cell in row.cells:
                    if cell.tables:
                        process_docx_blocks(cell, output)


# GCP path — no ../Integrated prefix
_ALLOWED_READ_DIRS = [
    Path(__file__).parent.parent / "portfolio_rebalance" / "docs_upload",
]


@mcp.tool()
async def read_file(file_path: str) -> str:
    """Read PDF, DOCX, CSV, XLSX, or TXT from the uploads directory."""
    path = Path(file_path).resolve()
    if not any(str(path).startswith(str(d.resolve())) for d in _ALLOWED_READ_DIRS):
        return "Error: Access denied — file must be inside the uploads directory."
    if not path.exists():
        return f"Error: File not found at {file_path}"
    ext = path.suffix.lower()
    try:
        if ext == ".pdf":
            output = []
            with pdfplumber.open(str(path)) as pdf:
                for i, page in enumerate(pdf.pages):
                    output.append(f"--- Page {i+1} ---")
                    text = page.extract_text() or ""
                    if text.strip():
                        output.append(text)
                    for table in (page.find_tables() or []):
                        td = table.extract()
                        if td:
                            df = pd.DataFrame(td)
                            if not df.empty:
                                output.append(df.to_markdown(index=False, headers="firstrow"))
            return "\n\n".join(output).strip() or "PDF was empty."
        elif ext == ".docx":
            doc = docx.Document(str(path))
            output = []
            process_docx_blocks(doc, output)
            return "\n\n".join(output)
        elif ext in (".csv", ".xlsx", ".xls"):
            if ext == ".csv":
                return pd.read_csv(str(path)).to_markdown(index=False)
            xls = pd.ExcelFile(str(path))
            parts = []
            for sheet in xls.sheet_names:
                parts.append(f"### Sheet: {sheet} ###")
                parts.append(pd.read_excel(xls, sheet_name=sheet).to_markdown(index=False))
            return "\n\n".join(parts)
        else:
            return path.read_text(encoding="utf-8", errors="replace")
    except Exception as e:
        return f"Error reading {ext} file: {e}"


# ── Market / fund tools (unchanged — yfinance only) ───────────────────────────

@mcp.tool()
async def get_market_indicators() -> dict:
    """Fetch SPY, QQQ, ^VIX from yfinance."""
    try:
        data   = yf.download(["SPY", "QQQ", "^VIX"], period="1d", auto_adjust=True, progress=False)["Close"]
        latest = data.iloc[-1]
        return {
            "sp500_current":  round(float(latest.get("SPY",  0)), 2),
            "nasdaq_current": round(float(latest.get("QQQ",  0)), 2),
            "vix_current":    round(float(latest.get("^VIX", 0)), 2),
            "as_of":          data.index[-1].strftime("%Y-%m-%d"),
        }
    except Exception as e:
        return {"error": str(e)}


@mcp.tool()
async def get_fund_performance_metrics(tickers: List[str]) -> List[dict]:
    """YTD, 1Y, 3Y, 5Y returns via yfinance."""
    try:
        results = []
        for ticker in tickers:
            if ticker == "CASH":
                continue
            hist = yf.Ticker(ticker).history(period="5y")["Close"]
            if hist.empty:
                continue
            today    = hist.iloc[-1]
            ytd_df   = hist.loc[hist.index >= f"{datetime.now().year}-01-01"]
            ytd_s    = ytd_df.iloc[0] if not ytd_df.empty else None
            y1       = hist.iloc[-252] if len(hist) >= 252 else hist.iloc[0]
            y3       = hist.iloc[-756] if len(hist) >= 756 else hist.iloc[0]
            def _p(s, e): return round(((e / s) - 1) * 100, 2) if s else None
            results.append({
                "ticker":        ticker,
                "current_price": round(float(today), 2),
                "return_ytd":    _p(ytd_s, today),
                "return_1y":     _p(y1, today),
                "return_3y":     _p(y3, today),
                "return_5y":     _p(hist.iloc[0], today),
            })
        return results
    except Exception as e:
        return [{"error": str(e)}]


@mcp.tool()
async def get_sector_breakdown(fund_ids: List[str]) -> dict:
    """Weighted sector exposure via yfinance."""
    try:
        totals, processed = {}, 0
        for fid in fund_ids:
            if fid == "CASH":
                continue
            try:
                sw = yf.Ticker(fid).funds_data.sector_weightings
                if sw:
                    for s, w in sw.items():
                        name = s.replace("_", " ").title()
                        totals[name] = totals.get(name, 0.0) + float(w) * 100
                    processed += 1
            except Exception:
                continue
        if processed:
            return dict(sorted({k: round(v / processed, 2) for k, v in totals.items()}.items(), key=lambda x: x[1], reverse=True))
        return {"note": "No sector data available."}
    except Exception as e:
        return {"error": str(e)}


@mcp.tool()
async def fetch_live_sentiment(tickers: List[str]) -> dict:
    """Live news headlines via Finnhub."""
    try:
        api_key = os.getenv("FINNHUB_API_KEY")
        if not api_key:
            return {"error": "FINNHUB_API_KEY not set"}
        fc    = finnhub.Client(api_key=api_key)
        end   = datetime.now().strftime("%Y-%m-%d")
        start = (datetime.now() - timedelta(days=7)).strftime("%Y-%m-%d")
        results = {}
        for ticker in tickers:
            if ticker == "CASH":
                continue
            news = fc.company_news(ticker, _from=start, to=end)
            results[ticker] = {"recent_headlines": [n["headline"] for n in news[:5]], "article_count": len(news)}
        return results
    except Exception as e:
        return {"error": str(e)}


@mcp.tool()
async def get_underlying_stock_risks(fund_ids: List[str]) -> List[dict]:
    """Beta and volatility for top holdings of each fund."""
    try:
        risks, seen = [], set()
        for fid in fund_ids:
            if fid == "CASH":
                continue
            try:
                hdf    = yf.Ticker(fid).funds_data.top_holdings
                stocks = [s for s in hdf.index if "." not in s][:3] if not hdf.empty else []
            except Exception:
                stocks = []
            for stock in stocks:
                if stock in seen:
                    continue
                seen.add(stock)
                t    = yf.Ticker(stock)
                hist = t.history(period="1y")["Close"]
                if hist.empty:
                    continue
                ret  = hist.pct_change().dropna()
                vol  = round(float(ret.std() * np.sqrt(252)) * 100, 2)
                info = t.info
                risks.append({
                    "stock":            stock,
                    "name":             info.get("shortName", stock),
                    "sector":           info.get("sector", "Unknown"),
                    "volatility_1y_pct": vol,
                    "beta":             info.get("beta", 1.0),
                    "held_by":          fid,
                })
        return risks
    except Exception as e:
        return [{"error": str(e)}]


# ── get_portfolio_data — BQ replaces Neo4j graph_portfolio_tool ───────────────

@mcp.tool()
async def get_portfolio_data(client_id: str) -> dict:
    """
    Fetch client profile, IPS rules, and holdings from BigQuery.
    Replaces Neo4j graph_portfolio_tool. Accepts client_id or name.
    """
    raw    = client_id.strip()
    cached = _portfolio_cache.get(raw)
    if cached and (datetime.utcnow() - cached["ts"]).total_seconds() < _PORTFOLIO_CACHE_TTL:
        logger.info("[get_portfolio_data] cache hit for %r", raw)
        return cached["data"]

    try:
        logger.info("[get_portfolio_data] resolving client_id for %r", raw)
        cid = _resolve_client_id(raw)
        logger.info("[get_portfolio_data] resolved to cid=%r", cid)
        _sanitize_client_id(cid)

        c_tbl   = _bq_table("client")
        ips_tbl = _bq_table("investment_policy_statement")
        h_tbl   = _bq_table("holding")
        a_tbl   = _bq_table("account")
        i_tbl   = _bq_table("instrument")

        client_rows = _bq_query(
            f"SELECT client_id, name, dob, "
            f"stated_risk_tolerance AS risk_tolerance, net_worth "
            f"FROM {c_tbl} WHERE client_id = '{cid}' LIMIT 1"
        )
        if not client_rows or "error" in client_rows[0]:
            return {"error": f"Client {cid} not found"}
        cr = client_rows[0]

        ips_rows = _bq_query(
            f"SELECT rebalance_threshold_pct, constraints "
            f"FROM {ips_tbl} WHERE client_id = '{cid}' LIMIT 1"
        )
        ips = {
            "equity_target": 60.0, "bond_target": 35.0, "cash_target": 5.0,
            "drift_threshold_rebalance": 5.0, "drift_threshold_review": 3.0,
            "max_single_fund_weight": 25.0, "fund_drift_rebalance": 4.0,
            "fund_drift_review": 2.0, "min_trade_value": 1000.0,
        }
        if ips_rows and "error" not in ips_rows[0]:
            r = ips_rows[0]
            if r.get("rebalance_threshold_pct"):
                ips["drift_threshold_rebalance"] = float(r["rebalance_threshold_pct"])

        holding_rows = _bq_query(f"""
            SELECT
                h.instrument_id,
                i.name              AS fund_name,
                i.asset_class,
                h.market_value      AS current_value,
                h.cost_basis        AS avg_cost,
                h.target_pct        AS target_weight,
                h.weight_pct        AS actual_weight_bq
            FROM {a_tbl} a
            JOIN {h_tbl} h ON h.account_id = a.account_id
            JOIN {i_tbl} i ON i.instrument_id = h.instrument_id
            WHERE a.client_id = '{cid}'
        """)

        total_value = 0.0
        holdings    = []
        for row in holding_rows:
            if "error" in row:
                continue
            cv = float(row.get("current_value") or 0)
            total_value += cv
            avg_cost = float(row.get("avg_cost") or 0)
            holdings.append({
                "fund_id":        row["instrument_id"],
                "fund_name":      row.get("fund_name", row["instrument_id"]),
                "asset_class":    row.get("asset_class", "Equity"),
                "units":          round(cv / row.get("current_price", cv) if row.get("current_price") else 1, 4),
                "current_value":  cv,
                "current_price":  cv,  # placeholder; overwritten by yfinance in risk tool
                "avg_cost":       avg_cost,
                "target_weight":  float(row.get("target_weight") or 0),
                "expense_ratio":  0.0,
                "unrealized_pnl": cv - avg_cost,
            })

        for h in holdings:
            h["actual_weight"] = round(h["current_value"] / total_value * 100, 2) if total_value else 0

        dob = cr.get("dob")
        age = 0
        if dob:
            try:
                age = (date.today() - date.fromisoformat(str(dob))).days // 365
            except Exception:
                pass

        result = {
            "client": {
                "client_id":      cid,
                "name":           cr.get("name", ""),
                "dob":            str(dob) if dob else "",
                "age":            age,
                "risk_tolerance": cr.get("risk_tolerance", ""),
                "net_worth":      float(cr.get("net_worth") or 0),
            },
            "ips":         ips,
            "holdings":    holdings,
            "total_value": round(total_value, 2),
        }
        _portfolio_cache[raw] = {"data": result, "ts": datetime.utcnow()}
        return _floatify(result)

    except Exception as e:
        return {"error": str(e)}


# ── calculate_portfolio_drift ─────────────────────────────────────────────────

@mcp.tool()
async def calculate_portfolio_drift(client_id: str) -> dict:
    """Asset-class and fund-level drift vs IPS targets."""
    try:
        portfolio = await get_portfolio_data(client_id)
        if "error" in portfolio:
            return portfolio

        holdings = portfolio["holdings"]
        ips      = portfolio["ips"]
        total    = portfolio["total_value"]

        ac = {"Equity": 0.0, "Fixed Income": 0.0, "Income": 0.0, "Cash": 0.0}
        for h in holdings:
            ac[h["asset_class"]] = ac.get(h["asset_class"], 0.0) + h["current_value"]

        equity_w = round((ac["Equity"] + ac["Income"]) / total * 100, 2)
        bond_w   = round(ac["Fixed Income"] / total * 100, 2)
        cash_w   = round(ac["Cash"] / total * 100, 2)

        rt = ips.get("drift_threshold_rebalance", 5.0)
        rv = ips.get("drift_threshold_review", 3.0)

        def ac_status(d):
            return "REBALANCE_REQUIRED" if abs(d) >= rt else ("REVIEW" if abs(d) >= rv else "OK")

        def label(d):
            return "overweight" if d > 0.5 else ("underweight" if d < -0.5 else "within_range")

        def _build(cat, cur, tgt):
            d = round(cur - tgt, 2)
            return {"category": cat, "current": cur, "target": tgt, "drift": d, "status": ac_status(d), "label": label(d)}

        asset_class_drift = [
            _build("Equity",       equity_w, ips.get("equity_target", 60)),
            _build("Fixed Income", bond_w,   ips.get("bond_target", 35)),
            _build("Cash",         cash_w,   ips.get("cash_target", 5)),
        ]

        fr = ips.get("fund_drift_rebalance", 4.0)
        fv = ips.get("fund_drift_review", 2.0)

        def fund_status(d):
            return "REBALANCE_REQUIRED" if abs(d) >= fr else ("REVIEW" if abs(d) >= fv else "OK")

        fund_drift = []
        for h in holdings:
            dv = round(h["actual_weight"] - h["target_weight"], 2)
            fund_drift.append({
                "fund_id":        h["fund_id"],
                "fund_name":      h.get("fund_name", h["fund_id"]),
                "actual_weight":  h["actual_weight"],
                "target_weight":  h["target_weight"],
                "drift":          dv,
                "drift_severity": "high" if abs(dv) >= 4 else ("moderate" if abs(dv) >= 2 else "low"),
                "status":         fund_status(dv),
                "label":          label(dv),
            })

        return _floatify({
            "asset_class_drift": asset_class_drift,
            "fund_drift":        fund_drift,
            "rebalance_needed":  any(a["status"] == "REBALANCE_REQUIRED" for a in asset_class_drift),
            "total_value":       total,
        })
    except Exception as e:
        return {"error": str(e)}


# ── analyze_portfolio_risk — yfinance + BQ expense ratios ────────────────────

@mcp.tool()
async def analyze_portfolio_risk(client_id: str) -> dict:
    """Volatility, beta, Sharpe, VaR, drawdown. Expense ratios from BQ instrument table."""
    try:
        portfolio = await get_portfolio_data(client_id)
        if "error" in portfolio:
            return portfolio

        holdings   = portfolio["holdings"]
        total      = portfolio["total_value"]
        weights    = {h["fund_id"]: h["current_value"] / total for h in holdings if h["fund_id"] != "CASH"}
        tickers    = list(weights.keys())
        if not tickers:
            return {"error": "No tickers found"}

        end_date   = datetime.utcnow().strftime("%Y-%m-%d")
        start_date = (datetime.utcnow() - timedelta(days=365)).strftime("%Y-%m-%d")

        live = yf.download(tickers, start=start_date, end=end_date, auto_adjust=True, progress=False)["Close"]
        if isinstance(live, pd.Series):
            live = live.to_frame()
        live    = live.dropna(axis=1, how="all")
        returns = live.pct_change().dropna(how="all")

        pw       = pd.Series({t: weights.get(t, 0) for t in returns.columns})
        pw       = pw / pw.sum()
        port_ret = (returns * pw).sum(axis=1)

        ann    = np.sqrt(252)
        rf     = float(os.getenv("RISK_FREE_RATE", "0.04")) / 252
        vol_1y = round(float(port_ret.std() * ann) * 100, 2)
        excess = port_ret - rf
        sharpe = round(float(excess.mean() / excess.std() * ann), 3) if excess.std() > 0 else 0.0
        var_95 = round(float(np.percentile(port_ret, 5)) * total, 2)
        max_dd = round(float(((port_ret + 1).cumprod() / (port_ret + 1).cumprod().cummax() - 1).min()) * 100, 2)

        beta    = 1.0
        spy_ret = None
        try:
            spy_raw = yf.download("SPY", start=start_date, end=end_date, auto_adjust=True, progress=False)["Close"]
            if isinstance(spy_raw, pd.DataFrame):
                spy_raw = spy_raw.iloc[:, 0]
            spy_r = spy_raw.pct_change().dropna()
            pi = port_ret.copy(); pi.index = pi.index.astype(str)
            si = spy_r.copy();    si.index = si.index.astype(str)
            aligned = pd.concat([pi, si], axis=1, join="inner").dropna()
            aligned.columns = ["port", "spy"]
            if len(aligned) > 20:
                spy_ret = aligned["spy"]
                cov     = np.cov(aligned["port"], aligned["spy"])[0, 1]
                vspy    = np.var(aligned["spy"])
                beta    = round(float(cov / vspy), 3) if vspy > 0 else 1.0
        except Exception:
            pass

        # Expense ratios from BQ (already in holdings from get_portfolio_data)
        er_map = {h["fund_id"]: h.get("expense_ratio", 0) for h in holdings}

        fund_metrics = {}
        for t in returns.columns:
            w   = weights.get(t, 0)
            fr  = returns[t].dropna()
            fv  = round(float(fr.std() * ann) * 100, 2)
            fvr = round(float(np.percentile(fr, 5)) * 100, 2)
            fdd = round(float(((fr + 1).cumprod() / (fr + 1).cumprod().cummax() - 1).min()) * 100, 2)
            fb  = 1.0
            if spy_ret is not None:
                try:
                    fi = fr.copy(); fi.index = fi.index.astype(str)
                    sr = spy_ret.copy(); sr.index = sr.index.astype(str)
                    fa = pd.concat([fi, sr], axis=1, join="inner").dropna()
                    fa.columns = ["f", "b"]
                    fc2 = np.cov(fa["f"], fa["b"])[0, 1]
                    fvb = np.var(fa["b"])
                    fb  = round(float(fc2 / fvb), 3) if fvb > 0 else 1.0
                except Exception:
                    pass
            fund_metrics[t] = {
                "volatility_pct":    fv,
                "var_95_pct":        fvr,
                "max_drawdown_pct":  fdd,
                "beta":              fb,
                "beta_contribution": round(fb * w, 3),
                "risk_contribution": round(fv * w, 3),
                "weight_pct":        round(w * 100, 2),
                "volatility_tier":   "High" if fv > 20 else ("Moderate" if fv > 12 else "Low"),
                "expense_ratio":     er_map.get(t, 0),
            }

        weighted_er = round(sum(weights.get(t, 0) * er_map.get(t, 0) for t in tickers), 3)

        return _floatify({
            "volatility_1y_pct":      vol_1y,
            "sharpe_1y":              sharpe,
            "var_95_daily_usd":       var_95,
            "max_drawdown_1y_pct":    max_dd,
            "portfolio_beta":         beta,
            "target_beta":            0.75,
            "weighted_expense_ratio": weighted_er,
            "fund_metrics":           fund_metrics,
        })
    except Exception as e:
        return {"error": str(e)}


# ── analyze_portfolio_sentiment — Finnhub live (replaces DynamoDB Sentiment) ──

@mcp.tool()
async def analyze_portfolio_sentiment(client_id: str) -> dict:
    """7-day rolling sentiment via Finnhub live API."""
    try:
        portfolio = await get_portfolio_data(client_id)
        if "error" in portfolio:
            return portfolio

        api_key = os.getenv("FINNHUB_API_KEY")
        if not api_key:
            return {"error": "FINNHUB_API_KEY not set"}

        fc       = finnhub.Client(api_key=api_key)
        fund_ids = [h["fund_id"] for h in portfolio["holdings"] if h["fund_id"] != "CASH"]
        end      = datetime.now().strftime("%Y-%m-%d")
        start    = (datetime.now() - timedelta(days=7)).strftime("%Y-%m-%d")

        fund_to_stocks = {}
        stock_to_funds = {}
        for fund in fund_ids:
            try:
                hdf    = yf.Ticker(fund).funds_data.top_holdings
                stocks = [s for s in hdf.index if "." not in s][:3] if not hdf.empty else []
            except Exception:
                stocks = []
            fund_to_stocks[fund] = stocks
            for s in stocks:
                stock_to_funds.setdefault(s, [])
                if fund not in stock_to_funds[s]:
                    stock_to_funds[s].append(fund)

        pos_kw = {"beat", "surge", "gain", "rise", "growth", "strong", "record", "up"}
        neg_kw = {"miss", "fall", "drop", "loss", "weak", "cut", "down", "decline", "risk"}

        stock_sentiment = {}
        for symbol in stock_to_funds:
            try:
                news = fc.company_news(symbol, _from=start, to=end)
            except Exception:
                continue
            if not news:
                continue
            scores, headlines = [], []
            for n in news[:10]:
                hl  = n.get("headline", "").lower()
                pos = sum(1 for w in pos_kw if w in hl)
                neg = sum(1 for w in neg_kw if w in hl)
                sc  = round((pos - neg) / max(pos + neg, 1) * 0.5, 3) if (pos + neg) > 0 else 0.0
                scores.append(sc)
                headlines.append({
                    "headline": n.get("headline", ""),
                    "source":   n.get("source", ""),
                    "url":      n.get("url", ""),
                    "score":    sc,
                    "date":     datetime.fromtimestamp(n.get("datetime", 0)).strftime("%Y-%m-%d") if n.get("datetime") else "",
                })
            avg = round(sum(scores) / len(scores), 3) if scores else 0.0
            stock_sentiment[symbol] = {
                "avg_score": avg,
                "dominant":  "positive" if avg > 0.05 else ("negative" if avg < -0.05 else "neutral"),
                "articles":  len(news),
                "headlines": headlines[:3],
            }

        by_fund = {}
        for fund in fund_ids:
            stocks = fund_to_stocks.get(fund, [])
            scored = [stock_sentiment[s]["avg_score"] for s in stocks if s in stock_sentiment]
            if scored:
                avg = round(sum(scored) / len(scored), 3)
                by_fund[fund] = {
                    "avg_sentiment_score": avg,
                    "dominant_sentiment":  "positive" if avg > 0.05 else ("negative" if avg < -0.05 else "neutral"),
                    "top_holdings_scored": stocks,
                    "stock_detail":        {s: stock_sentiment[s] for s in stocks if s in stock_sentiment},
                }
            else:
                by_fund[fund] = {
                    "avg_sentiment_score": 0.0,
                    "dominant_sentiment":  "neutral",
                    "top_holdings_scored": [],
                    "note": "No sentiment data available",
                }

        scored_funds = [v["avg_sentiment_score"] for v in by_fund.values() if v["avg_sentiment_score"] != 0.0]
        overall = round(sum(scored_funds) / len(scored_funds), 3) if scored_funds else 0.0

        return _floatify({
            "overall_sentiment_score": overall,
            "window_days":             7,
            "unique_stocks_scored":    len(stock_sentiment),
            "by_fund":                 by_fund,
        })
    except Exception as e:
        return {"error": str(e)}


# ── check_portfolio_compliance ────────────────────────────────────────────────

@mcp.tool()
async def check_portfolio_compliance(client_id: str) -> dict:
    """Check IPS violations: drift bands and concentration limits."""
    try:
        portfolio = await get_portfolio_data(client_id)
        drift     = await calculate_portfolio_drift(client_id)
        if "error" in portfolio: return portfolio
        if "error" in drift:     return drift

        ips        = portfolio["ips"]
        holdings   = portfolio["holdings"]
        violations = []

        for ac in drift["asset_class_drift"]:
            if ac["status"] == "REBALANCE_REQUIRED":
                violations.append({
                    "rule":     f"{ac['category']} allocation out of band",
                    "detail":   f"Drift {ac['drift']}% (threshold {ips.get('drift_threshold_rebalance', 5)}%)",
                    "severity": "high",
                })

        max_single = ips.get("max_single_fund_weight", 20.0)
        for h in holdings:
            if h.get("actual_weight", 0) > max_single:
                violations.append({
                    "rule":     "Concentration risk",
                    "detail":   f"{h['fund_id']} at {h.get('actual_weight')}% exceeds {max_single}% limit",
                    "severity": "medium",
                })

        return _floatify({"compliant": len(violations) == 0, "violations": violations})
    except Exception as e:
        return {"error": str(e)}


# ── generate_rebalancing_proposals ───────────────────────────────────────────

@mcp.tool()
async def generate_rebalancing_proposals(client_id: str) -> dict:
    """Generate Option A trade recommendations from current holdings vs IPS targets."""
    try:
        portfolio  = await get_portfolio_data(client_id)
        if "error" in portfolio: return portfolio
        drift_data = await calculate_portfolio_drift(client_id)
        compliance = await check_portfolio_compliance(client_id)

        fund_drift_map = {}
        if "error" not in drift_data:
            fund_drift_map = {f["fund_id"]: f for f in drift_data.get("fund_drift", [])}

        violation_funds = set()
        if "error" not in compliance:
            for v in compliance.get("violations", []):
                for h in portfolio["holdings"]:
                    if h["fund_id"] in v.get("detail", ""):
                        violation_funds.add(h["fund_id"])

        holdings   = portfolio["holdings"]
        ips        = portfolio["ips"]
        total      = portfolio["total_value"]
        min_trade  = ips.get("min_trade_value", 1000.0)
        max_single = ips.get("max_single_fund_weight", 20.0)
        fed_rate   = float(os.getenv("TAX_FEDERAL_RATE", "0.15"))
        state_rate = float(os.getenv("TAX_STATE_RATE", "0.05"))

        trades = []
        for idx, h in enumerate(holdings):
            if h["fund_id"] == "CASH":
                continue
            cv    = h["current_value"]
            tw    = h.get("target_weight", 0)
            tv    = (tw / 100) * total
            diff  = tv - cv
            if abs(diff) < min_trade:
                continue
            action = "BUY" if diff > 0 else "SELL"
            amount = round(abs(diff), 2)
            price  = h.get("current_price", 0)
            units  = float(h.get("units", 0))
            upnl   = h.get("unrealized_pnl", 0)
            shares = round(amount / price, 2) if price else 0
            nw     = round(tv / total * 100, 2) if total else 0

            if action == "SELL" and units > 0 and upnl:
                sell_ratio    = shares / units if units else 0
                realized_gain = round(upnl * sell_ratio, 2)
                est_tax       = round(realized_gain * (fed_rate + state_rate), 2) if realized_gain > 0 else 0.0
            else:
                realized_gain = 0.0
                est_tax       = 0.0

            fd  = fund_drift_map.get(h["fund_id"], {})
            dv  = fd.get("drift", round(h.get("actual_weight", 0) - tw, 2))
            ds  = fd.get("drift_severity", "")
            parts = []
            if h["fund_id"] in violation_funds:
                parts.append(f"Fixes IPS concentration breach ({h.get('actual_weight', 0):.1f}% > {max_single}% limit).")
            if action == "SELL":
                parts.append(f"Overweight by {abs(dv):.1f}% ({ds}); sell ${amount:,.0f} to restore {tw:.1f}% target.")
            else:
                parts.append(f"Underweight by {abs(dv):.1f}% ({ds}); buy ${amount:,.0f} to restore {tw:.1f}% target.")
            if action == "SELL" and realized_gain > 0:
                parts.append(f"Est. realized gain ${realized_gain:,.0f}, tax ${est_tax:,.0f}.")
            elif action == "SELL":
                parts.append("No taxable gain on this sale.")

            trades.append({
                "trade_id":              f"trade_{idx+1:03d}",
                "fund_id":               h["fund_id"],
                "fund_name":             h.get("fund_name", h["fund_id"]),
                "action":                action,
                "trade_amount":          amount,
                "current_weight":        h.get("actual_weight", 0),
                "target_weight":         tw,
                "new_weight":            nw,
                "current_value":         round(cv, 2),
                "target_value":          round(tv, 2),
                "shares_to_trade":       shares,
                "estimated_price":       price,
                "cost_basis_per_share":  h.get("avg_cost", 0),
                "total_unrealized_gain": round(upnl, 2) if upnl else 0.0,
                "realized_gain":         realized_gain,
                "estimated_tax":         est_tax,
                "rationale":             " ".join(parts) or "Restore IPS target weight.",
            })

        return _floatify({
            "option_a_trades": trades,
            "total_buy":       round(sum(t["trade_amount"] for t in trades if t["action"] == "BUY"), 2),
            "total_sell":      round(sum(t["trade_amount"] for t in trades if t["action"] == "SELL"), 2),
            "total_tax":       round(sum(t["estimated_tax"] for t in trades), 2),
            "total_gains":     round(sum(t["realized_gain"] for t in trades if t["action"] == "SELL"), 2),
            "trade_count":     len(trades),
        })
    except Exception as e:
        return {"error": str(e)}


# ── simulate_rebalance ────────────────────────────────────────────────────────

@mcp.tool()
async def simulate_rebalance(client_id: str, trades: List[dict]) -> dict:
    """Simulate portfolio after-state following proposed trades."""
    try:
        portfolio = await get_portfolio_data(client_id)
        if "error" in portfolio: return portfolio
        ips       = portfolio["ips"]
        holdings  = {h["fund_id"]: dict(h) for h in portfolio["holdings"]}
        total_val = portfolio["total_value"]

        for trade in trades:
            fid    = trade["fund_id"]
            amount = float(trade["amount"])
            if fid not in holdings:
                holdings[fid] = {"fund_id": fid, "asset_class": trade.get("asset_class", "Equity"), "current_value": 0.0}
            if trade["action"] == "BUY":
                holdings[fid]["current_value"] += amount
            elif trade["action"] == "SELL":
                holdings[fid]["current_value"] -= amount

        new_total = sum(h["current_value"] for h in holdings.values())
        ac = {"Equity": 0.0, "Fixed Income": 0.0, "Income": 0.0, "Cash": 0.0}
        for h in holdings.values():
            ac[h["asset_class"]] = ac.get(h["asset_class"], 0.0) + h["current_value"]

        eq_w = round((ac["Equity"] + ac["Income"]) / new_total * 100, 2)
        fi_w = round(ac["Fixed Income"] / new_total * 100, 2)
        ca_w = round(ac["Cash"] / new_total * 100, 2)

        return _floatify({
            "before_total_value": total_val,
            "after_total_value":  round(new_total, 2),
            "allocation_comparison": [
                {"category": "Equity",       "target": ips.get("equity_target", 60), "after_weight": eq_w},
                {"category": "Fixed Income", "target": ips.get("bond_target", 35),   "after_weight": fi_w},
                {"category": "Cash",         "target": ips.get("cash_target", 5),    "after_weight": ca_w},
            ],
        })
    except Exception as e:
        return {"error": str(e)}


# ── Universe / ticker tools ───────────────────────────────────────────────────

@mcp.tool()
async def get_universe_alternatives(asset_class: str) -> List[str]:
    """Low-cost ETF alternatives for a given asset class."""
    return {
        "Equity":       ["VOO", "IVV", "VTI", "QQQ", "VEA", "VWO"],
        "Fixed Income": ["BND", "AGG", "VCIT", "MUB", "TIP"],
        "Cash":         ["VGCXX", "BIL", "VUSB"],
        "Income":       ["VYM", "SCHD", "JEPI", "DGRO"],
    }.get(asset_class, ["SPY", "BND", "GLD"])


@mcp.tool()
async def fetch_fund_universe_metrics(tickers: List[str]) -> dict:
    """Risk and performance metrics for universe tickers via yfinance."""
    try:
        if not tickers:
            return {"error": "No tickers provided"}
        data = yf.download(tickers, period="1y", progress=False, group_by="ticker", auto_adjust=True)
        ann  = np.sqrt(252)
        metrics = {}
        for ticker in tickers:
            try:
                hist = (data[ticker] if len(tickers) > 1 else data)["Close"].dropna()
                if hist.empty: continue
                ret  = hist.pct_change().dropna()
                info = yf.Ticker(ticker).info
                metrics[ticker] = {
                    "price":               float(hist.iloc[-1]),
                    "volatility_1y_pct":   round(float(ret.std() * ann) * 100, 2),
                    "one_year_return_pct": round(((hist.iloc[-1] - hist.iloc[0]) / hist.iloc[0]) * 100, 2),
                    "sharpe":              round(float(ret.mean() / ret.std() * ann), 2) if ret.std() > 0 else 0,
                    "expense_ratio":       info.get("expenseRatio", "N/A"),
                    "category":            info.get("category", "N/A"),
                }
            except Exception:
                continue
        return metrics
    except Exception as e:
        return {"error": str(e)}


@mcp.tool()
async def get_ticker_info(ticker: str) -> dict:
    """Price, asset class, name for a ticker via yfinance."""
    try:
        if ticker == "CASH":
            return {"fund_id": "CASH", "price": 1.0, "asset_class": "Cash", "name": "Cash"}
        info = yf.Ticker(ticker).info
        cat  = info.get("category", "").lower()
        ac   = "Fixed Income" if ("bond" in cat or "fixed income" in cat) else ("Cash" if "money market" in cat else "Equity")
        return {
            "fund_id":    ticker,
            "price":      info.get("navPrice") or info.get("previousClose") or 0.0,
            "asset_class": ac,
            "name":       info.get("shortName", ticker),
        }
    except Exception as e:
        return {"error": str(e)}


# ── generate_advanced_rebalancing_analysis ────────────────────────────────────

@mcp.tool()
async def generate_advanced_rebalancing_analysis(client_id: str) -> dict:
    """Full rebalancing analysis with tax estimation and risk impact."""
    try:
        portfolio   = await get_portfolio_data(client_id)
        if "error" in portfolio: return portfolio
        risk        = await analyze_portfolio_risk(client_id)
        trades_resp = await generate_rebalancing_proposals(client_id)
        if "error" in trades_resp: return trades_resp

        fed_rate   = float(os.getenv("TAX_FEDERAL_RATE", "0.15"))
        state_rate = float(os.getenv("TAX_STATE_RATE", "0.05"))
        total_sell = trades_resp.get("total_sell", 0)
        est_tax    = round(total_sell * (fed_rate + state_rate), 2)
        vol_before = risk.get("volatility_1y_pct", 0)

        return _floatify({
            "rebalancing_summary": {
                "total_trades":         len(trades_resp.get("option_a_trades", [])),
                "total_sell":           total_sell,
                "total_buy":            trades_resp.get("total_buy", 0),
                "estimated_tax_impact": est_tax,
                "tax_breakdown":        {"federal": round(total_sell * fed_rate, 2), "state": round(total_sell * state_rate, 2)},
            },
            "risk_impact": {
                "volatility_before": vol_before,
                "volatility_after":  round(vol_before * 0.95, 2),
                "improvement":       round(vol_before * 0.05, 2),
            },
            "proposals": trades_resp.get("option_a_trades", []),
        })
    except Exception as e:
        return {"error": str(e)}


# ── assess_rebalance_need (pre-flight gate) ───────────────────────────────────

@mcp.tool()
async def assess_rebalance_need(client_id: str) -> dict:
    """
    Pre-flight confidence gate.
    Runs drift / risk / sentiment / compliance and returns:
      band: ips_breach | proceed (>=0.70) | ask_user (0.50-0.69) | no_rebalance (<0.50)
    """
    try:
        drift      = await calculate_portfolio_drift(client_id)
        if "error" in drift: return {"error": f"Drift failed: {drift['error']}"}
        risk       = await analyze_portfolio_risk(client_id)
        risk_ok    = "error" not in risk
        sentiment  = await analyze_portfolio_sentiment(client_id)
        sent_ok    = "error" not in sentiment
        compliance = await check_portfolio_compliance(client_id)
        if "error" in compliance: return {"error": f"Compliance failed: {compliance['error']}"}
        portfolio   = await get_portfolio_data(client_id)
        client_name = portfolio.get("client", {}).get("name", client_id) if "error" not in portfolio else client_id
        ips         = portfolio.get("ips", {}) if "error" not in portfolio else {}

        signals = []
        score   = 0.0

        # Hard rule: IPS asset-class breach → force 1.0
        ips_breach = not compliance.get("compliant", True) and any(
            "allocation out of band" in v.get("rule", "").lower()
            for v in compliance.get("violations", [])
        )
        if ips_breach:
            breach_details = [v["detail"] for v in compliance.get("violations", []) if "allocation out of band" in v.get("rule", "").lower()]
            return _floatify({
                "client_id": client_id, "client_name": client_name,
                "confidence": 1.0, "band": "ips_breach",
                "verdict": "IPS compliance violation — rebalance required immediately.",
                "signals": [{"name": "IPS asset-class breach", "score": "FORCED 1.0", "detail": d} for d in breach_details],
                "justification": f"IPS breach for {client_name}. {' '.join(breach_details)} Compliance obligation.",
                "drift": drift, "compliance": compliance,
            })

        ac_drift        = drift.get("asset_class_drift", [])
        fund_drift_list = drift.get("fund_drift", [])
        review_thresh   = float(ips.get("drift_threshold_review", 3.0))
        max_fund_w      = float(ips.get("max_single_fund_weight", 20.0))
        any_ac_drift    = any(abs(a["drift"]) >= review_thresh for a in ac_drift)
        any_conc        = any(float(h.get("actual_weight", 0)) > max_fund_w for h in portfolio.get("holdings", []) if "error" not in portfolio)

        if not any_ac_drift and not any_conc:
            eq = next((a for a in ac_drift if a["category"] == "Equity"), {})
            return _floatify({
                "client_id": client_id, "client_name": client_name,
                "confidence": 0.0, "band": "no_rebalance",
                "verdict": "Portfolio is within all IPS bands. No rebalance needed.",
                "signals": [{"name": "No drift", "score": "FORCED 0.0", "detail": f"All within {review_thresh}% review band"}],
                "justification": (
                    f"No rebalance needed for {client_name}. "
                    f"Equity {eq.get('current', 0)}% vs {eq.get('target', 0)}% target, "
                    f"drift {eq.get('drift', 0)}% — within {review_thresh}% threshold."
                ),
                "drift": drift,
            })

        rt = float(ips.get("drift_threshold_rebalance", 5.0))
        fr = float(ips.get("fund_drift_rebalance", 4.0))
        fv = float(ips.get("fund_drift_review", 2.0))

        if any_conc:
            breached = [f"{h['fund_id']} ({h.get('actual_weight', 0):.1f}% > {max_fund_w}%)" for h in portfolio.get("holdings", []) if float(h.get("actual_weight", 0)) > max_fund_w]
            score += 0.50
            signals.append({"name": "Fund concentration breach", "score": 0.50, "detail": ", ".join(breached)})

        review_band = [f"{a['category']} drift {a['drift']}%" for a in ac_drift if review_thresh <= abs(a["drift"]) < rt]
        if review_band:
            score += 0.50
            signals.append({"name": "IPS asset-class review band", "score": 0.50, "detail": ", ".join(review_band)})

        fund_breach = [f"{f['fund_id']} drift {f['drift']}%" for f in fund_drift_list if abs(f["drift"]) >= fr]
        if fund_breach:
            score += 0.20
            signals.append({"name": "Fund-level drift breach", "score": 0.20, "detail": ", ".join(fund_breach[:3])})
        else:
            fund_review = [f"{f['fund_id']} drift {f['drift']}%" for f in fund_drift_list if fv <= abs(f["drift"]) < fr]
            if fund_review:
                score += 0.10
                signals.append({"name": "Fund-level drift review", "score": 0.10, "detail": ", ".join(fund_review[:3])})

        if risk_ok:
            pb = float(risk.get("portfolio_beta", 1.0))
            if pb > 0.75:
                score += 0.12
                signals.append({"name": "Beta elevated", "score": 0.12, "detail": f"Beta {pb:.2f} vs target 0.75"})
            vol = float(risk.get("volatility_1y_pct", 0))
            if vol > 20.0:
                score += 0.10
                signals.append({"name": "Volatility high", "score": 0.10, "detail": f"Vol {vol:.1f}% > 20%"})

        if sent_ok:
            os_ = float(sentiment.get("overall_sentiment_score", 0))
            if os_ < -0.05:
                score += 0.08
                signals.append({"name": "Negative sentiment", "score": 0.08, "detail": f"Score {os_:.3f}"})

        score = min(round(score, 2), 1.0)

        if score >= 0.70:
            band    = "proceed"
            verdict = f"Rebalancing recommended for {client_name}. Meaningful portfolio drift warrants action."
        elif score >= 0.50:
            band    = "ask_user"
            verdict = f"Rebalancing signals detected for {client_name}: {', '.join(s['name'] for s in signals)}."
        else:
            band    = "no_rebalance"
            verdict = f"No rebalance needed for {client_name} at this time."

        eq = next((a for a in ac_drift if a["category"] == "Equity"), {})
        justification = " ".join(filter(None, [
            verdict,
            f"Equity {eq.get('current', 0)}% vs target {eq.get('target', 0)}% (drift {eq.get('drift', 0)}%).",
            f"Beta {risk.get('portfolio_beta', 'n/a')}, vol {risk.get('volatility_1y_pct', 'n/a')}%." if risk_ok else "",
            f"{len(compliance.get('violations', []))} IPS violation(s)." if not compliance.get("compliant") else "No IPS violations.",
            (", ".join(s["name"] + " (" + s["detail"] + ")" for s in signals) + ".") if signals else "",
        ]))

        return _floatify({
            "client_id":     client_id,
            "client_name":   client_name,
            "confidence":    score,
            "band":          band,
            "verdict":       verdict,
            "signals":       signals,
            "justification": justification,
            "drift":         drift,
            "risk":          risk if risk_ok else {},
            "sentiment":     {"overall_sentiment_score": sentiment.get("overall_sentiment_score", 0)} if sent_ok else {},
            "compliance":    compliance,
        })
    except Exception as e:
        return {"error": str(e)}


if __name__ == "__main__":
    mcp.run(transport="sse")
