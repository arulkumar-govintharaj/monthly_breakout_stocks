#!/usr/bin/env python3
"""
monthly_ato_trader.py — Zerodha ATO (Alert Triggers Order) trades for F&O
stocks that touch the PREVIOUS MONTH's high (long) or low (short).

Runs on the same static-IP server as ato_trader.py (HA52) and reuses its Kite
login / Alerts API helpers. The ~5 pm GitHub Actions scan commits
state/monthly_fno_signals.csv (stocks whose High >= PMH or Low <= PML today,
with the daily ATR(14)); this script picks it up from there.

Entry rules (one ATO per stock, 1 lot of futures, NRML, MARKET):

  Long  - closed above PMH            : BUY  when LTP <= PMH - 0.3%   (pullback)
        - touched PMH, closed below    : BUY  when LTP >= PMH          (re-break)
  Short - closed below PML            : SELL when LTP >= PML + 0.3%   (pullback)
        - touched PML, closed above    : SELL when LTP <= PML          (re-break)

  "LTP" is the stock's NSE price; the order goes to the futures contract
  (next month; in the last 2 trading days of the current contract, the month
  after that). Once placed an entry ATO is never modified. No new ATO for a
  stock that already has an untriggered entry ATO or an open position from
  this script, an open HA52 trade, or any futures you hold.

Risk check: ATR(14) x quantity must be <= MB_MAX_RISK (default Rs 14,500);
otherwise no ATO, the stock is listed in the email, and it is checked again
the next day.

Exits (created by `manage` once the entry has filled), on the stock price:
  stop-loss : entry level -/+ 1 x ATR     target : entry level +/- 2 x ATR
  (ATR as of the day the entry ATO was placed; long -/+, short +/-)
  Whichever fires first closes the trade; the other is deleted at the next
  5-minute check.

Expiry: 2 trading days before the expiry of a trade's own futures contract,
  expiry-warn  (morning) emails the pending entry ATOs and open positions;
  expiry-close (15:00)   deletes the still-pending entry ATOs and squares off
                         the still-open positions at market.

Commands (schedule in trader/crontab.example, times IST):
  place         17:32 Mon-Fri   create entry ATOs from today's signals
  manage        every 5 min     place exits after a fill, tidy closed trades
  expiry-warn   09:05 Mon-Fri   no-op unless a contract is 2 days from expiry
  expiry-close  15:00 Mon-Fri   no-op unless a contract is 2 days from expiry
  status / login
Add --dry-run to print what would happen without creating/deleting anything.
"""

import argparse
import datetime as dt
import html
import json
import os
import smtplib
import subprocess
import sys
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from ato_trader import (  # noqa: E402  (shared with the HA52 trader)
    DEFAULT_HOME, REPO, Alerts, fired, get_kite, held_futures, is_trading_day, log,
    net_qty, next_weekday, now_ist, pick_future)

TAG = "MB"                          # prefix on every alert/order from this script
PULLBACK_BUFFER = 0.003             # pullback entry = PMH - 0.3% / PML + 0.3%
SL_ATR, TGT_ATR = 1.0, 2.0          # stop = 1 x ATR, target = 2 x ATR (1:2)
EXPIRY_DAYS_BEFORE = 2              # expiry-warn / expiry-close run this many
                                    # trading days before the contract's expiry
DEFAULT_SIGNALS = REPO / "state" / "monthly_fno_signals.csv"
ACTIVE = ("entry_open", "entry_triggered", "exit_open")


# --------------------------------------------------------------------------
# State (monthly_trades.json, next to the HA52 trades.json)
# --------------------------------------------------------------------------
class State:
    def __init__(self, home: Path):
        home.mkdir(parents=True, exist_ok=True)
        self.path = home / "monthly_trades.json"
        self.data = (json.loads(self.path.read_text()) if self.path.exists()
                     else {"processed_sessions": [], "trades": []})

    def save(self):
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, indent=2, default=str))
        tmp.replace(self.path)

    @property
    def trades(self):
        return self.data["trades"]

    def active(self):
        return [t for t in self.trades if t["status"] in ACTIVE]


def ha52_open_symbols(home: Path) -> set:
    """Stocks with an open HA52 entry ATO / position (so the two scripts never
    trade the same stock at the same time)."""
    p = home / "trades.json"
    if not p.exists():
        return set()
    try:
        return {t["symbol"] for t in json.loads(p.read_text()).get("trades", [])
                if t.get("status") in ("entry_open", "entry_triggered", "sl_open")}
    except Exception:  # noqa: BLE001
        return set()


# --------------------------------------------------------------------------
# Signal rules
# --------------------------------------------------------------------------
def px(x: float) -> float:
    return round(float(x), 2)


def entry_plan(row) -> list:
    """Entry ATOs implied by one signal row. Usually 0 or 1 item; 2 only if the
    stock touched both PMH and PML on the same day."""
    close, high, low = float(row["Close"]), float(row["Today_High"]), float(row["Today_Low"])
    pmh, pml = float(row["Prev_Month_High"]), float(row["Prev_Month_Low"])
    plans = []
    if high >= pmh:
        if close >= pmh:
            plans.append(dict(side="LONG", case="pullback", op="<=",
                              level=px(pmh * (1 - PULLBACK_BUFFER)),
                              why=f"closed above PMH {pmh} -> buy at PMH - 0.3%"))
        else:
            plans.append(dict(side="LONG", case="re-break", op=">=", level=px(pmh),
                              why=f"touched PMH {pmh}, closed below -> buy at PMH"))
    if low <= pml:
        if close <= pml:
            plans.append(dict(side="SHORT", case="pullback", op=">=",
                              level=px(pml * (1 + PULLBACK_BUFFER)),
                              why=f"closed below PML {pml} -> sell at PML + 0.3%"))
        else:
            plans.append(dict(side="SHORT", case="re-break", op="<=", level=px(pml),
                              why=f"touched PML {pml}, closed above -> sell at PML"))
    return plans


def exit_levels(side: str, entry: float, atr: float):
    """(sl, sl_op, target, target_op) on the stock price."""
    if side == "LONG":
        return px(entry - SL_ATR * atr), "<=", px(entry + TGT_ATR * atr), ">="
    return px(entry + SL_ATR * atr), ">=", px(entry - TGT_ATR * atr), "<="


def entry_txn(side):
    return "BUY" if side == "LONG" else "SELL"


def exit_txn(side):
    return "SELL" if side == "LONG" else "BUY"


def is_filled(t, qty_now) -> bool:
    base = int(t.get("baseline_qty") or 0)
    return qty_now >= base + t["qty"] if t["side"] == "LONG" else qty_now <= base - t["qty"]


def is_flat(t, qty_now) -> bool:
    base = int(t.get("baseline_qty") or 0)
    return qty_now <= base if t["side"] == "LONG" else qty_now >= base


def order_item(fut, transaction_type, quantity):
    """One ATO basket item: futures MARKET order (Zerodha adds market protection)."""
    return {"type": "insert", "tradingsymbol": fut, "exchange": "NFO", "weight": 10000,
            "params": {"transaction_type": transaction_type, "product": "NRML",
                       "order_type": "MARKET", "validity": "DAY", "validity_ttl": 1,
                       "quantity": int(quantity), "price": 0, "trigger_price": 0,
                       "disclosed_quantity": 0, "last_price": 0, "variety": "regular",
                       "tags": [TAG], "squareoff": 0, "stoploss": 0,
                       "trailing_stoploss": 0, "iceberg_legs": 0,
                       "market_protection": -1}}


def days_to_expiry(expiry: str, today: dt.date) -> int:
    """Trading days (weekdays) from today up to the expiry day: Fri->Tue = 2."""
    return int(np.busday_count(today, dt.date.fromisoformat(str(expiry)[:10])))


# --------------------------------------------------------------------------
# Email
# --------------------------------------------------------------------------
def notify(subject: str, lines, html_body: str = "", dry_run: bool = False):
    user, pwd, to = (os.environ.get(k, "") for k in
                     ("EMAIL_USERNAME", "EMAIL_APP_PASSWORD", "EMAIL_TO"))
    body = "\n".join(lines)
    log(f"[NOTIFY] {subject}\n{body}")
    if not (user and pwd and to):
        return
    if html_body:
        msg = MIMEMultipart("alternative")
        msg.attach(MIMEText(body, "plain", "utf-8"))
        msg.attach(MIMEText(html_body, "html", "utf-8"))
    else:
        msg = MIMEText(body, "plain", "utf-8")
    msg["From"], msg["To"] = user, to
    msg["Subject"] = ("[DRY RUN] " if dry_run else "") + f"[MB ATO] {subject}"
    try:
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as s:
            s.starttls()
            s.login(user, pwd)
            s.sendmail(user, [r.strip() for r in to.split(",")], msg.as_string())
    except Exception as exc:  # noqa: BLE001
        log(f"[WARN] email failed: {exc}")


_TD = "padding:8px 10px;border-bottom:1px solid #e5e7eb;"


def _html_table(headers, rows, head_bg="#1e3a8a"):
    if not rows:
        return '<div style="font-size:13px;color:#6b7280;">None</div>'
    e = html.escape
    out = ['<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;'
           f'width:100%;font-size:13px;"><tr style="background:{head_bg};color:#fff;">'
           + "".join(f'<th style="padding:8px 10px;text-align:left;">{e(h)}</th>'
                     for h in headers) + "</tr>"]
    for r in rows:
        out.append("<tr>" + "".join(f'<td style="{_TD}">{e(str(c))}</td>' for c in r)
                   + "</tr>")
    out.append("</table>")
    return "".join(out)


def place_email_html(session, placed, risk_skipped, skipped, pending, max_risk, dry_run):
    def section(title, colour, inner):
        return (f'<div style="padding:16px 20px 6px;font-size:16px;font-weight:600;'
                f'color:{colour};">{title}</div><div style="padding:0 20px 12px;'
                f'overflow-x:auto;">{inner}</div>')

    return "".join([
        '<div style="padding:16px;background:#f3f5f9;font-family:Segoe UI,Arial,sans-serif;'
        'color:#1f2937;"><div style="max-width:980px;margin:0 auto;background:#fff;'
        'border:1px solid #e5e7eb;border-radius:8px;overflow:hidden;">',
        '<div style="background:#1e3a8a;color:#fff;padding:16px 20px;">'
        f'<div style="font-size:20px;font-weight:600;">Monthly breakout ATOs — {session}</div>'
        f'<div style="font-size:13px;opacity:.85;">{"Previewed" if dry_run else "Placed"} '
        f'{now_ist():%a %d %b %Y, %H:%M} IST · max risk/trade Rs {max_risk:,.0f}</div></div>',
        ('<div style="background:#fef9c3;color:#854d0e;padding:10px 20px;font-weight:600;">'
         'DRY RUN — nothing was placed in Kite</div>') if dry_run else "",
        section(f"Entry ATOs placed ({len(placed)})", "#065f46", _html_table(
            ["Stock", "Side", "Order", "Entry (stock LTP)", "SL", "Target", "ATR",
             "Risk Rs", "Rule"], placed)),
        section(f"Skipped — risk above Rs {max_risk:,.0f} ({len(risk_skipped)})", "#b91c1c",
                _html_table(["Stock", "Side", "Entry", "ATR", "Qty", "Risk Rs", "Contract"],
                            risk_skipped, "#b91c1c")),
        section(f"Skipped — other ({len(skipped)})", "#9a3412",
                _html_table(["Stock", "Reason"], skipped, "#c2410c")),
        section(f"Already open from this strategy ({len(pending)})", "#374151",
                _html_table(["Stock", "Status", "Since"], pending, "#4b5563")),
        '<div style="padding:12px 20px;background:#f9fafb;border-top:1px solid #e5e7eb;'
        'font-size:12px;color:#6b7280;">Entry ATOs stay open until they trigger (or the '
        'contract is 2 trading days from expiry). After a fill, stop-loss (1 x ATR) and '
        'target (2 x ATR) ATOs are created on the stock price.</div></div></div>',
    ])


# --------------------------------------------------------------------------
# Commands
# --------------------------------------------------------------------------
def cmd_place(args, state: State):
    if not args.no_pull:
        subprocess.run(["git", "-C", str(REPO), "pull", "-q", "--ff-only"], check=False)
    sig_path = Path(args.signals)
    if not sig_path.exists():
        notify("No signal file", [f"{sig_path} not found — did the 5 pm scan run?"])
        return
    sig = pd.read_csv(sig_path)
    today = now_ist().date()
    session = args.session or today.isoformat()
    if session in state.data["processed_sessions"] and not args.force:
        log(f"[INFO] Session {session} already processed — nothing to do.")
        return
    if sig.empty:
        log("[INFO] No PMH/PML touches today.")
        return
    if (sig["Session_Date"].astype(str) != session).all():
        notify("Signal file is stale",
               [f"{sig_path} is for {sig['Session_Date'].iloc[0]}, expected {session}.",
                "The 5 pm scan probably failed or has not committed yet. No ATOs placed."])
        return
    sig = sig[sig["Session_Date"].astype(str) == session]

    kite = get_kite(args.home)
    if not args.session and not is_trading_day(kite):
        log("[INFO] Not a trading day — skipping.")
        return
    alerts = Alerts(kite, args.dry_run)
    nfo = pd.DataFrame(kite.instruments("NFO"))
    mine = {t["symbol"]: t for t in state.active()}
    ha_open = ha52_open_symbols(args.home)
    held = held_futures(kite, nfo)
    fill_day = today if now_ist().time() < dt.time(15, 30) else next_weekday(today)

    placed, risk_skipped, skipped, pending, text = [], [], [], [], []
    for _, r in sig.iterrows():
        sym = r["Symbol"]
        if sym in mine:
            t = mine[sym]
            pending.append([sym, f"{t['side']} {t['status']}", t["created_at"][:10]])
            continue
        plans = entry_plan(r)
        if not plans:
            continue
        if len(plans) > 1:
            skipped.append([sym, "touched both PMH and PML today — ambiguous, no ATO"])
            continue
        p = plans[0]
        if sym in held:
            skipped.append([sym, f"you already hold futures ({', '.join(held[sym])})"])
            continue
        if sym in ha_open:
            skipped.append([sym, "open HA52 trade/ATO on this stock"])
            continue
        atr = r.get("ATR_14")
        if atr is None or pd.isna(atr) or float(atr) <= 0:
            skipped.append([sym, "no ATR(14) in the signal file"])
            continue
        atr = float(atr)
        fut = pick_future(nfo, sym, fill_day)
        if fut is None:
            skipped.append([sym, "no suitable futures contract found"])
            continue
        fut_sym, lot, expiry = fut
        qty = lot * args.lots
        risk = atr * qty
        sl, sl_op, tgt, tgt_op = exit_levels(p["side"], p["level"], atr)
        if risk > args.max_risk:
            risk_skipped.append([sym, p["side"], f"LTP {p['op']} {p['level']}", atr, qty,
                                 f"{risk:,.0f}", fut_sym])
            text.append(f"RISK SKIP {sym} {p['side']}: ATR {atr} x {qty} = Rs {risk:,.0f}")
            continue
        name = f"{TAG} ENTRY {sym} {session}"
        try:
            res = alerts.create_ato(name, sym, p["op"], p["level"],
                                    [order_item(fut_sym, entry_txn(p["side"]), qty)])
        except Exception as exc:  # noqa: BLE001
            reason = ("price already beyond the entry level — not chasing"
                      if "already met" in str(exc).lower() else f"ATO create failed — {exc}")
            skipped.append([sym, reason])
            continue
        trade = {
            "symbol": sym, "side": p["side"], "case": p["case"], "session": session,
            "future": fut_sym, "expiry": str(expiry), "qty": qty,
            "entry_op": p["op"], "entry_level": p["level"], "entry_rule": p["why"],
            "atr": atr, "sl_level": sl, "sl_op": sl_op, "tgt_level": tgt, "tgt_op": tgt_op,
            "pmh": float(r["Prev_Month_High"]), "pml": float(r["Prev_Month_Low"]),
            "baseline_qty": net_qty(kite, fut_sym) if not args.dry_run else 0,
            "entry_uuid": res["uuid"], "sl_uuid": None, "tgt_uuid": None,
            "status": "entry_open", "created_at": now_ist().isoformat(timespec="seconds"),
        }
        if not args.dry_run:
            state.trades.append(trade)
        placed.append([sym, p["side"], f"{entry_txn(p['side'])} {qty} {fut_sym}",
                       f"{p['op']} {p['level']}", f"{sl_op} {sl}", f"{tgt_op} {tgt}", atr,
                       f"{risk:,.0f}", p["why"]])
        text.append(f"{sym:<12} {p['side']:<5} {entry_txn(p['side'])} {qty} {fut_sym} when "
                    f"LTP {p['op']} {p['level']} | SL {sl_op} {sl}, target {tgt_op} {tgt} "
                    f"(ATR {atr}) | risk ~Rs {risk:,.0f}")

    for row in skipped:
        text.append(f"SKIP {row[0]}: {row[1]}")
    if not args.dry_run:
        state.data["processed_sessions"].append(session)
        state.save()
    if not (placed or risk_skipped or skipped):
        log(f"[INFO] Nothing new to place ({len(pending)} already open).")
        return
    subj = f"{len(placed)} entry ATOs {'would be ' if args.dry_run else ''}placed for {session}"
    if risk_skipped:
        subj += f" · {len(risk_skipped)} skipped (risk > Rs {args.max_risk:,.0f})"
    notify(subj, text or ["None"],
           html_body=place_email_html(session, placed, risk_skipped, skipped, pending,
                                      args.max_risk, args.dry_run),
           dry_run=args.dry_run)


def cmd_manage(args, state: State):
    active = state.active()
    if not active:
        return
    kite = get_kite(args.home)
    alerts = Alerts(kite, args.dry_run)
    changed = False
    for t in active:
        try:
            qty_now = net_qty(kite, t["future"])
            if t["status"] in ("entry_open", "entry_triggered"):
                entry_fired = fired(alerts.get(t["entry_uuid"]))
                if entry_fired and is_filled(t, qty_now):
                    _place_exits(kite, alerts, t, args.dry_run)
                    changed = True
                elif entry_fired and t["status"] == "entry_open":
                    t["status"], t["triggered_at"] = "entry_triggered", now_ist().isoformat()
                    changed = True
                elif t["status"] == "entry_triggered":
                    since = dt.datetime.fromisoformat(t["triggered_at"])
                    if now_ist() - since > dt.timedelta(minutes=15):
                        t["status"] = "entry_failed"
                        notify(f"Entry for {t['symbol']} triggered but no position",
                               [f"The {t['side']} ATO fired but no {t['future']} position "
                                "appeared — the order was probably rejected (margin, price "
                                "band). Check the Kite order book."])
                        changed = True
            elif t["status"] == "exit_open" and is_flat(t, qty_now):
                legs = {"stop-loss": t.get("sl_uuid"), "target": t.get("tgt_uuid")}
                hit, removed = [], []
                for leg, uuid in legs.items():
                    if not uuid:
                        continue
                    if fired(alerts.get(uuid)):
                        hit.append(leg)
                    else:
                        alerts.delete(uuid)
                        removed.append(leg)
                how = f"{' and '.join(hit)} hit" if hit else "closed manually"
                t.update(status="closed", closed_by=how,
                         closed_at=now_ist().isoformat(timespec="seconds"))
                notify(f"{t['symbol']} {t['side']} closed ({how})",
                       [f"{t['future']}: {how}.",
                        f"Deleted the open {' and '.join(removed)} ATO." if removed
                        else "No open exit ATOs left."])
                changed = True
        except Exception as exc:  # noqa: BLE001
            log(f"[WARN] {t['symbol']}: {exc}")
    if changed and not args.dry_run:
        state.save()


def _square_off(kite, t, dry_run):
    """Exit the trade's futures quantity at market."""
    if dry_run:
        log(f"[DRY-RUN] would {exit_txn(t['side'])} {t['qty']} {t['future']} at market")
        return "dry-run"
    return kite.place_order(variety="regular", exchange="NFO", tradingsymbol=t["future"],
                            transaction_type=exit_txn(t["side"]), quantity=int(t["qty"]),
                            product="NRML", order_type="MARKET", market_protection=-1,
                            tag=TAG)


def _place_exits(kite, alerts, t, dry_run):
    """After the entry fills: stop-loss ATO (1 x ATR) and target ATO (2 x ATR)."""
    sym, txn = t["symbol"], exit_txn(t["side"])
    t["filled_at"] = now_ist().isoformat(timespec="seconds")
    lines = [f"{t['side']} {t['qty']} {t['future']} (entry trigger {sym} LTP "
             f"{t['entry_op']} {t['entry_level']}, ATR {t['atr']})."]
    try:
        res = alerts.create_ato(f"{TAG} SL {sym} {t['session']}", sym, t["sl_op"],
                                t["sl_level"], [order_item(t["future"], txn, t["qty"])])
    except Exception as exc:  # noqa: BLE001
        if "already met" not in str(exc).lower():
            raise
        # Price is already through the stop: exit now instead of holding unprotected.
        oid = _square_off(kite, t, dry_run)
        t.update(status="closed", closed_by="stop already crossed at fill — squared off",
                 closed_at=now_ist().isoformat(timespec="seconds"))
        notify(f"{sym} {t['side']}: stop already crossed — squared off",
               lines + [f"{sym} was already beyond the stop {t['sl_level']} when the fill "
                        f"was seen, so the position was closed at market (order {oid})."])
        return
    t.update(sl_uuid=res["uuid"], status="exit_open")
    lines.append(f"Stop-loss ATO: {txn} when {sym} LTP {t['sl_op']} {t['sl_level']} "
                 "(entry -/+ 1 x ATR).")
    try:
        res = alerts.create_ato(f"{TAG} TGT {sym} {t['session']}", sym, t["tgt_op"],
                                t["tgt_level"], [order_item(t["future"], txn, t["qty"])])
        t["tgt_uuid"] = res["uuid"]
        lines.append(f"Target ATO: {txn} when {sym} LTP {t['tgt_op']} {t['tgt_level']} "
                     "(entry +/- 2 x ATR).")
    except Exception as exc:  # noqa: BLE001
        lines.append(f"WARNING: target ATO failed ({exc}) — set a target manually.")
    lines.append("Whichever fires first closes the trade; the other is deleted within 5 min.")
    notify(f"{t['side']} filled: {sym} — stop-loss and target placed", lines)


def _due_for_expiry(state: State):
    today = now_ist().date()
    return [t for t in state.active()
            if days_to_expiry(t["expiry"], today) == EXPIRY_DAYS_BEFORE]


def cmd_expiry_warn(args, state: State):
    due = _due_for_expiry(state)
    if not due:
        return
    kite = get_kite(args.home)
    if not is_trading_day(kite):
        return
    lines = [f"These trades use contracts expiring in {EXPIRY_DAYS_BEFORE} trading days.",
             "If you take no action, at 15:00 today pending entry ATOs are deleted and open "
             "positions are squared off at market.", ""]
    for t in due:
        what = ("open position" if t["status"] == "exit_open" else "pending entry ATO")
        lines.append(f"{t['symbol']:<12} {t['side']:<5} {t['qty']} {t['future']} "
                     f"(expiry {t['expiry']}) — {what}")
    notify(f"Expiry in {EXPIRY_DAYS_BEFORE} days: {len(due)} trades will be closed at 15:00",
           lines, dry_run=args.dry_run)


def cmd_expiry_close(args, state: State):
    due = _due_for_expiry(state)
    if not due:
        return
    kite = get_kite(args.home)
    if not is_trading_day(kite):
        return
    alerts = Alerts(kite, args.dry_run)
    done = []
    for t in due:
        sym = t["symbol"]
        try:
            if t["status"] in ("entry_open", "entry_triggered"):
                try:
                    a = alerts.get(t["entry_uuid"])
                except Exception:  # noqa: BLE001  (deleted by you)
                    a = None
                if a is not None and not fired(a):
                    alerts.delete(t["entry_uuid"])
                    t["status"] = "expired"
                    done.append(f"{sym}: pending entry ATO deleted")
                elif a is None:
                    t["status"] = "cancelled"
                    done.append(f"{sym}: entry ATO already removed — marked cancelled")
                # an entry that fired just now is left to `manage`
            elif t["status"] == "exit_open":
                if is_flat(t, net_qty(kite, t["future"])):
                    continue  # already closed (by you or an exit) — `manage` tidies it
                for uuid in (t.get("sl_uuid"), t.get("tgt_uuid")):
                    if uuid:
                        try:
                            alerts.delete(uuid)
                        except Exception as exc:  # noqa: BLE001
                            log(f"[WARN] {sym}: could not delete exit ATO {uuid}: {exc}")
                oid = _square_off(kite, t, args.dry_run)
                t.update(status="closed", closed_by="expiry square-off",
                         closed_at=now_ist().isoformat(timespec="seconds"))
                done.append(f"{sym}: {exit_txn(t['side'])} {t['qty']} {t['future']} at "
                            f"market (order {oid}); exit ATOs deleted")
        except Exception as exc:  # noqa: BLE001
            done.append(f"{sym}: FAILED — {exc} — close it manually")
    if not args.dry_run:
        state.save()
    if done:
        notify(f"Expiry clean-up: {len(done)} actions", done, dry_run=args.dry_run)


def cmd_status(args, state: State):
    if not state.trades:
        print("No trades tracked yet.")
        return
    df = pd.DataFrame(state.trades)
    cols = ["session", "symbol", "side", "future", "qty", "entry_op", "entry_level",
            "sl_level", "tgt_level", "atr", "status"]
    print(df[[c for c in cols if c in df]].to_string(index=False))


def main():
    p = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    p.add_argument("command", choices=["place", "manage", "expiry-warn", "expiry-close",
                                        "status", "login"])
    p.add_argument("--dry-run", action="store_true", help="Print actions; change nothing.")
    p.add_argument("--signals", default=str(DEFAULT_SIGNALS))
    p.add_argument("--home", type=Path, default=DEFAULT_HOME,
                   help="Folder for monthly_trades.json and the cached token "
                        "(default: ~/.ha_trader, shared with HA52)")
    p.add_argument("--lots", type=int, default=int(os.environ.get("MB_LOTS", "1")))
    p.add_argument("--max-risk", type=float,
                   default=float(os.environ.get("MB_MAX_RISK", "14500")),
                   help="Max ATR x quantity per trade in Rs (default 14500)")
    p.add_argument("--session", help="Signal date YYYY-MM-DD to process (testing/back-fill)")
    p.add_argument("--force", action="store_true", help="Re-process an already done session")
    p.add_argument("--no-pull", action="store_true", help="Don't git pull before placing")
    args = p.parse_args()
    state = State(args.home)
    if args.command == "login":
        print("Logged in:", get_kite(args.home).profile()["user_name"])
        return
    cmds = {"place": cmd_place, "manage": cmd_manage, "expiry-warn": cmd_expiry_warn,
            "expiry-close": cmd_expiry_close, "status": cmd_status}
    try:
        cmds[args.command](args, state)
    except Exception as exc:  # noqa: BLE001
        alert_failure(args, exc)
        raise


def alert_failure(args, exc: Exception):
    """Email when a scheduled run crashes; at most once per command per day."""
    if args.dry_run or args.command == "status":
        return
    flag = args.home / f"mb-failed-{args.command}-{now_ist().date().isoformat()}"
    if flag.exists():
        return
    flag.touch()
    what = {"place": "no entry ATOs were placed",
            "manage": "fills are NOT being checked and no stop-loss/target ATOs are being "
                      "placed or cleaned up",
            "expiry-warn": "the expiry warning was not sent",
            "expiry-close": "expiring ATOs/positions were NOT closed"}[args.command]
    notify(f"{args.command} FAILED at {now_ist():%H:%M} — action needed",
           [f"The '{args.command}' run failed, so {what}.",
            f"Error: {type(exc).__name__}: {exc}", "",
            "Check Kite and any open MB positions yourself until this is fixed.",
            "Log: ~/.ha_trader/logs/ on the server.",
            "(Only the first failure per command per day is emailed.)"])


if __name__ == "__main__":
    main()
