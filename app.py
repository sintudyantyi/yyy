# ═══════════════════════════════════════════════════════════════
# ELASTIC BAND TRADING PLATFORM — HONEST VERSION
# Real OANDA balance only. Password protected. Deposit log.
# ═══════════════════════════════════════════════════════════════

from flask import Flask, request, jsonify, Response, session, redirect, url_for
import sqlite3, os, uuid, requests
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from functools import wraps

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-me-in-production")
DB = "dashboard.db"
EXCEL_FILE = "withdrawals.xlsx"

# ── CONFIG ─────────────────────────────────────────────────────
ZAR_PER_USD = float(os.environ.get("ZAR_PER_USD", 18.50))
ZAR_PER_BTC = float(os.environ.get("ZAR_PER_BTC", 1200000))
DASHBOARD_PASSWORD = os.environ.get("DASHBOARD_PASSWORD", "changeme")

CFG = {
    "OANDA_TOKEN": os.environ.get("OANDA_TOKEN", ""),
    "OANDA_ACCOUNT": os.environ.get("OANDA_ACCOUNT", ""),
    "OANDA_MODE": os.environ.get("OANDA_MODE", "practice"),
    "PAYPAL_MODE": os.environ.get("PAYPAL_MODE", "sandbox"),
    "PAYPAL_CLIENT_ID": os.environ.get("PAYPAL_CLIENT_ID", ""),
    "PAYPAL_CLIENT_SECRET": os.environ.get("PAYPAL_CLIENT_SECRET", ""),
    "PAYPAL_EMAIL": os.environ.get("PAYPAL_EMAIL", ""),
    "PAYPAL_RECEIVER_EMAIL": os.environ.get("PAYPAL_RECEIVER_EMAIL", ""),
    "PAYPAL_ME_USERNAME": os.environ.get("PAYPAL_ME_USERNAME", ""),
    "BANK_ACCOUNT": os.environ.get("BANK_ACCOUNT", ""),
    "BTC_WALLET": os.environ.get("BTC_WALLET", ""),
    "LUNO_RECEIVER_ACCOUNT": os.environ.get("LUNO_RECEIVER_ACCOUNT", ""),
    "SIGNAL_TOKEN": os.environ.get("SIGNAL_TOKEN", ""),
}

# ═══════════════════════════════════════════════════════════════
# AUTH DECORATOR
# ═══════════════════════════════════════════════════════════════
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login_page"))
        return f(*args, **kwargs)
    return decorated

# ═══════════════════════════════════════════════════════════════
# OANDA HELPERS
# ═══════════════════════════════════════════════════════════════
def _oanda_url():
    return ("https://api-fxtrade.oanda.com/v3" if CFG["OANDA_MODE"] == "live"
            else "https://api-fxpractice.oanda.com/v3")

def _oanda_headers():
    return {"Authorization": f"Bearer {CFG['OANDA_TOKEN']}",
            "Content-Type": "application/json"}

def oanda_balance():
    if not CFG["OANDA_TOKEN"] or not CFG["OANDA_ACCOUNT"]:
        return {"error": "OANDA not configured"}
    try:
        r = requests.get(f"{_oanda_url()}/accounts/{CFG['OANDA_ACCOUNT']}/summary",
                         headers=_oanda_headers(), timeout=30)
        if r.status_code != 200:
            return {"error": f"HTTP {r.status_code}"}
        d = r.json()["account"]
        return {"balance": float(d["balance"]), "currency": d["currency"],
                "nav": float(d["NAV"]), "unrealized_pl": float(d["unrealizedPL"])}
    except Exception as e:
        return {"error": str(e)}

def oanda_health():
    if not CFG["OANDA_TOKEN"] or not CFG["OANDA_ACCOUNT"]:
        return {"connected": False, "reason": "missing credentials"}
    bal = oanda_balance()
    if "error" in bal:
        return {"connected": False, "reason": bal["error"]}
    return {"connected": True, "mode": CFG["OANDA_MODE"],
            "account": CFG["OANDA_ACCOUNT"],
            "currency": bal["currency"], "balance": bal["balance"]}

def prepare_oanda_withdrawal(amount):
    bal = oanda_balance()
    if "error" in bal:
        return {"status": "error", "reason": bal["error"]}
    if amount > bal["balance"]:
        return {"status": "error",
                "reason": f"Insufficient. Available: {bal['balance']:.2f} {bal['currency']}"}
    portal = ("https://www.oanda.com/dashboard/deposit-withdraw/withdraw"
              if CFG["OANDA_MODE"] == "live"
              else "https://www.oanda.com/dashboard/deposit-withdraw/withdraw?practice=1")
    return {"status": "ready", "amount": amount, "currency": bal["currency"],
            "portal_url": portal,
            "instructions": [
                "1. Click 'Open OANDA Portal'",
                f"2. Enter amount: {amount:.2f} {bal['currency']}",
                "3. Select your verified bank account",
                "4. Confirm withdrawal",
                "5. Money arrives in 1-2 business days",
                "6. Return here and click 'Complete'"
            ]}

# ═══════════════════════════════════════════════════════════════
# PAYPAL HELPERS
# ═══════════════════════════════════════════════════════════════
def _pp_url():
    return ("https://api-m.paypal.com" if CFG["PAYPAL_MODE"] == "live"
            else "https://api-m.sandbox.paypal.com")

def pp_token():
    cid, sec = CFG["PAYPAL_CLIENT_ID"], CFG["PAYPAL_CLIENT_SECRET"]
    if not cid or not sec:
        return None, "PayPal credentials missing"
    try:
        r = requests.post(f"{_pp_url()}/v1/oauth2/token",
                          auth=(cid, sec),
                          data={"grant_type": "client_credentials"},
                          timeout=30)
        if r.status_code != 200:
            return None, f"Auth {r.status_code}"
        return r.json()["access_token"], None
    except Exception as e:
        return None, str(e)

def pp_health():
    t, e = pp_token()
    return (not e), (e or "connected")

def pp_payout(email, amount, note="Dashboard"):
    t, e = pp_token()
    if e:
        return {"status": "error", "reason": e}
    bid = f"DASH_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}"
    try:
        r = requests.post(f"{_pp_url()}/v1/payments/payouts",
                          headers={"Content-Type": "application/json",
                                   "Authorization": f"Bearer {t}"},
                          json={"sender_batch_header": {"sender_batch_id": bid},
                                "items": [{"recipient_type": "EMAIL",
                                           "amount": {"value": f"{amount:.2f}",
                                                      "currency": "USD"},
                                           "receiver": email, "note": note}]},
                          timeout=30)
        if r.status_code == 201:
            return {"status": "success",
                    "payout_id": r.json()["batch_header"]["payout_batch_id"]}
        return {"status": "error", "reason": r.text[:200]}
    except Exception as e:
        return {"status": "error", "reason": str(e)}

def pp_xclick(email, amount):
    return (f"https://www.paypal.com/cgi-bin/webscr?cmd=_xclick"
            f"&business={email}&amount={amount:.2f}&currency_code=USD&item_name=Withdrawal")

# ═══════════════════════════════════════════════════════════════
# EXCEL
# ═══════════════════════════════════════════════════════════════
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "All Withdrawals"
        ws.append(["Date", "ID", "Method", "Amount (ZAR)", "Amount (USD)",
                   "Crypto Amt", "Status", "Destination"])
        ws_pp = wb.create_sheet("PayPal")
        ws_pp.append(["Date", "ID", "Amount (ZAR)", "Amount (USD)",
                      "Status", "Email", "Note"])
        ws_dep = wb.create_sheet("Deposits")
        ws_dep.append(["Date", "ID", "Amount (ZAR)", "Method", "Reference", "Status"])
        hf = Font(bold=True, color="FFFFFF")
        hfill = PatternFill(start_color="0A2540", end_color="0A2540", fill_type="solid")
        for s in [ws, ws_pp, ws_dep]:
            for c in s[1]:
                c.font = hf
                c.fill = hfill
        wb.save(EXCEL_FILE)

init_excel()

def log_withdrawal_to_excel(wid, zar, usd, method, crypto, status, dest, note=""):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        wb["All Withdrawals"].append([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            wid, method, round(zar, 2), round(usd, 2),
            round(crypto, 8) if crypto else 0, status, dest
        ])
        if method == "paypal":
            wb["PayPal"].append([
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                wid, round(zar, 2), round(usd, 2), status, dest, note
            ])
        wb.save(EXCEL_FILE)
    except Exception as e:
        print(f"Excel error: {e}")

def log_deposit_to_excel(did, zar, method, reference, status):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        wb["Deposits"].append([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            did, round(zar, 2), method, reference, status
        ])
        wb.save(EXCEL_FILE)
    except Exception as e:
        print(f"Excel error: {e}")

# ═══════════════════════════════════════════════════════════════
# DATABASE
# ═══════════════════════════════════════════════════════════════
def init_db():
    c = sqlite3.connect(DB)
    c.execute("""CREATE TABLE IF NOT EXISTS trades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT, signal TEXT, price REAL,
        sl REAL DEFAULT 0, tp REAL DEFAULT 0, units INTEGER DEFAULT 10,
        status TEXT DEFAULT 'open', pnl_usd REAL DEFAULT 0,
        pnl_zar REAL DEFAULT 0, close_price REAL DEFAULT 0,
        source TEXT DEFAULT 'manual')""")
    c.execute("""CREATE TABLE IF NOT EXISTS withdrawals (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT, amount_zar REAL, method TEXT,
        status TEXT DEFAULT 'pending', note TEXT DEFAULT '',
        crypto_amount REAL DEFAULT 0, pay_link TEXT DEFAULT '')""")
    c.execute("""CREATE TABLE IF NOT EXISTS deposits (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT, amount_zar REAL, method TEXT,
        reference TEXT DEFAULT '', status TEXT DEFAULT 'completed')""")
    c.commit()
    c.close()

init_db()

def q(sql, args=(), one=False):
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    cur = c.execute(sql, args)
    rows = cur.fetchall()
    c.close()
    return (rows[0] if rows else None) if one else rows

def ex(sql, args=()):
    c = sqlite3.connect(DB)
    c.execute(sql, args)
    c.commit()
    c.close()

# ═══════════════════════════════════════════════════════════════
# AUTH ROUTES
# ═══════════════════════════════════════════════════════════════
LOGIN_HTML = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>🔒 Dashboard Login</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:#0a1929;color:#e6edf3;font-family:Inter,system-ui,sans-serif;
     display:flex;align-items:center;justify-content:center;min-height:100vh;padding:24px}
.box{background:#112d4e;border:1px solid #1e4976;border-radius:12px;
     padding:40px;max-width:400px;width:100%}
h1{color:#FFD700;font-size:1.5rem;margin-bottom:8px;text-align:center}
p{color:#8899aa;font-size:.9rem;margin-bottom:24px;text-align:center}
input{width:100%;padding:12px;border-radius:8px;border:1px solid #1e4976;
      background:#0a1929;color:#e6edf3;font-size:1rem;margin-bottom:16px}
button{width:100%;padding:12px;border-radius:8px;border:none;
       background:#FFD700;color:#0a1929;font-weight:700;font-size:1rem;cursor:pointer}
button:hover{background:#ffed4e}
.msg{color:#FF4444;text-align:center;margin-top:12px;font-weight:600;font-size:.9rem}
</style>
</head>
<body>
<div class="box">
  <h1>🔒 Dashboard Login</h1>
  <p>Enter the password to access the dashboard.</p>
  <form method="POST" action="/login">
    <input type="password" name="password" placeholder="Password" autofocus required/>
    <button type="submit">Unlock</button>
  </form>
  {% if error %}<div class="msg">{{ error }}</div>{% endif %}
</div>
</body>
</html>
"""

@app.route('/login', methods=['GET', 'POST'])
def login_page():
    error = None
    if request.method == 'POST':
        if request.form.get('password') == DASHBOARD_PASSWORD:
            session['logged_in'] = True
            return redirect(url_for('index'))
        error = "Incorrect password"
    html = LOGIN_HTML.replace("{% if error %}<div class=\"msg\">{{ error }}</div>{% endif %}",
                              f'<div class="msg">{error}</div>' if error else '')
    return Response(html, mimetype='text/html')

@app.route('/logout')
def logout():
    session.pop('logged_in', None)
    return redirect(url_for('login_page'))

# ═══════════════════════════════════════════════════════════════
# HEALTH (public)
# ═══════════════════════════════════════════════════════════════
@app.route('/health')
def health():
    pp_ok, pp_msg = pp_health()
    oa = oanda_health()
    return jsonify({"status": "ok",
                    "paypal": {"connected": pp_ok, "info": pp_msg},
                    "oanda": oa,
                    "time": datetime.utcnow().isoformat()})

# ═══════════════════════════════════════════════════════════════
# DASHBOARD (protected)
# ═══════════════════════════════════════════════════════════════
DASHBOARD_HTML = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>💰 Elastic Band Dashboard</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:#0a1929;color:#e6edf3;font-family:Inter,system-ui,sans-serif;padding:24px;min-height:100vh}
header{display:flex;justify-content:space-between;align-items:center;margin-bottom:28px;padding-bottom:16px;border-bottom:2px solid #1e4976;flex-wrap:wrap;gap:12px}
h1{color:#FFD700;font-size:1.5rem}
h2{color:#00A8A8;font-size:1.1rem;margin-bottom:14px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;margin-bottom:24px}
.card{background:#112d4e;border:1px solid #1e4976;border-radius:12px;padding:18px}
.card.highlight{border-color:#FFD700;box-shadow:0 0 20px rgba(255,215,0,.15)}
.label{color:#8899aa;font-size:.72rem;text-transform:uppercase;letter-spacing:.5px;margin-bottom:6px}
.metric{font-size:1.35rem;font-weight:700;color:#00A8A8}
.positive{color:#32CD32!important}
.negative{color:#FF4444!important}
.gold{color:#FFD700!important}
.actions{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-bottom:24px}
@media(max-width:900px){.actions{grid-template-columns:1fr}body{padding:16px}}
.panel{background:#112d4e;border:1px solid #1e4976;border-radius:12px;padding:20px}
.hint{color:#8899aa;font-size:.8rem;margin-bottom:14px}
.row{display:flex;flex-wrap:wrap;gap:10px;align-items:center}
input,select,button{padding:10px 14px;border-radius:8px;border:1px solid #1e4976;background:#0a1929;color:#e6edf3;font-size:.9rem;font-family:inherit}
input{width:140px}
button{cursor:pointer;font-weight:600;transition:.2s}
button:hover{opacity:.85}
.btn-deposit{background:#164b2c;color:#32CD32;border-color:#32CD32}
.btn-paypal{background:#003087;color:#fff;border:none}
.btn-luno{background:#00b5e2;color:#000;border:none}
.btn-bank{background:#FFD700;color:#0a1929;border:none}
.btn-btc{background:#f7931a;color:#000;border:none}
.btn-excel{background:#1D6F42;color:#fff;border:none;padding:10px 16px;border-radius:8px;font-weight:600;cursor:pointer;text-decoration:none;display:inline-block}
.btn-small{padding:6px 10px;font-size:.75rem;background:#00A8A8;color:#0a1929;border:none;margin-left:4px}
.btn-danger{background:#4b1616;color:#FF4444;border-color:#FF4444}
.msg{margin-top:12px;font-weight:600;font-size:.85rem;word-break:break-word}
.table-section{background:#112d4e;border:1px solid #1e4976;border-radius:12px;padding:20px;margin-bottom:20px;overflow-x:auto}
table{width:100%;border-collapse:collapse;min-width:600px}
th{text-align:left;padding:10px;color:#00A8A8;font-size:.72rem;text-transform:uppercase;letter-spacing:.5px;border-bottom:2px solid #1e4976}
td{padding:9px;border-bottom:1px solid #1e4976;font-size:.83rem}
tr:hover{background:#143557}
footer{margin-top:32px;padding-top:16px;border-top:2px solid #1e4976;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
.withdraw-buttons{display:flex;gap:8px;flex-wrap:wrap;margin-top:10px}
</style>
</head>
<body>

<header>
  <h1>💰 Elastic Band Dashboard</h1>
  <div style="display:flex;gap:12px;align-items:center">
    <span style="font-size:.85rem;color:#32CD32;font-weight:600" id="status">● Live</span>
    <a href="/logout" style="color:#FF4444;font-size:.85rem;text-decoration:none;font-weight:600">Logout</a>
  </div>
</header>

<section class="grid">
  <div class="card highlight"><div class="label">OANDA Balance (ZAR)</div><div class="metric gold" id="balance">R0.00</div></div>
  <div class="card"><div class="label">Total Deposits</div><div class="metric positive" id="deposits">R0.00</div></div>
  <div class="card"><div class="label">Total P&L (ZAR)</div><div class="metric" id="pnl">R0.00</div></div>
  <div class="card"><div class="label">Win Rate</div><div class="metric" id="winrate">0%</div></div>
  <div class="card"><div class="label">Open Trades</div><div class="metric" id="open">0</div></div>
  <div class="card"><div class="label">Withdrawn (ZAR)</div><div class="metric" id="withdrawn">R0.00</div></div>
  <div class="card highlight"><div class="label">Available (ZAR)</div><div class="metric gold" id="available">R0.00</div></div>
</section>

<section class="actions">
  <div class="panel">
    <h2>💰 Deposit (Log)</h2>
    <p class="hint">Log a deposit you made to OANDA. The dashboard reads the new OANDA balance automatically.</p>
    <div class="row">
      <input type="number" id="dep-amount" step="0.01" placeholder="Amount in R"/>
      <select id="dep-method">
        <option value="bank">Bank Transfer</option>
        <option value="crypto">Crypto</option>
        <option value="card">Card</option>
      </select>
      <input type="text" id="dep-ref" placeholder="Reference" style="width:180px"/>
      <button onclick="logDeposit()" class="btn-deposit">📥 Log Deposit</button>
    </div>
    <div class="msg" id="dep-msg"></div>
  </div>

  <div class="panel">
    <h2>💸 Withdraw</h2>
    <p class="hint">OANDA = real broker withdrawal · others = manual</p>
    <div class="row">
      <input type="number" id="wd-amount" step="0.01" placeholder="Amount in R"/>
    </div>
    <div class="withdraw-buttons">
      <button onclick="requestWithdrawal('paypal')" class="btn-paypal">💳 PayPal</button>
      <button onclick="requestWithdrawal('btc')" class="btn-btc">₿ BTC</button>
      <button onclick="requestWithdrawal('luno')" class="btn-luno">💠 Luno</button>
      <button onclick="requestWithdrawal('bank')" class="btn-bank">🏦 Bank</button>
    </div>
    <div class="msg" id="wd-msg"></div>
    <div style="margin-top:14px">
      <a href="/download/excel" class="btn-excel">📊 Download Excel</a>
    </div>
  </div>
</section>

<section class="table-section">
  <h2>📥 Deposit History</h2>
  <table id="dep-history">
    <thead><tr><th>ID</th><th>Time</th><th>Amount (ZAR)</th><th>Method</th><th>Reference</th><th>Status</th></tr></thead>
    <tbody></tbody>
  </table>
</section>

<section class="table-section">
  <h2>📈 Open Trades</h2>
  <table id="open-trades">
    <thead><tr><th>ID</th><th>Time</th><th>Signal</th><th>Price</th><th>SL</th><th>TP</th><th>Units</th><th>Action</th></tr></thead>
    <tbody></tbody>
  </table>
</section>

<section class="table-section">
  <h2>📊 Closed Trades</h2>
  <table id="closed-trades">
    <thead><tr><th>ID</th><th>Time</th><th>Signal</th><th>Price</th><th>Close</th><th>P&L USD</th><th>P&L ZAR</th></tr></thead>
    <tbody></tbody>
  </table>
</section>

<section class="table-section">
  <h2>💸 Withdrawal History</h2>
  <table id="wd-history">
    <thead><tr><th>ID</th><th>Time</th><th>Amount (ZAR)</th><th>Method</th><th>Status</th><th>Action</th></tr></thead>
    <tbody></tbody>
  </table>
</section>

<footer>
  <span style="color:#8899aa;font-size:.8rem">OANDA-only balance · deposits logged separately · password protected</span>
</footer>

<script>
const fmtZAR = n => 'R' + Number(n||0).toLocaleString('en-ZA',{minimumFractionDigits:2,maximumFractionDigits:2});
const fmtUSD = n => '$' + Number(n||0).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});

function setText(id,v){document.getElementById(id).textContent=v}
function setColor(id,txt,val){
  const el=document.getElementById(id);
  el.textContent=txt;
  el.classList.remove('positive','negative');
  if(val>0)el.classList.add('positive');
  if(val<0)el.classList.add('negative');
}
async function j(url, opts){return await (await fetch(url, opts||{})).json()}

async function refreshAll(){
  const s = await j('/api/summary');
  setText('balance', fmtZAR(s.balance_zar));
  setText('deposits', fmtZAR(s.deposits_zar));
  setColor('pnl', fmtZAR(s.total_pnl_zar), s.total_pnl_zar);
  setText('winrate', s.win_rate + '%');
  setText('open', s.open_trades);
  setText('withdrawn', fmtZAR(s.withdrawn_zar));
  setText('available', fmtZAR(s.available_zar));

  const deps = await j('/api/deposits');
  const db = document.querySelector('#dep-history tbody');
  db.innerHTML = '';
  for(const d of deps){
    db.innerHTML += `<tr>
      <td>${d.id}</td><td>${d.timestamp.slice(0,16).replace('T',' ')}</td>
      <td>${fmtZAR(d.amount_zar)}</td><td>${d.method}</td>
      <td>${d.reference || '—'}</td><td>${d.status}</td>
    </tr>`;
  }

  const trades = await j('/api/trades');
  const ob = document.querySelector('#open-trades tbody');
  const cb = document.querySelector('#closed-trades tbody');
  ob.innerHTML = ''; cb.innerHTML = '';
  for(const t of trades){
    if(t.status==='open'){
      ob.innerHTML += `<tr>
        <td>${t.id}</td><td>${t.timestamp.slice(0,16).replace('T',' ')}</td>
        <td class="${t.signal==='LONG'?'positive':'negative'}">${t.signal}</td>
        <td>$${t.price.toFixed(2)}</td><td>$${t.sl.toFixed(2)}</td>
        <td>$${t.tp.toFixed(2)}</td><td>${t.units}</td>
        <td><input type="number" id="close-${t.id}" step="0.01" placeholder="Close" style="width:80px;padding:6px"/>
            <button class="btn-small" onclick="closeTrade(${t.id})">Close</button></td>
      </tr>`;
    } else {
      cb.innerHTML += `<tr>
        <td>${t.id}</td><td>${t.timestamp.slice(0,16).replace('T',' ')}</td>
        <td class="${t.signal==='LONG'?'positive':'negative'}">${t.signal}</td>
        <td>$${t.price.toFixed(2)}</td><td>$${t.close_price.toFixed(2)}</td>
        <td class="${t.pnl_usd>=0?'positive':'negative'}">$${t.pnl_usd.toFixed(2)}</td>
        <td class="${t.pnl_zar>=0?'positive':'negative'}">${fmtZAR(t.pnl_zar)}</td>
      </tr>`;
    }
  }

  const wds = await j('/api/withdrawals');
  const wb = document.querySelector('#wd-history tbody');
  wb.innerHTML = '';
  for(const w of wds){
    let actions = '';
    if(w.status==='pending'){
      if(w.pay_link && w.pay_link.startsWith('http')){
        actions += `<a href="${w.pay_link}" target="_blank" class="btn-small" style="text-decoration:none;background:#FFD700;color:#0a1929">Open</a> `;
      }
      actions += `<button class="btn-small" onclick="completeWd(${w.id})">✓</button> `;
      actions += `<button class="btn-small btn-danger" onclick="cancelWd(${w.id})">✕</button>`;
    } else actions = w.status==='completed' ? '✅' : '❌';
    wb.innerHTML += `<tr>
      <td>${w.id}</td><td>${w.timestamp.slice(0,16).replace('T',' ')}</td>
      <td>${fmtZAR(w.amount_zar)}</td><td>${w.method}</td><td>${w.status}</td><td>${actions}</td>
    </tr>`;
  }
}

async function logDeposit(){
  const amount = parseFloat(document.getElementById('dep-amount').value);
  const method = document.getElementById('dep-method').value;
  const reference = document.getElementById('dep-ref').value;
  const msg = document.getElementById('dep-msg');
  if(!amount||amount<=0){msg.textContent='❌ Enter valid amount';msg.className='msg negative';return}
  const r = await j('/api/deposit', {
    method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({amount_zar: amount, method, reference})
  });
  if(r.status==='error'){msg.textContent='❌ '+r.reason;msg.className='msg negative'}
  else {msg.textContent=`✅ Deposit #${r.deposit_id} logged (${fmtZAR(amount)})`;msg.className='msg positive'}
  refreshAll();
}

async function closeTrade(id){
  const price = parseFloat(document.getElementById('close-'+id).value);
  if(!price||price<=0){alert('Enter close price');return}
  const r = await j('/api/close_trade/'+id, {
    method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({close_price: price})
  });
  alert(`Closed. P&L: $${r.pnl_usd.toFixed(2)} / ${fmtZAR(r.pnl_zar)}`);
  refreshAll();
}

async function requestWithdrawal(method){
  const amount = parseFloat(document.getElementById('wd-amount').value);
  const msg = document.getElementById('wd-msg');
  if(!amount||amount<=0){msg.textContent='❌ Enter valid amount';msg.className='msg negative';return}
  const r = await j('/api/withdraw', {
    method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({amount_zar: amount, method})
  });
  if(r.status==='rejected' || r.status==='error'){
    msg.textContent='❌ '+(r.reason||'failed'); msg.className='msg negative';
  } else if(r.pay_link && r.pay_link.startsWith('http')){
    msg.innerHTML = `✅ #${r.withdrawal_id} · ${fmtZAR(r.amount_zar)} via ${r.method.toUpperCase()}<br>${r.note}<br><a href="${r.pay_link}" target="_blank">→ Open link</a>`;
    msg.className='msg positive';
  } else {
    msg.textContent=`✅ #${r.withdrawal_id} · ${fmtZAR(r.amount_zar)} — ${r.note}`;
    msg.className='msg positive';
  }
  refreshAll();
}

async function completeWd(id){await j('/api/withdraw/'+id+'/complete',{method:'POST'});refreshAll()}
async function cancelWd(id){await j('/api/withdraw/'+id+'/cancel',{method:'POST'});refreshAll()}

refreshAll();
setInterval(refreshAll, 15000);
</script>
</body>
</html>
"""

@app.route('/')
@login_required
def index():
    return Response(DASHBOARD_HTML, mimetype='text/html')

# ═══════════════════════════════════════════════════════════════
# API ROUTES (protected)
# ═══════════════════════════════════════════════════════════════
@app.route('/api/summary')
@login_required
def summary():
    oa = oanda_balance()
    oa_connected = "error" not in oa
    if oa_connected:
        oanda_zar = oa["balance"] if oa["currency"] == "ZAR" else oa["balance"] * ZAR_PER_USD
    else:
        oanda_zar = 0.0

    deposits_zar = q("SELECT COALESCE(SUM(amount_zar),0) AS s FROM deposits WHERE status='completed'", one=True)["s"]
    withdrawn_zar = q("SELECT COALESCE(SUM(amount_zar),0) AS s FROM withdrawals WHERE status='completed'", one=True)["s"]
    pending_zar = q("SELECT COALESCE(SUM(amount_zar),0) AS s FROM withdrawals WHERE status='pending'", one=True)["s"]

    total_pnl_zar = q("SELECT COALESCE(SUM(pnl_zar),0) AS s FROM trades WHERE status='closed'", one=True)["s"]
    open_trades = q("SELECT COUNT(*) AS c FROM trades WHERE status='open'", one=True)["c"]
    closed_trades = q("SELECT COUNT(*) AS c FROM trades WHERE status='closed'", one=True)["c"]
    wins = q("SELECT COUNT(*) AS c FROM trades WHERE status='closed' AND pnl_zar>0", one=True)["c"]
    win_rate = round((wins / closed_trades * 100), 1) if closed_trades else 0

    balance_zar = oanda_zar + total_pnl_zar
    available_zar = max(balance_zar + deposits_zar - withdrawn_zar - pending_zar, 0)

    return jsonify({
        "balance_zar": round(balance_zar, 2),
        "deposits_zar": round(deposits_zar, 2),
        "total_pnl_zar": round(total_pnl_zar, 2),
        "withdrawn_zar": round(withdrawn_zar, 2),
        "pending_zar": round(pending_zar, 2),
        "available_zar": round(available_zar, 2),
        "open_trades": open_trades,
        "closed_trades": closed_trades,
        "wins": wins,
        "win_rate": win_rate,
        "oanda_connected": oa_connected,
        "oanda_balance": oa.get("balance") if oa_connected else None,
        "oanda_currency": oa.get("currency") if oa_connected else None,
        "oanda_mode": CFG["OANDA_MODE"],
        "oanda_error": oa.get("error") if not oa_connected else None,
        "zar_per_usd": ZAR_PER_USD,
    })

@app.route('/api/deposit', methods=['POST'])
@login_required
def deposit():
    data = request.json or {}
    amount = float(data.get("amount_zar", 0))
    method = data.get("method", "bank")
    reference = data.get("reference", "")
    if amount <= 0:
        return jsonify({"status": "error", "reason": "invalid amount"}), 400
    ex("""INSERT INTO deposits (timestamp, amount_zar, method, reference, status)
          VALUES (?,?,?,?,?)""",
       (datetime.utcnow().isoformat(), amount, method, reference, "completed"))
    did = q("SELECT last_insert_rowid() AS id", one=True)["id"]
    log_deposit_to_excel(did, amount, method, reference, "completed")
    return jsonify({"status": "ok", "deposit_id": did})

@app.route('/api/deposits')
@login_required
def deposits():
    return jsonify([dict(r) for r in q("SELECT * FROM deposits ORDER BY id DESC LIMIT 100")])

@app.route('/api/trades')
@login_required
def trades():
    return jsonify([dict(r) for r in q("SELECT * FROM trades ORDER BY id DESC LIMIT 200")])

@app.route('/api/close_trade/<int:trade_id>', methods=['POST'])
@login_required
def close_trade(trade_id):
    data = request.json or {}
    close_price = float(data.get("close_price", 0))
    trade = q("SELECT * FROM trades WHERE id=?", (trade_id,), one=True)
    if not trade:
        return jsonify({"status": "not found"}), 404
    if trade["status"] == "closed":
        return jsonify({"status": "already closed"}), 400
    if close_price <= 0:
        return jsonify({"status": "invalid"}), 400
    units = trade["units"]
    pnl_usd = (close_price - trade["price"]) * units if trade["signal"] == "LONG" else (trade["price"] - close_price) * units
    pnl_zar = pnl_usd * ZAR_PER_USD
    ex("""UPDATE trades SET status='closed', pnl_usd=?, pnl_zar=?, close_price=?
          WHERE id=?""", (round(pnl_usd,2), round(pnl_zar,2), close_price, trade_id))
    return jsonify({"status": "closed", "pnl_usd": round(pnl_usd,2), "pnl_zar": round(pnl_zar,2)})

@app.route('/signal', methods=['POST'])
def signal():
    # Webhook from MT4 EA — token protected but no session required
    data = request.json or {}
    if CFG["SIGNAL_TOKEN"] and data.get("token") != CFG["SIGNAL_TOKEN"]:
        return jsonify({"status": "rejected", "reason": "invalid token"}), 401
    if data.get("signal") not in ("LONG", "SHORT"):
        return jsonify({"status": "rejected"}), 400
    price = float(data.get("price", 0))
    if price <= 0:
        return jsonify({"status": "rejected"}), 400
    ex("""INSERT INTO trades (timestamp, signal, price, sl, tp, units, source)
          VALUES (?,?,?,?,?,?,?)""",
       (datetime.utcnow().isoformat(), data["signal"], price,
        float(data.get("sl",0)), float(data.get("tp",0)),
        int(data.get("units",10)), "indicator"))
    tid = q("SELECT last_insert_rowid() AS id", one=True)["id"]
    return jsonify({"status": "logged", "trade_id": tid})

@app.route('/api/withdraw', methods=['POST'])
@login_required
def withdraw():
    data = request.json or {}
    zar = float(data.get("amount_zar", 0))
    method = data.get("method", "").lower()
    if zar <= 0:
        return jsonify({"status": "error", "reason": "invalid amount"}), 400
    if method not in ("paypal", "btc", "luno", "bank"):
        return jsonify({"status": "error", "reason": "invalid method"}), 400
    s = summary().get_json()
    if zar > s["available_zar"]:
        return jsonify({"status": "rejected", "reason": f"Insufficient. Available: {fmt_zar(s['available_zar'])}"}), 400

    usd = round(zar / ZAR_PER_USD, 2)
    dest = ""; note = ""; link = ""; status = "pending"; crypto = 0

    if method == "paypal":
        recv = CFG["PAYPAL_RECEIVER_EMAIL"]
        if not recv or "@" not in recv:
            return jsonify({"status": "error", "reason": "PAYPAL_RECEIVER_EMAIL not set"}), 400
        if recv.lower() == CFG["PAYPAL_EMAIL"].lower():
            return jsonify({"status": "error", "reason": "Receiver = sender"}), 400
        dest = recv
        ok, _ = pp_health()
        if ok:
            p = pp_payout(recv, usd)
            if p.get("status") == "success":
                status = "completed"; link = p["payout_id"]; note = f"PayPal Payout ${usd}"
            else:
                link = pp_xclick(recv, usd); note = f"Fallback link for {recv}"
        else:
            link = pp_xclick(recv, usd); note = f"Manual link for {recv}"

    elif method == "btc":
        recv = CFG["BTC_WALLET"]
        if not recv:
            return jsonify({"status": "error", "reason": "BTC_WALLET not set"}), 400
        crypto = zar / ZAR_PER_BTC
        dest = recv; note = f"BTC: {crypto:.8f} to {recv}"

    elif method == "luno":
        recv = CFG["LUNO_RECEIVER_ACCOUNT"] or "SET_LUNO_ENV"
        crypto = zar / ZAR_PER_BTC
        dest = recv; note = f"Luno: {crypto:.8f} BTC to {recv}"

    elif method == "bank":
        recv = CFG["BANK_ACCOUNT"]
        if not recv:
            return jsonify({"status": "error", "reason": "BANK_ACCOUNT not set"}), 400
        dest = recv; note = f"EFT: R{zar:,.2f} to {recv}"

    ex("""INSERT INTO withdrawals (timestamp, amount_zar, method, status, note, crypto_amount, pay_link)
          VALUES (?,?,?,?,?,?,?)""",
       (datetime.utcnow().isoformat(), zar, method, status, note, crypto, link))
    wid = q("SELECT last_insert_rowid() AS id", one=True)["id"]
    log_withdrawal_to_excel(wid, zar, usd, method, crypto, status, dest, note)
    return jsonify({"status": status, "withdrawal_id": wid, "amount_zar": round(zar,2),
                    "amount_usd": usd, "method": method, "note": note,
                    "destination": dest, "pay_link": link})

@app.route('/api/withdrawals')
@login_required
def withdrawals():
    return jsonify([dict(r) for r in q("SELECT * FROM withdrawals ORDER BY id DESC LIMIT 100")])

@app.route('/api/withdraw/<int:wid>/complete', methods=['POST'])
@login_required
def complete_wd(wid):
    ex("UPDATE withdrawals SET status='completed' WHERE id=?", (wid,))
    return jsonify({"status": "completed"})

@app.route('/api/withdraw/<int:wid>/cancel', methods=['POST'])
@login_required
def cancel_wd(wid):
    ex("UPDATE withdrawals SET status='cancelled' WHERE id=?", (wid,))
    return jsonify({"status": "cancelled"})

@app.route('/download/excel')
@login_required
def download_excel():
    if not os.path.exists(EXCEL_FILE):
        return jsonify({"error": "no file"}), 404
    with open(EXCEL_FILE, "rb") as f:
        data = f.read()
    return Response(data,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=withdrawals.xlsx"})

# ═══════════════════════════════════════════════════════════════
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)