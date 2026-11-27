"""Fictional remittance test portals (Corvane Connect, Halden Pay). Proof of concept only."""
import base64, hmac, io, json, os, secrets, time, urllib.parse, urllib.request
from email.message import EmailMessage
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None, redirect_slashes=False)

USER_ID = os.environ.get("PORTAL_USER_ID", "")
HALDEN_PASSWORD = os.environ.get("HALDEN_PASSWORD", "")
OTP_SUBJECT = "Corvane Connect sign-in code"
OTP_TTL = 600
PORTALS = {
    "corvane": {"name": "Corvane Connect", "tag": "Distributor payments", "color": "#2f5d3a", "auth": "code", "fmt": "xlsx",
                "mailbox": "remadv90+us1010@gmail.com", "payer": "Summit Wholesale Drug", "method": "ACH",
                "payments": [{"id": "PMT-20261126-0417", "date": "2026-11-26", "amount": "2200.00", "currency": "USD",
                              "reference": "ACH-SWD-20261126", "invoice": "USA700991", "invoice_date": "2026-10-28"}]},
    "halden": {"name": "Halden Pay", "tag": "Provider payments and remittances", "color": "#5a2f63", "auth": "password", "fmt": "pdf",
               "mailbox": "remadv90+us1110@gmail.com", "payer": "Lakeview Medical Supply", "method": "EFT",
               "payments": [{"id": "LMS-883104", "date": "2026-11-26", "amount": "7800.00", "currency": "USD",
                             "reference": "EFT-LMS-883104", "invoice": "USA700880", "invoice_date": "2026-10-30"}]},
}
SESSIONS = {}   # sid -> {"portal":..., "exp":...}
PENDING = {}    # pid -> {"code":..., "exp":..., "tries":...}
OTP_LOG = []    # timestamps of sent codes (rate limit)
EVENTS = []     # recent activity for the status page (no secrets)


def log(msg):
    EVENTS.append(time.strftime("%H:%M:%S", time.gmtime()) + " UTC  " + msg)
    del EVENTS[:-40]


def wants_json(req: Request):
    return "application/json" in req.headers.get("accept", "") or "application/json" in req.headers.get("content-type", "")


async def read_fields(req: Request):
    if "application/json" in req.headers.get("content-type", ""):
        try:
            return dict(await req.json())
        except Exception:
            return {}
    form = await req.form()
    return {k: str(v) for k, v in form.items()}


def cookie(resp, name, value, max_age):
    resp.set_cookie(name, value, max_age=max_age, httponly=True, secure=True, samesite="none", path="/")


def session_ok(req: Request, portal):
    s = SESSIONS.get(req.cookies.get(portal + "_session", ""))
    return bool(s and s["portal"] == portal and s["exp"] > time.time())


# ---------- Gmail (code email written to the test mailbox) ----------
def gmail_configured():
    return all(os.environ.get(k) for k in ("GMAIL_CLIENT_ID", "GMAIL_CLIENT_SECRET", "GMAIL_REFRESH_TOKEN"))


def gmail_insert(subject, body, to):
    data = urllib.parse.urlencode({"client_id": os.environ["GMAIL_CLIENT_ID"], "client_secret": os.environ["GMAIL_CLIENT_SECRET"],
                                   "refresh_token": os.environ["GMAIL_REFRESH_TOKEN"], "grant_type": "refresh_token"}).encode()
    tok = json.load(urllib.request.urlopen(urllib.request.Request("https://oauth2.googleapis.com/token", data=data), timeout=15))["access_token"]
    m = EmailMessage()
    m["From"] = "Corvane Connect <no-reply@corvane-connect.example>"
    m["To"] = to
    m["Subject"] = subject
    m.set_content(body)
    payload = json.dumps({"raw": base64.urlsafe_b64encode(m.as_bytes()).decode(), "labelIds": ["INBOX", "UNREAD"]}).encode()
    r = urllib.request.Request("https://gmail.googleapis.com/gmail/v1/users/me/messages", data=payload,
                               headers={"Authorization": "Bearer " + tok, "Content-Type": "application/json"})
    urllib.request.urlopen(r, timeout=15)


# ---------- files ----------
def make_xlsx(p, pay):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    for row in (("Payer", p["payer"]), ("Payee", "Fictional Pharma Inc."), ("Payment date", pay["date"]), ("Payment reference", pay["reference"]),
                ("Total paid", float(pay["amount"])), ("Currency", pay["currency"])):
        ws.append(row)
    w2 = wb.create_sheet("Invoices")
    w2.append(["Invoice", "Invoice date", "Invoice amount", "Amount paid", "Deduction", "Reason"])
    w2.append([pay["invoice"], pay["invoice_date"], float(pay["amount"]), float(pay["amount"]), 0, ""])
    w2.append([])
    w2.append(["TEST DOCUMENT - fictional data"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def make_pdf(p, pay):
    from reportlab.lib.pagesizes import LETTER
    from reportlab.pdfgen import canvas
    b = io.BytesIO()
    c = canvas.Canvas(b, pagesize=LETTER)
    y = 720
    c.setFont("Helvetica-Bold", 16); c.drawString(60, y, "REMITTANCE ADVICE"); y -= 30
    c.setFont("Helvetica", 10)
    for t in ("Payer: " + p["payer"], "Payee: Fictional Pharma Inc.", "Payment date: " + pay["date"], "Payment reference: " + pay["reference"],
              "Payment method: " + p["method"]):
        c.drawString(60, y, t); y -= 15
    y -= 10; c.setFont("Helvetica-Bold", 10)
    for x, t in zip((60, 180, 300, 400), ("Invoice", "Invoice amount", "Amount paid", "Deduction")):
        c.drawString(x, y, t)
    y -= 16; c.setFont("Helvetica", 10)
    for x, t in zip((60, 180, 300, 400), (pay["invoice"], pay["amount"] + " USD", pay["amount"] + " USD", "0.00")):
        c.drawString(x, y, t)
    y -= 26; c.setFont("Helvetica-Bold", 11); c.drawString(60, y, "Total paid: " + pay["amount"] + " " + pay["currency"])
    y -= 40; c.setFont("Helvetica", 8); c.drawString(60, y, "TEST DOCUMENT - fictional data for a proof of concept, not a real payment.")
    c.save()
    return b.getvalue()


# ---------- HTML ----------
def page(p, title, inner, portal=None):
    color = p["color"] if p else "#1f3a4d"
    name = p["name"] if p else "Remittance test portals"
    tag = p["tag"] if p else "Proof of concept"
    home = f"/{portal}/" if portal else "/"
    return HTMLResponse(f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex,nofollow"><title>{title} | {name}</title><style>
*{{box-sizing:border-box}}body{{margin:0;font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;background:#f3f5f8;color:#18202b}}
header{{background:{color};color:#fff;padding:14px 20px;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}}
header a{{color:#fff;text-decoration:none;font-weight:600;font-size:1.15rem}}header small{{display:block;font-weight:400;font-size:.8rem;opacity:.85}}
.fict{{font:600 .68rem ui-monospace,Menlo,monospace;letter-spacing:.06em;text-transform:uppercase;border:1px solid #fff;border-radius:4px;padding:2px 7px}}
main{{max-width:860px;margin:28px auto;padding:0 16px}}.card{{background:#fff;border:1px solid #d6dce4;border-radius:10px;padding:22px;max-width:400px;margin:0 auto}}
.wide{{max-width:none}}h1{{font-size:1.3rem;margin:0 0 12px}}label{{display:block;font-size:.85rem;color:#5b6675;margin:10px 0 4px}}
input{{width:100%;font:inherit;padding:9px 10px;border:1px solid #d6dce4;border-radius:6px;background:#f7f9fb}}
button,.btn{{display:inline-block;margin-top:16px;font:inherit;font-weight:600;color:#fff;background:{color};border:0;border-radius:6px;padding:9px 16px;cursor:pointer;text-decoration:none}}
.btn.s{{margin:0;padding:4px 10px;font-size:.85rem}}.hint{{font-size:.82rem;color:#5b6675;margin-top:12px}}.err{{background:#fbe4e2;color:#b3261e;border-radius:6px;padding:8px 10px;font-size:.88rem;margin-bottom:8px}}
table{{border-collapse:collapse;width:100%;font-size:.9rem}}th,td{{text-align:left;padding:9px 10px;border-bottom:1px solid #d6dce4;white-space:nowrap}}
th{{font-size:.72rem;text-transform:uppercase;letter-spacing:.05em;color:#5b6675}}.num{{text-align:right;font-variant-numeric:tabular-nums}}.scroll{{overflow-x:auto}}
footer{{text-align:center;color:#5b6675;font-size:.78rem;margin:36px 16px}}pre{{background:#f7f9fb;border:1px solid #d6dce4;border-radius:8px;padding:12px;overflow-x:auto;font-size:.8rem}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:16px}}.tile{{background:#fff;border:1px solid #d6dce4;border-radius:10px;padding:18px}}
</style></head><body><header><a href="{home}">{name}<small>{tag}</small></a><span class="fict">Fictional test portal</span></header>
<main>{inner}</main><footer>Fictional portal for a proof of concept. Not affiliated with any real company or website. All names, invoices and amounts are invented.</footer>{FORM_JS}</body></html>""")


# Forms are sent as JSON by script: classic form posts and redirects stall behind some tunnels (dev tunnels).
FORM_JS = """<script>
// Each request is given 6 s and retried up to 4 times: requests through the tunnel stall now and then.
async function send(url,d){var last=null,retried=false;for(var i=0;i<4;i++){var c=new AbortController();var t=setTimeout(function(){c.abort()},6000);
try{var r=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json','Accept':'application/json'},body:JSON.stringify(d),credentials:'same-origin',signal:c.signal});
clearTimeout(t);var j=await r.json();if(r.status===429&&retried&&/just sent/.test(j.error||'')){return {status:'code_sent'}}return j}
catch(x){clearTimeout(t);last=x;retried=true}}throw last}
document.querySelectorAll('form[method=post]').forEach(function(f){f.addEventListener('submit',async function(ev){ev.preventDefault();
var d={};new FormData(f).forEach(function(v,k){d[k]=v});var b=f.querySelector('button');var label=b.textContent;b.disabled=true;b.textContent='Working...';
var e=f.parentNode.querySelector('.err');if(!e){e=document.createElement('div');e.className='err';f.parentNode.insertBefore(e,f)}e.style.display='none';
function show(m){e.textContent=m;e.style.display='block';b.disabled=false;b.textContent=label}
try{var j=await send(f.getAttribute('action'),d);var base=location.pathname.split('/')[1];
if(j.status==='code_sent'){location.href='/'+base+'/verify'}else if(j.status==='signed_in'){location.href='/'+base+'/payments'}else{show(j.error||'Request failed.')}}
catch(x){show('The portal did not answer after 4 attempts. Try again.')}})});
</script>"""


def err_html(msg):
    return f'<div class="err">{msg}</div>' if msg else ""


@app.get("/")
def home():
    tiles = "".join(f'<div class="tile"><h1>{p["name"]}</h1><div class="hint" style="margin:0 0 6px">{p["tag"]}. Sign-in: '
                    f'{"user ID and one-time code by email" if p["auth"] == "code" else "user ID and password"}. Remittance as {p["fmt"].upper()}.</div>'
                    f'<a class="btn" style="background:{p["color"]}" href="/{k}/">Open portal</a></div>' for k, p in PORTALS.items())
    return page(None, "Home", f'<div class="grid">{tiles}</div><p class="hint">Recent activity (no secrets): <a href="/activity">/activity</a></p>')


@app.get("/activity")
def activity():
    return page(None, "Activity", '<div class="card wide"><h1>Recent activity</h1><pre>' + ("\n".join(reversed(EVENTS)) or "Nothing yet.") + "</pre></div>")


@app.get("/healthz")
def healthz():
    return {"ok": True, "sign_in_configured": bool(USER_ID and HALDEN_PASSWORD), "code_email_configured": gmail_configured()}


@app.get("/{portal}")
@app.get("/{portal}/")
def signin_page(portal: str, e: str = ""):
    p = PORTALS.get(portal)
    if not p:
        return JSONResponse({"error": "not found"}, 404)
    pw = '<label for="password">Password</label><input id="password" name="password" type="password" autocomplete="off">' if p["auth"] == "password" else ""
    btn = "Send sign-in code" if p["auth"] == "code" else "Sign in"
    hint = "We email a one-time code to the address on file." if p["auth"] == "code" else "Use the demo credentials you were given."
    return page(p, "Sign in", f'<div class="card"><h1>Sign in</h1>{err_html(e)}<form method="post" action="/{portal}/signin">'
                f'<label for="user_id">User ID</label><input id="user_id" name="user_id" autocomplete="off">{pw}<button>{btn}</button></form><div class="hint">{hint}</div></div>', portal)


def fail(req, portal, msg, code, back):
    if wants_json(req):
        return JSONResponse({"error": msg}, code)
    return RedirectResponse(f"/{portal}/{back}?e=" + urllib.parse.quote(msg), 303)


@app.post("/{portal}/signin")
async def signin(portal: str, req: Request):
    p = PORTALS.get(portal)
    if not p:
        return JSONResponse({"error": "not found"}, 404)
    f = await read_fields(req)
    if not (USER_ID and HALDEN_PASSWORD):
        return fail(req, portal, "Sign-in is not configured yet.", 503, "")
    if not hmac.compare_digest(f.get("user_id", ""), USER_ID):
        log(f"{portal}: sign-in refused (unknown user ID)")
        return fail(req, portal, "Unknown user ID.", 401, "")
    if p["auth"] == "password":
        if not hmac.compare_digest(f.get("password", ""), HALDEN_PASSWORD):
            log(f"{portal}: sign-in refused (wrong password)")
            return fail(req, portal, "Wrong password.", 401, "")
        sid = secrets.token_urlsafe(24)
        SESSIONS[sid] = {"portal": portal, "exp": time.time() + 1800}
        log(f"{portal}: signed in")
        resp = JSONResponse({"status": "signed_in"}) if wants_json(req) else RedirectResponse(f"/{portal}/payments", 303)
        cookie(resp, portal + "_session", sid, 1800)
        return resp
    now = time.time()
    OTP_LOG[:] = [t for t in OTP_LOG if t > now - 86400]
    if OTP_LOG and OTP_LOG[-1] > now - 15:
        return fail(req, portal, "A code was just sent. Wait 15 seconds.", 429, "")
    if len(OTP_LOG) >= 60:
        return fail(req, portal, "Daily code limit reached.", 429, "")
    if not gmail_configured():
        return fail(req, portal, "Code email is not configured yet.", 503, "")
    code = f"{secrets.randbelow(1000000):06d}"
    try:
        gmail_insert(OTP_SUBJECT, f"Your Corvane Connect one-time code is {code}. It expires in 10 minutes.\n\nFictional test portal, proof of concept.", p["mailbox"])
    except Exception as ex:
        log(f"{portal}: code email failed ({type(ex).__name__})")
        return fail(req, portal, "Could not send the code email.", 502, "")
    OTP_LOG.append(now)
    pid = secrets.token_urlsafe(24)
    PENDING[pid] = {"code": code, "exp": now + OTP_TTL, "tries": 0}
    log(f"{portal}: code email sent (code ending ..{code[-2:]})")
    resp = JSONResponse({"status": "code_sent", "email_subject": OTP_SUBJECT}) if wants_json(req) else RedirectResponse(f"/{portal}/verify", 303)
    cookie(resp, portal + "_pending", pid, OTP_TTL)
    return resp


@app.get("/corvane/verify")
def verify_page(e: str = ""):
    p = PORTALS["corvane"]
    return page(p, "Verify", f'<div class="card"><h1>Enter your sign-in code</h1>{err_html(e)}<form method="post" action="/corvane/verify">'
                '<label for="code">6-digit code</label><input id="code" name="code" inputmode="numeric" maxlength="6" autocomplete="off" '
                'style="font-family:ui-monospace,Menlo,monospace;letter-spacing:.3em;font-size:1.15rem"><button>Verify</button></form>'
                '<div class="hint">We sent a code to the mailbox on file. It expires in 10 minutes.</div></div>', "corvane")


@app.post("/corvane/verify")
async def verify(req: Request):
    f = await read_fields(req)
    pend = PENDING.get(req.cookies.get("corvane_pending", ""))
    if not pend or pend["exp"] < time.time():
        return fail(req, "corvane", "No valid code request. Sign in again.", 401, "")
    pend["tries"] += 1
    if pend["tries"] > 5:
        PENDING.pop(req.cookies.get("corvane_pending", ""), None)
        return fail(req, "corvane", "Too many attempts. Sign in again.", 401, "")
    if not hmac.compare_digest(str(f.get("code", "")).strip(), pend["code"]):
        log("corvane: wrong code entered")
        return fail(req, "corvane", "That code is not valid.", 401, "verify")
    PENDING.pop(req.cookies.get("corvane_pending", ""), None)
    sid = secrets.token_urlsafe(24)
    SESSIONS[sid] = {"portal": "corvane", "exp": time.time() + 1800}
    log("corvane: code accepted, signed in")
    resp = JSONResponse({"status": "signed_in"}) if wants_json(req) else RedirectResponse("/corvane/payments", 303)
    cookie(resp, "corvane_session", sid, 1800)
    return resp


@app.get("/{portal}/payments")
def payments(portal: str, req: Request):
    p = PORTALS.get(portal)
    if not p:
        return JSONResponse({"error": "not found"}, 404)
    if not session_ok(req, portal):
        return JSONResponse({"error": "not signed in"}, 401) if wants_json(req) else RedirectResponse(f"/{portal}/", 303)
    if wants_json(req):
        log(f"{portal}: payments list read")
        return {"portal": portal, "payer": p["payer"], "payments": [dict(x, format=p["fmt"], download=f"/{portal}/payments/{x['id']}/remittance") for x in p["payments"]]}
    rows = "".join(f'<tr><td style="font-family:ui-monospace,Menlo,monospace">{x["id"]}</td><td>{x["date"]}</td><td>{p["payer"]}</td><td>{p["method"]}</td>'
                   f'<td class="num">{float(x["amount"]):,.2f} {x["currency"]}</td><td><a class="btn s" href="/{portal}/payments/{x["id"]}/remittance">Download {p["fmt"].upper()}</a></td></tr>' for x in p["payments"])
    return page(p, "Payments", f'<div class="card wide"><h1>Payments to Fictional Pharma Inc.</h1><div class="scroll"><table><thead><tr><th>Payment</th><th>Date</th><th>Payer</th><th>Method</th>'
                f'<th class="num">Amount</th><th>Remittance</th></tr></thead><tbody>{rows}</tbody></table></div><a class="hint" href="/{portal}/signout">Sign out</a></div>', portal)


@app.get("/{portal}/payments/{pid}/remittance")
def remittance(portal: str, pid: str, req: Request):
    p = PORTALS.get(portal)
    if not p:
        return JSONResponse({"error": "not found"}, 404)
    if not session_ok(req, portal):
        return JSONResponse({"error": "not signed in"}, 401)
    pay = next((x for x in p["payments"] if x["id"] == pid), None)
    if not pay:
        return JSONResponse({"error": "unknown payment"}, 404)
    log(f"{portal}: remittance {pid} downloaded")
    if p["fmt"] == "xlsx":
        return Response(make_xlsx(p, pay), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f'attachment; filename="Corvane_Remittance_{pid}.xlsx"'})
    return Response(make_pdf(p, pay), media_type="application/pdf", headers={"Content-Disposition": f'attachment; filename="HaldenPay_Remittance_{pid}.pdf"'})


@app.get("/{portal}/signout")
def signout(portal: str, req: Request):
    SESSIONS.pop(req.cookies.get(portal + "_session", ""), None)
    return RedirectResponse(f"/{portal}/", 303)
