#!/usr/bin/env python3
"""Turns jobs.csv into PDF invoices and email files. Nothing is ever sent.

Run:  python3 invoice.py
"""
import argparse, csv, html, io, json, re, subprocess, sys, tempfile, time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from decimal import Decimal
from email.message import EmailMessage
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

PAGE = """<!doctype html><meta charset="utf-8"><style>
@page{{size:A4;margin:22mm}} body{{font:14px Helvetica,Arial,sans-serif;color:#0F1B2D}}
h1{{font-size:30px;margin:0 0 28px}} .row{{display:flex;justify-content:space-between;gap:24px;margin-bottom:32px}}
.dim{{color:#5b6675}} table{{width:100%;border-collapse:collapse;margin-bottom:32px}}
th{{text-align:left;border-bottom:2px solid #0F1B2D;padding:8px 0}} td{{padding:14px 0;border-bottom:1px solid #d5dae0;vertical-align:top}}
.n{{text-align:right;white-space:nowrap;padding-left:24px}} .total{{font-size:20px;font-weight:bold}}
</style><h1>Invoice {no}</h1>
<div class="row"><div><b>{biz}</b><br>{addr}<br>{bizmail}</div><div><span class="dim">Bill to</span><br><b>{client}</b><br>{email}</div>
<div><span class="dim">Issued</span> {issued}<br><span class="dim">Due</span> {due}</div></div>
<table><tr><th>Description<th class="n">Amount</tr><tr><td>{desc}<td class="n">{amount}</tr>
<tr class="total"><td>Total due<td class="n">{amount}</tr></table><p class="dim">{pay}</p>"""


COLUMNS = ["invoice_no", "client", "email", "notes", "amount", "status", "due_date", "paid_date"]
# Harmless words the AI may add. Anything else that isn't in the notes gets flagged.
NEUTRAL = set("a an and the of for to on in with by at as from into via per each it its is was were be been "
              "including includes regarding about long completed complete done provided creation created".split())
SAME = {"hr": "hour", "hrs": "hour", "pic": "picture", "pics": "picture", "photo": "picture", "photos": "picture",
        "insta": "instagram", "dec": "december", "hmpg": "homepage", "re": "regarding", "wrote": "write",
        "written": "write", "fixd": "fix", "one": "1", "two": "2", "three": "3", "four": "4", "five": "5",
        "six": "6", "seven": "7", "eight": "8", "nine": "9", "ten": "10", "eleven": "11", "twelve": "12"}
PRICE = {"charge", "charged", "price", "priced", "cost", "costs", "fee", "paid", "total", "$", "\u20ac", "\u00a3"}


def words(text):
    text = re.sub(r"(\d)(?=[a-z])|\bx(?=\d)", r"\1 ", text.lower())
    return [SAME.get(w, w) for w in re.findall(r"[^\W_]+|[$\u20ac\u00a3]", text)]


def wording_problem(notes, text):
    """Spot words the AI added, and prices. It cannot spot facts the AI left out."""
    known, reply = words(notes), words(text)
    if PRICE & set(reply):
        return "mentions a price"
    if len(text.split()) > 20:
        return "is longer than 20 words"
    match = lambda w: w in NEUTRAL or any(
        w == k or (len(w) > 3 and len(k) > 2 and not w.isdigit() and w[:4] == k[:4]) or
        (len(k) == 3 and w.startswith(k)) for k in known)
    added = [w for w in reply if not match(w)]
    return "added: " + ", ".join(added) if added else ""


def read_rows(path):
    try:
        text = path.read_bytes().decode("utf-8-sig")
    except UnicodeDecodeError:
        sys.exit("Can't read the accents in %s. In Excel, save it as 'CSV UTF-8' and try again." % path.name)
    first = text.split("\n", 1)[0]
    rows = csv.DictReader(io.StringIO(text), delimiter=";" if first.count(";") > first.count(",") else ",")
    missing = [c for c in COLUMNS if c not in (rows.fieldnames or [])]
    if missing:
        sys.exit("%s is missing these columns: %s" % (path.name, ", ".join(missing)))
    return list(rows)


def read_date(text, extra):
    try:
        return date.fromisoformat(text)
    except ValueError:
        return datetime.strptime(text, extra).date() if extra else date.fromisoformat(text)


def read_job(row, extra_date=""):
    """Check one row. Returns (job, list of problems)."""
    job = {k: (v or "").strip() for k, v in row.items() if k}
    bad = []
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", job["invoice_no"]):
        bad.append("invoice number can only use letters, numbers, dots and dashes")
    if re.fullmatch(r"[$]?(\d+|\d{1,3}(,\d{3})+)(\.\d{1,2})?", job["amount"]):
        job["money"] = Decimal(job["amount"].replace(",", "").replace("$", ""))
        if job["money"] <= 0:
            bad.append("amount must be more than zero")
    else:
        bad.append("amount must look like 1200.50, got %r" % job["amount"])
    for f in ("due_date", "paid_date"):
        if job[f] or f == "due_date":
            try:
                job[f + "_d"] = read_date(job[f], extra_date)
            except ValueError:
                bad.append("%s must look like 2027-01-31, got %r" % (f, job[f]))
    if not job["client"]:
        bad.append("client is missing")
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", job["email"]):
        bad.append("email is missing or wrong: %r" % job["email"])
    return job, bad


def describe(notes):
    """Ask the AI for one description per note."""
    if not notes:
        return []
    tool, src = HERE / "ai/describe", HERE / "ai/describe.swift"
    if not tool.exists() or tool.stat().st_mtime < src.stat().st_mtime:
        subprocess.run(["swiftc", str(src), "-o", str(tool)], check=True, capture_output=True)
    r = subprocess.run([str(tool)], input=json.dumps(notes), capture_output=True, text=True, check=True)
    if r.stderr:
        print(r.stderr, file=sys.stderr)
    return json.loads(r.stdout)


def make_pdf(page, target):
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "invoice.html"
        src.write_text(page, encoding="utf-8")
        subprocess.run([CHROME, "--headless", "--disable-gpu", "--no-first-run", "--no-pdf-header-footer",
                        "--user-data-dir=" + tmp + "/profile", "--print-to-pdf=" + str(target), src.as_uri()],
                       check=True, capture_output=True, timeout=60)


def make_email(cfg, job, subject, body, target, pdf=None):
    m = EmailMessage()
    m["From"], m["To"], m["Subject"], m["X-Unsent"] = cfg["business_email"], job["email"], subject, "1"
    m.set_content(body)
    if pdf:
        m.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=pdf.name)
    target.write_bytes(m.as_bytes())


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--jobs", type=Path, default=HERE / "jobs.csv")
    ap.add_argument("--out", type=Path, default=HERE / "output")
    ap.add_argument("--today", type=date.fromisoformat, default=date.today())
    a = ap.parse_args()
    start = time.time()
    cfg = json.loads((HERE / "settings.json").read_text(encoding="utf-8"))
    for d in ("invoices", "emails", "reminders"):
        (a.out / d).mkdir(parents=True, exist_ok=True)
    memory = a.out / "done.json"
    done = json.loads(memory.read_text()) if memory.exists() else {"invoiced": {}, "reminded": {}}
    cash = lambda j: "%s%s" % (cfg["currency_symbol"], format(j["money"], ",.2f"))

    rows = [read_job(r, cfg.get("extra_date_format", "")) for r in read_rows(a.jobs)]
    count = Counter(j["invoice_no"].lower() for j, _ in rows)
    report, todo = [], []
    for job, bad in rows:
        no, status = job["invoice_no"], job["status"].lower()
        if count[no.lower()] > 1:
            bad.append("invoice number is used more than once")
        if status not in ("draft", "ready", "sent"):
            report.append((no, job["client"], "NEEDS REVIEW", "status must be Draft, Ready or Sent, got %r" % job["status"]))
        elif status == "sent" and bad and not job["paid_date"]:
            report.append((no, job["client"], "NEEDS REVIEW", "can't check for a reminder: " + "; ".join(bad)))
        elif status == "ready":
            if bad:
                report.append((no, job["client"], "NEEDS REVIEW", "; ".join(bad)))
            elif no in done["invoiced"]:
                report.append((no, job["client"], "Skipped", "already invoiced on " + done["invoiced"][no]))
            else:
                todo.append(job)
        elif status == "sent" and not bad and not job["paid_date"] and job["due_date_d"] < a.today:
            last = done["reminded"].get(no)
            if last and (a.today - date.fromisoformat(last)).days < cfg["days_between_reminders"]:
                report.append((no, job["client"], "Skipped", "reminder already written on " + last))
                continue
            make_email(cfg, job, "Reminder: invoice %s" % no,
                       "Hello,\n\nThis is a friendly reminder that invoice %s for %s was due on %s.\n"
                       "If you have already paid, please ignore this message.\n\nThank you,\n%s\n"
                       % (no, cash(job), job["due_date"], cfg["business_name"]), a.out / "reminders" / (no + ".eml"))
            done["reminded"][no] = a.today.isoformat()
            report.append((no, job["client"], "Reminder written", "due " + job["due_date"]))

    t = time.time()
    # A "description" column is optional. If you fill it in, your words are used and the AI is skipped.
    replies = iter(describe([j["notes"] for j in todo if not j.get("description")]))
    texts = [j.get("description") or next(replies) for j in todo]
    ai_time = time.time() - t

    def build(pair):
        job, text = pair
        no = job["invoice_no"]
        if "NEEDS REVIEW" in text.upper():
            return no, job["client"], "NEEDS REVIEW", "notes too vague: %r" % job["notes"]
        problem = "" if job.get("description") else wording_problem(job["notes"], text)
        if problem:
            return no, job["client"], "CHECK WORDING", "AI wrote %r (%s)" % (text, problem)
        e = html.escape
        pdf = a.out / "invoices" / (no + ".pdf")
        make_pdf(PAGE.format(no=e(no), biz=e(cfg["business_name"]), addr=e(cfg["business_address"]),
                             bizmail=e(cfg["business_email"]), client=e(job["client"]), email=e(job["email"]),
                             issued=a.today, due=job["due_date"], desc=e(text), amount=e(cash(job)),
                             pay=e(cfg["payment_details"])), pdf)
        make_email(cfg, job, "Invoice %s from %s" % (no, cfg["business_name"]),
                   "Hello,\n\nPlease find invoice %s for %s attached. It is due on %s.\n\nThank you,\n%s\n"
                   % (no, cash(job), job["due_date"], cfg["business_name"]), a.out / "emails" / (no + ".eml"), pdf)
        return no, job["client"], "Invoice made", text

    def safe_build(pair):
        try:
            return build(pair)
        except Exception as err:  # one bad job must not stop the others
            return pair[0]["invoice_no"], pair[0]["client"], "FAILED", str(err)

    with ThreadPoolExecutor(3) as pool:
        made = list(pool.map(safe_build, zip(todo, texts)))
    for r in made:
        if r[2] == "Invoice made":
            done["invoiced"][r[0]] = a.today.isoformat()
    memory.write_text(json.dumps(done, indent=1))
    report += made
    with open(a.out / "report.csv", "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([("invoice_no", "client", "result", "detail")] + report)
    for r in report:
        print("%-9s %-20s %-17s %s" % r)
    print("\n%d invoices made, %d jobs need you, %.1f seconds (AI %.1f). Nothing was sent." % (
        sum(r[2] == "Invoice made" for r in made),
        sum(r[2] in ("NEEDS REVIEW", "CHECK WORDING", "FAILED") for r in report), time.time() - start, ai_time))


if __name__ == "__main__":
    main()
