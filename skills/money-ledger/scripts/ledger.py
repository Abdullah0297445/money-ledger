# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl", "pdfplumber", "reportlab"]
# ///
"""Money ledger: the fixed logic. Same input, same decisions, every run.
It holds no rules about anyone's life: what a bank line means is learned from the lines already recorded.

  ledger.py setup  OWNER CURRENCY LIMIT TIME_ZONE LOCALE   the updates that turn a blank Sheet into a ledger
  ledger.py extract FILE "Account" in-1.json               read a PDF, CSV or Excel statement without any help, or say why not
  ledger.py balance statement.json ...                     does each statement add up?
  ledger.py names  LEDGER.xlsx names.json in.json ...      mark who is at the other end of each line; prints the lines that still need reading
  ledger.py check  LEDGER.xlsx plan.json in.json ...       decide what is automatic, to confirm, or to ask; prints a summary
  ledger.py list   LEDGER.xlsx plan.json                   every item of a plan, one line each
  ledger.py rows   LEDGER.xlsx plan.json answers.json write.json   turn the plan and the answers into edits to send
  ledger.py written LEDGER.xlsx write.json                 did every edit arrive exactly as meant?
  ledger.py verify LEDGER.xlsx                             recalculate everything and compare with the sheet
  ledger.py prices LEDGER.xlsx 2027-01-31                  what is held on a day, and how old its price is
  ledger.py find   LEDGER.xlsx "words or amount"           transactions that match, with their row numbers
  ledger.py page   LEDGER.xlsx 2027-01 out.pdf             printable page for one month
  ledger.py person LEDGER.xlsx "Name" out.pdf              statement for one person, without private details
"""
import datetime as dt, json, math, re, statistics, sys
from collections import Counter, defaultdict

OPENING = "Opening balance"
DAYS = 3            # two sides of one move, or a message and its bank line, lie at most this far apart
HISTORY = 3         # how many of the latest examples count
UNUSUAL = 3         # times the usual amount
# what a transaction is, without a category and with one. A category says that it was spent, so no person owes it
MEANING = {("Mine", "Mine"): ("Moved", "Moved"), ("Mine", "Outside"): ("Spending", "Spending"), ("Mine", "Person"): ("Paid to person", "Spending"),
           ("Person", "Mine"): ("Received from person", "Refund"), ("Person", "Outside"): ("Paid for me", "Paid for me"), ("Person", "Person"): ("Between people", "Paid for me"),
           ("Outside", "Mine"): ("Refund", "Refund")}
SPENT = ("Spending", "Paid for me", "Refund")

# ---------- reading ----------
def day(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    return dt.date.fromisoformat(str(v)[:10])

def parse_shares(text):
    """'Alex 1/2, Sam 1/4' -> {'Alex': .5, 'Sam': .25}. Whoever is not named is the owner's part."""
    out = {}
    for piece in [p.strip() for p in str(text or "").split(",") if p.strip()]:
        m = re.fullmatch(r"(.+?) (\d+)(?:/(\d+))?", piece)
        if not m or m.group(3) == "0": raise ValueError(f"can't read the share '{piece}'")
        out[m.group(1)] = out.get(m.group(1), 0) + int(m.group(2)) / int(m.group(3) or 1)
    if sum(out.values()) > 1.0001: raise ValueError(f"shares add up to more than the whole: {text}")
    return out

def cents(x):
    """Half a cent rounds up, as the sheet's ROUND does."""
    return math.copysign(math.floor(abs(x) * 100 + 0.5 + 1e-7) / 100, x)

class Ledger:
    def __init__(self, path):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        self.wb = wb
        s = {str(r[0]).strip(): r[1] for r in wb["Settings"].iter_rows(min_row=2, max_col=2, values_only=True) if r[0]}
        self.owner, self.cur, self.limit = s.get("Owner") or "Me", s.get("Currency") or "", float(s.get("Always check above") or 0)
        self.categories = [r[0] for r in wb["Settings"].iter_rows(min_row=2, min_col=5, max_col=5, values_only=True) if r[0]]
        self.parties, self.last_party = {}, 1
        for i, r in enumerate(wb["Parties"].iter_rows(min_row=2, max_col=3, values_only=True), 2):
            if r[0]:
                self.parties[str(r[0])] = {"kind": r[1], "unit": str(r[2] or "").strip() or None, "row": i}
                self.last_party = i
        self.tx, self.last_tx = [], 1
        for i, r in enumerate(wb["Transactions"].iter_rows(min_row=2, max_col=9, values_only=True), 2):
            if any(v is not None for v in r[:4]):
                self.last_tx = i
                if None in r[:4]: raise SystemExit(f"Transactions row {i} isn't finished. Complete or clear it first.")
                self.tx.append({"row": i, "date": day(r[0]), "source": str(r[1]), "sink": str(r[2]), "amount": float(r[3]),
                                "quantity": None if r[4] is None else float(r[4]), "category": r[5] or "", "shares": r[6] or "", "text": str(r[7] or ""), "recorded": r[8] or ""})
        self.prices, self.last_price = [], 1
        for i, r in enumerate(wb["Prices"].iter_rows(min_row=2, max_col=3, values_only=True), 2):
            if r[0] and r[1] and r[2] is not None: self.prices.append((day(r[0]), str(r[1]), float(r[2]))); self.last_price = i

    def kind(self, name): return (self.parties.get(name) or {}).get("kind")

    def unit(self, name):
        """What an own party is counted in, if not in the ledger's currency: ounce, shares, USD."""
        p = self.parties.get(name) or {}
        return p.get("unit") if p.get("kind") == "Mine" else None

    def measure(self, t, name): return (t["quantity"] or 0) if self.unit(name) else t["amount"]

    def meaning(self, t):
        if t["category"] == OPENING: return OPENING
        k = (self.kind(t["source"]), self.kind(t["sink"]))
        if t["category"] == "Income" and k != ("Mine", "Mine"): return "Income" if k[1] == "Mine" and k in MEANING else ""
        return MEANING.get(k, ("", ""))[bool(t["category"])]

    def mine_part(self, t):
        """What this transaction adds to the owner's own spending."""
        m = self.meaning(t)
        if m not in SPENT: return 0.0
        others = sum(cents(t["amount"] * part) for part in parse_shares(t["shares"]).values())
        return round(t["amount"] - others, 2) * (-1 if m == "Refund" else 1)  # the owner has what the others leave, so the parts always add up

    def effect(self, t, name):
        """How this transaction changes one party's balance, in its own unit. For a person, plus means they owe the owner more."""
        if self.unit(name): return ((t["quantity"] or 0) if t["sink"] == name else 0) - ((t["quantity"] or 0) if t["source"] == name else 0)
        m, person = self.meaning(t), self.kind(name) == "Person"
        took = t["sink"] == name and not (person and m in ("Spending", "Paid for me"))  # what was spent on someone, or came from them as income, isn't owed
        gave = t["source"] == name and not (person and m in ("Income", "Refund"))
        part = parse_shares(t["shares"]).get(name, 0)
        return round(t["amount"] * (took - gave) + cents(t["amount"] * part) * (-1 if m == "Refund" else 1), 2)

    def balance(self, name, upto=None): return round(sum(self.effect(t, name) for t in self.tx if not upto or t["date"] <= upto), 6 if self.unit(name) else 2)

    def holding(self, name, upto=None):
        """Quantity held, what it cost, and the gain on what was sold. First bought, first sold."""
        tx = sorted([t for t in self.tx if not upto or t["date"] <= upto], key=lambda t: (t["date"], t["row"]))
        buys, sells = [t for t in tx if t["sink"] == name], [t for t in tx if t["source"] == name]
        bought, sold = sum(t["quantity"] or 0 for t in buys), sum(t["quantity"] or 0 for t in sells)
        before = gone = 0
        for t in buys:
            q = t["quantity"] or 0; used = min(max(sold - before, 0), q)
            gone += t["amount"] * (used / q if q else sold / bought if bought else 0); before += q  # money spent on it later, with no quantity, belongs to all of it
        return {"held": round(bought - sold, 6), "cost": round(sum(t["amount"] for t in buys) - gone, 2), "realised": round(sum(t["amount"] for t in sells) - gone, 2)}

    def price(self, name, on=dt.date.max):
        """The last saved price of one unit, and its date. None if nobody has saved one."""
        saved = [(d, v) for d, n, v in self.prices if n == name and d <= on]
        if not saved: return None, None
        last = max(d for d, _ in saved); v = [x for d, x in saved if d == last]
        return sum(v) / len(v), last

    def worth(self, on=dt.date.max):
        """One line for each own party and person: value, cost, paper gain, gain on sales."""
        out = []
        for n, p in self.parties.items():
            if p["kind"] not in ("Mine", "Person"): continue
            if not self.unit(n): b = self.balance(n, on); out.append({"name": n, "kind": p["kind"], "unit": None, "held": b, "cost": b, "price": None, "on": None, "value": b, "realised": 0}); continue
            h = self.holding(n, on); v, d = self.price(n, on)
            out.append({"name": n, "kind": "Mine", "unit": self.unit(n), **h, "price": v, "on": d, "value": round(h["held"] * v, 2) if v else h["cost"]})
        return out

    def words(self, name, b=None):
        b = self.balance(name) if b is None else b
        if abs(b) < 0.5: return "Settled"
        return f"{name} owes me {self.cur} {abs(b):,.0f}" if b > 0 else f"I owe {name} {self.cur} {abs(b):,.0f}"

# ---------- statements ----------
# One idea reads every layout: a line is a date, some wording, an amount and the balance after it, and each balance proves the line before it.
MONTHS = {m: i for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split(), 1)}
DATE = r"(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}|\d{1,2}[ -]?[A-Za-z]{3,9}[ ,-]*\d{2,4}|[A-Za-z]{3,9} \d{1,2},? \d{4})"
DIGITS, MARK = r"\d{1,3}(?:,\d{2,3})+(?:\.\d{1,2})?|\d+\.\d{2}", r"(?:[A-Z]{3}|[A-Z][a-z]{0,2}\.|[^\w\s.,()+-])"  # a currency: USD, Fr., $
def amounts(mark): return rf"[-+(]?[ ]?(?:{mark}[ ]?[-+]?(?:{DIGITS}|\d+)|{DIGITS})(?!\d)\)?(?:[ ]?(?:CR|DR|Cr|Dr)\b\.?)?"
MONEY = amounts(MARK)
SKIP = r"(?:opening|closing|previous) balance|balance (?:b|c)(?:rought|arried)?[ /]?f(?:orward)?|(?:brought|carried) forward|\b[bc]/f\b|^total|page total"

class Unreadable(Exception): pass

def when(text, month_first=False):
    text = str(text).strip()
    if isinstance(text, str) and re.match(r"\d{4}-\d{1,2}-\d{1,2}", text): a = [int(x) for x in re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", text).groups()]; return dt.date(*a)
    m = re.search(r"([A-Za-z]{3})[A-Za-z]*", text)
    nums = [int(x) for x in re.findall(r"\d+", text)]
    if m: d, mo, y = nums[0], MONTHS[m.group(1).lower()], nums[1]
    else: d, mo, y = (nums[1], nums[0], nums[2]) if month_first else nums[:3]
    return dt.date(y + 2000 if y < 100 else y, mo, d)

def value(text):
    t = str(text).strip(); n = float(re.sub(r"[^\d.]", "", re.sub(r"[A-Za-z]+\.", "", t)) or 0)
    return -n if re.match(rf"(?:{MARK})?\s*[-(]", t) or re.search(r"dr\.?$", t, re.I) else n

def dated(rows):
    """Day first unless only month first gives real dates in order."""
    for first in (False, True):
        try: ds = [when(r[0], first) for r in rows]
        except (ValueError, KeyError, IndexError): continue
        up, down = all(a <= b for a, b in zip(ds, ds[1:])), all(a >= b for a, b in zip(ds, ds[1:]))
        if up or down: return [(d,) + tuple(r[1:]) for d, r in zip(ds, rows)], down and not up
    raise Unreadable("the dates aren't in order, or can't be read")

def signed(text):
    """The amount with its sign if one is printed (+, -, brackets, Cr, Dr), or None if the print leaves it open."""
    t = str(text).strip()
    return value(t) if re.match(rf"(?:{MARK})?\s*[-+(]", t) or re.search(r"\b[cd]r\.?$|\d[cd]r\.?$", t, re.I) else None

def proven(rows, printed):
    """rows: [(date, text, [amounts], balance, [signed amounts])] as printed. Each balance gives its line an amount and a sign.
    The balance before the first line follows from that line's printed sign. Where none is printed, it is the one of the two possible balances that the statement prints somewhere."""
    if not rows: raise Unreadable("no lines with a date, an amount and a running balance")
    rows, newest_first = dated(rows)
    if newest_first: rows.reverse()
    _, _, nums, after, sure = rows[0]
    near = lambda a, b: abs(a - b) < 0.011
    opening = {round(after - n, 2) for n in sure if n} or {o for o in {round(after - s * n, 2) for n in nums for s in (1, -1) if n} if any(near(o, p) for p in printed)}
    if len(opening) != 1: raise Unreadable("no opening balance")
    out, bal = [], opening.pop()
    first = bal
    for d, text, nums, after, sure in rows:
        move = round(after - bal, 2)
        if not any(near(move, n) for n in sure) if any(sure) else not any(near(abs(move), abs(n)) for n in nums): raise Unreadable(f"the running balance doesn't follow at {d}: {text[:40]}")
        out.append({"date": d.isoformat(), "text": re.sub(r"\s+", " ", text).strip(" -"), "amount": move}); bal = after
    return out, bal, first

def from_pdf(path):
    """A line's wording is what stands between its date and its amounts, there and on the lines below it."""
    import pdfplumber
    from pdfminer.pdfdocument import PDFPasswordIncorrect
    try: pages = [pg.extract_text_lines(return_chars=True) for pg in pdfplumber.open(path).pages]
    except Exception as e:
        if isinstance(e, PDFPasswordIncorrect) or "Password" in repr(e): raise Unreadable("LOCKED")
        raise
    if sum(len(l["text"]) for p in pages for l in p) < 50: raise Unreadable("it has no text, so it is a scan or a photo")
    place = lambda l: (re.sub(r"\d", "#", l["text"]), round(l["top"] / 3))  # headers and footers say the same in the same place on every page
    seen = Counter(k for p in pages for k in {place(l) for l in p})
    often = {k for k, n in seen.items() if n > 1 and n >= len(pages) - 1}
    def between(l, left, right):
        """The part of a printed line that lies in the wording's column, or nothing if the line runs out of it."""
        words, last = [], None
        for c in l["chars"]:
            if c["text"] == " ": last = None; continue
            if last and c["x0"] - last["x1"] <= 1: words[-1][1] += c["text"]; words[-1][2] = c["x1"]
            else: words.append([c["x0"], c["text"], c["x1"]])
            last = c
        if any(a < left < b - 1 or b > right + 2 for a, _, b in words): return ""
        return " ".join(w for a, w, _ in words if a >= left)
    # the currency this statement writes, if it writes one: what stands before the last figure of most lines. Any other word before a figure is wording.
    ends = [m.group(1) or "" for p in pages for l in p if (m := re.search(rf"(?:(?<![A-Za-z])({MARK})[ ]?)?[-+]?(?:{DIGITS})\)?$", l["text"].strip()))]
    MONEY = amounts(re.escape(mark) if (mark := Counter(ends).most_common(1)[0][0] if ends else "") else "(?!)")
    rows, printed, top = [], [], []
    for p in pages:
        open_row = None
        for l in p:
            text = l["text"].strip(); m = re.match(rf"({DATE})\s+(?:{DATE}\s+)?(.*?)\s*((?:(?:{MONEY}|-|0)\s+)*{MONEY})$", text)
            shown = re.findall(MONEY, m.group(3)) if m else []; nums = [value(x) for x in shown]
            if re.search(SKIP, text, re.I) or len(nums) < 2:
                printed += [value(x) for x in re.findall(MONEY, text)]
                if not rows: top.append(text)
                if open_row and not re.search(SKIP, text, re.I) and place(l) not in often: rows[-1][1] += " " + between(l, *open_row)
                else: open_row = None
                continue
            rows.append([m.group(1), m.group(2), nums[:-1], nums[-1], [n for n in map(signed, shown[:-1]) if n is not None]])
            # the wording's column: from where the date ends to where the amounts begin, in points across the page
            solid = [c for c in l["chars"] if c["text"] != " "]; nth = lambda i: len(re.sub(r"\s", "", text[:i]))
            open_row = (solid[nth(m.end(1)) - 1]["x1"], solid[nth(m.start(3) + re.search(MONEY, m.group(3)).start())]["x0"])
    return proven(rows, printed) + (top,)

def from_table(path):
    if path.lower().endswith(".csv"):
        import csv
        raw = open(path, encoding="utf-8-sig", errors="replace", newline="").read(); grid = list(csv.reader(raw.splitlines(), csv.Sniffer().sniff(raw[:4000], ",;\t|")))
    else:
        import openpyxl
        grid = [list(r) for r in openpyxl.load_workbook(path, data_only=True).active.iter_rows(values_only=True)]
    names = {"date": r"date", "text": r"descr|narrat|particular|detail|payee|remark", "out": r"debit|withdraw|paid out|money out", "in": r"credit|deposit|paid in|money in", "amount": r"amount", "balance": r"balance"}
    for h, row in enumerate(grid):
        col = {}
        for k, pat in names.items():
            col[k] = next((i for i, c in enumerate(row) if c and re.search(pat, str(c), re.I) and i not in col.values()), None)
        if col["date"] is not None and col["text"] is not None and (col["amount"] is not None or col["out"] is not None and col["in"] is not None): break
    else: raise Unreadable("no header row with a date, a description and amounts")
    if col["balance"] is None: raise Unreadable("no balance column")
    cell = lambda r, k: r[col[k]] if col[k] is not None and col[k] < len(r) and r[col[k]] not in (None, "") else None
    number = lambda c: c if isinstance(c, (int, float)) else value(c)
    printed = [number(c) for r in grid for i, c in enumerate(r) if isinstance(c, (int, float)) or re.fullmatch(rf"\s*(?:{MONEY}|[-+]?\d+(?:\.\d+)?)\s*", str(c or "")) and not (i == col["balance"] and cell(r, "date") is not None and not re.search(SKIP, str(cell(r, "text") or ""), re.I))]
    rows = []
    for r in grid[h + 1:]:
        text = re.sub(r"\s+", " ", str(cell(r, "text") or "")).strip()
        if cell(r, "date") is None or cell(r, "balance") is None or re.search(SKIP, text, re.I): continue
        # the sign comes from the column, from the amount itself, or from a cell that only says Cr or Dr
        side = next((str(c).strip() for c in r if re.fullmatch(r"\s*(?:cr|dr|credit|debit)\.?\s*", str(c or ""), re.I)), "")
        sure = [k * abs(number(cell(r, c))) for c, k in (("out", -1), ("in", 1)) if cell(r, c) is not None and number(cell(r, c))]
        if cell(r, "amount") is not None:
            n = number(cell(r, "amount")); sure += [n] if n < 0 else [n * (-1 if side[0] in "dD" else 1)] if side else [] if signed(cell(r, "amount")) is None else [n]
        rows.append([cell(r, "date"), text, [abs(n) for n in sure] or [number(cell(r, "amount") or 0)], number(cell(r, "balance")), sure])
    return proven(rows, printed) + ([str(c) for r in grid[:h] for c in r if c],)

def extract(path, account):
    kind = path.lower().rsplit(".", 1)[-1]
    if kind not in ("pdf", "csv", "xlsx"): raise Unreadable(f"a .{kind} file")
    lines, closing, opening, top = from_pdf(path) if kind == "pdf" else from_table(path)
    # the account's own numbers, as its statement prints them: other statements name it by these
    numbers = sorted({re.sub(r"^.*?[A-Z](?=\d+$)", "", w) for w in re.findall(r"\b[A-Z0-9]{8,}\b", " ".join(top)) if sum(c.isdigit() for c in w) >= 8})
    return {"statements": [{"account": account, "opening": opening, "closing": closing, "numbers": numbers, "lines": lines}]}

# ---------- who is at the other end ----------
# Most of a bank line is the bank talking: "POS Transaction", "online transfer", the other person's bank. What identifies it is the name it gives,
# and a number where that tells two apart. That is the line's end, marked in the bank's own words: "Money Transferred to [SAM CARTER] NORTHBANK STAN(1234)".
def squeeze(text): return re.sub(r"[\W_]+", "", str(text).upper())

def end_of(text): return " ".join(re.findall(r"\[([^\]]*)\]", str(text)))

def plain(text): return str(text).replace("[", "").replace("]", "")

def parts(t):
    """The statement lines a transaction already stands for: [(account, bank text)]."""
    return [tuple(x.split(": ", 1)) for x in t["text"].split(" | ") if ": " in x]

def mark(text, end):
    """The text with the end marked in it, or None if those words aren't there in that order."""
    words, want, out, i = plain(text).split(), end.split(), [], 0
    eq = lambda a, b: a == b or squeeze(a) == squeeze(b) != ""
    while want:
        best = max(((next((k for k, (x, y) in enumerate(zip(words[j:], want)) if not eq(x, y)), min(len(words) - j, len(want))), -j) for j in range(i, len(words))), default=(0, 0))
        if not best[0]: return None
        n, j = best[0], -best[1]
        out += words[i:j] + ["[" + " ".join(words[j:j + n]) + "]"]; i, want = j + n, want[n:]
    return " ".join(out + words[i:])

def frame(text):
    """Each marked piece with the word before and after it, numbers left open: what has to be there again to read a new line the same way."""
    words = re.sub(r"\[([^\]]*)\]", lambda m: "\x00" + m.group(1).replace(" ", "\x01") + "\x00", text).split()
    near = lambda w: re.sub(r"\d+", "#", squeeze(w))
    return tuple((near(words[i - 1]) if i else "", squeeze(w), near(words[i + 1]) if i + 1 < len(words) else "", w.strip("\x00").replace("\x01", " ")) for i, w in enumerate(words) if w[0] == "\x00")

def reread(text, frames):
    """Mark a new line the way an earlier one was marked, if the same name stands in the same surroundings."""
    words = plain(text).split(); near = lambda i: re.sub(r"\d+", "#", squeeze(words[i])) if 0 <= i < len(words) else ""
    for fr in sorted(frames, key=lambda f: -sum(len(x[1]) for x in f)):
        at = 0
        for before, piece, after, shown in fr:
            n = len(shown.split())
            at = next((i + n for i in range(at, len(words) - n + 1) if squeeze("".join(words[i:i + n])) == piece and near(i - 1) == before and near(i + n) == after), None)
            if at is None: break
        else: return mark(text, " ".join(x[3] for x in fr))

def names(L, files, given):
    """Mark the end of every line: from what the ledger already holds, then from `given`. Returns the lines that still need reading."""
    lines = [l for f in files.values() for st in f.get("statements", []) for l in st["lines"]]
    wrong, todo = [], []
    frames = {frame(x) for t in L.tx for _, x in parts(t) if end_of(x)}
    known = lambda: [l.update(text=reread(l["text"], frames) or l["text"]) for l in lines if not end_of(l["text"])]
    for l in lines: l["text"] = re.sub(r"\s+", " ", l["text"].replace("|", "/")) if end_of(l["text"]) else re.sub(r"\s+", " ", l["text"].replace("|", "/").replace("[", "(").replace("]", ")")).strip()
    known()
    for n, l in enumerate(lines, 1):
        end = next((v for k, v in given.items() if str(n) in str(k).replace(" ", "").split(",")), None)
        if end:
            got = mark(l["text"], end)
            if got: l["text"] = got; frames.add(frame(got))
            else: wrong.append(f"{n}: '{end}' isn't in <{l['text']}>")
    known()
    for n, l in enumerate(lines, 1):
        if not end_of(l["text"]):
            shape = re.sub(r"\d+", "#", squeeze(l["text"]))
            if shape not in [x[0] for x in todo]: todo.append((shape, f"{n} {plain(l['text'])}"))
    return wrong, [x for _, x in todo], len([l for l in lines if end_of(l["text"])]), len(lines)

class Past:
    """Every recorded line is an example: on this account, in this direction, this end meant this party."""
    def __init__(self, L):
        self.lines = []
        for t in sorted(L.tx, key=lambda t: (t["date"], t["row"])):
            for acc, text in parts(t):
                if acc in (t["source"], t["sink"]): out = t["source"] == acc; self.lines.append({"acc": acc, "out": out, "end": squeeze(end_of(text) or text), "party": t["sink"] if out else t["source"], "t": t})

    def like(self, L, acc, out, text):
        """(precedents, doubt). No doubt: the same end, on this account and in this direction, before."""
        end = squeeze(end_of(text) or text)
        same = [e for e in self.lines if e["end"] == end]
        here = [e for e in same if e["acc"] == acc and e["out"] == out]
        if here: return here, None
        if same: return [e for e in same if e["out"] == out] or same, "first time on this account" if all(e["acc"] != acc for e in same) else "first time in this direction"
        holds = lambda a, b: min(len(a), len(b)) >= 5 and (a in b or b in a)
        near = next((e["party"] for e in reversed(self.lines) if holds(e["end"], end)), None) or next((n for n in L.parties if n not in (acc, OPENING) and holds(squeeze(n), end)), None)
        if not near or near == acc: return [], None
        return [e for e in self.lines if e["party"] == near] or [{"party": near, "t": None}], "looks like " + near

def evidence(L, a, b, numbers):
    """How much says that these two lines are the two sides of one move: a shared reference, an account's number or name in the other's text, the owner's own name."""
    long = lambda x: {w for w in re.findall(r"[A-Z0-9]+", plain(x["text"]).upper()) if sum(c.isdigit() for c in w) >= 5}
    def names_account(x, other):
        tails = [m for m in re.findall(r"\d{4,}(?![A-Z0-9])", plain(x["text"]).upper())]
        return any(n.endswith(t) for n in numbers.get(other, []) for t in tails)
    own = {w for w in re.split(r"\W+", L.owner.upper()) if len(w) > 2}
    score = 3 * bool(long(a) & long(b)) + 2 * (names_account(a, b["account"]) + names_account(b, a["account"]))
    for x, other in ((a, b["account"]), (b, a["account"])): end = end_of(x["text"]).upper(); score += bool(own & set(re.split(r"\W+", end))) or squeeze(other) in squeeze(end)
    return score
# ---------- check ----------
def history(L, party, inflow):
    past = [t for t in L.tx if L.mine_part(t) or L.meaning(t) == "Income"]
    return sorted([t for t in past if t["source" if inflow else "sink"] == party], key=lambda t: (t["date"], t["row"]))

def usual(values):
    """What was done most often lately. On a tie, the latest."""
    return max(reversed(values), key=values.count) if values else None

def private(L, acc):
    """An account used mostly for the owner alone: under a third of its spending is shared. A few shared payments don't change what it is for."""
    spent = [t for t in L.tx if acc in (t["source"], t["sink"]) and L.meaning(t) in SPENT]
    return len(spent) >= HISTORY and 3 * sum(bool(t["shares"]) for t in spent) < len(spent)

def follow(L, it, past, acc=None):
    """Do what was done the last few times. If those differ, or it was shared, a person decides."""
    past = [t for t in past if t]; last = past[-HISTORY:]
    ks = (L.kind(it["source"]), L.kind(it["sink"])); needs = "Outside" in ks
    if last:
        if not it["category"] and ks != ("Mine", "Mine") and (needs or not it.get("told")):
            it["category"] = usual([t["category"] for t in last])
            if len({t["category"] for t in last}) > 1: it["confirm"].append("the last few had different categories" if needs else "sometimes owed and sometimes not")
        # who it is comes from the name, wherever it was seen. For whom it is goes by the account.
        here = [t for t in past if acc in (t["source"], t["sink"])] or ([] if acc and private(L, acc) else past)
        shared = [t["shares"] for t in here[-HISTORY:] if t["shares"]]
        if shared and not it["shares"] and it["category"] not in ("", "Income") and not it.get("told"): it["shares"] = shared[-1]; it["confirm"].append("shared recently: same split again?")
        if len(past) >= HISTORY and it["amount"] > UNUSUAL * statistics.median(t["amount"] for t in past): it["confirm"].append(f"more than {UNUSUAL} times the usual {statistics.median(t['amount'] for t in past):,.0f}")
    if needs and not it["category"]: it["ask"].append("needs a category")
    if L.limit and it["amount"] >= L.limit: it["confirm"].append(f"{L.limit:,.0f} or more")

def item(date, source, sink, amount, text, category="", shares="", **extra):
    return dict({"date": date.isoformat(), "source": source, "sink": sink, "amount": round(amount, 2), "quantity": None, "category": category, "shares": shares,
                 "text": text, "confirm": [], "ask": [], "merge_row": None}, **extra)

def complete(L, it):
    """Something counted in its own unit needs to say how many."""
    units = {L.unit(n) for n in (it["source"], it["sink"])} - {None}
    if units and it["quantity"] is None: it["ask"].append(f"how many {units.pop()}?")

def check(L, incoming):
    items, notes, stopped, lines, covered, skipped, P = [], [], [], [], [], 0, Past(L)
    seen = [{"t": t, "acc": a, "text": squeeze(x), "used": False, "first": i == 0} for t in L.tx for i, (a, x) in enumerate(parts(t))]
    for s in incoming.get("statements", []):
        acc = s["account"]
        if L.kind(acc) != "Mine":
            stopped.append(f"{acc}: not one of the accounts in Parties. Add it as Mine first."); continue
        unit, rate = L.unit(acc), {}
        if unit:  # the statement counts in its own unit, and the ledger also needs each line's value
            for l in s["lines"]: rate[l["date"]] = s.get("price") or L.price(acc, day(l["date"]))[0] or (abs(l["value"] / l["amount"]) if l.get("value") and l["amount"] else None)
            if None in rate.values(): stopped.append(f"{acc}: counted in {unit}, so it needs a price. Add \"price\" (one {unit} in {L.cur}) to the statement, or save one."); continue
        total = round(sum(l["amount"] for l in s["lines"]), 2)
        gap = round(s["opening"] + total - s["closing"], 2)
        if abs(gap) > 0.01:
            stopped.append(f"{acc}: opening balance plus the lines misses the closing balance by {gap:,.2f}. Nothing from it is recorded."); continue
        fresh = []
        for l in sorted(s["lines"], key=lambda l: l["date"]):
            d, amt, sq = day(l["date"]), round(float(l["amount"]), 2), squeeze(l["text"])
            if not amt: continue
            hit = next((e for e in seen if not e["used"] and e["acc"] == acc and e["text"] == sq and abs(L.measure(e["t"], acc) - abs(amt)) < 0.005
                        and (e["t"]["sink"] == acc) == (amt > 0) and abs((e["t"]["date"] - d).days) <= (0 if e["first"] else DAYS)), None)
            if hit: hit["used"] = True; skipped += 1
            else: fresh.append({"account": acc, "date": d, "amount": amt, "text": re.sub(r"\s+", " ", l["text"].replace("|", "/")).strip(), "done": False,
                               "value": round(abs(l.get("value") or amt * rate[l["date"]]), 2) if unit else abs(amt), "quantity": abs(amt) if unit else None})
        lines += fresh
        if not s["lines"]: continue
        start, end = day(s["lines"][0]["date"]), max(day(l["date"]) for l in s["lines"])
        start = min(start, min(day(l["date"]) for l in s["lines"]))
        covered.append((s, acc, unit, rate, start, end, fresh, not any(t["category"] == OPENING and acc in (t["source"], t["sink"]) for t in L.tx) and not any(e["acc"] == acc for e in seen)))
        notes.append(f"{acc}: {len(s['lines'])} lines, balance matches, {len(fresh)} new.")

    # the second side of a move that is already recorded
    for l in lines:
        for t in L.tx:
            if not l["done"] and L.meaning(t) == "Moved" and l["account"] == (t["sink"] if l["amount"] > 0 else t["source"]) and abs(L.measure(t, l["account"]) - abs(l["amount"])) < 0.005 \
               and abs((t["date"] - l["date"]).days) <= DAYS and not any(a == l["account"] for a, _ in parts(t)) and not t.get("taken"):
                t["taken"] = l["done"] = l["merged"] = True
                items.append(item(t["date"], t["source"], t["sink"], t["amount"], f"{l['account']}: {l['text']}", merge_row=t["row"], quantity=t["quantity"]))

    for l in lines:
        l["past"], l["doubt"] = P.like(L, l["account"], l["amount"] < 0, l["text"])
        l["party"], l["unclear"] = usual([e["party"] for e in l["past"][-HISTORY:]]), bool(l["doubt"])
    # both sides of a move, in two statements of this run. The best evidence pairs first.
    numbers = {s["account"]: s.get("numbers", []) for s in incoming.get("statements", [])}
    def fits(a, b):
        ua, ub = L.unit(a["account"]), L.unit(b["account"])
        same = a["amount"] == -b["amount"] if ua == ub else not (ua and ub) and abs(a["value"] - b["value"]) <= 0.05 * b["value"]
        if a["account"] == b["account"] or not same or abs((a["date"] - b["date"]).days) > DAYS: return None
        known = [x["party"] for x, other in ((a, b["account"]), (b, a["account"])) if x["party"] not in (None, other) and not x["unclear"]]
        score = evidence(L, a, b, numbers) + 3 * ((a["party"] == b["account"]) + (b["party"] == a["account"]))
        # a line known to be something else isn't half of a move, unless it was a move too and the evidence says that this one is as well
        return None if known and (not score or any(L.kind(n) != "Mine" for n in known)) else score
    fresh = [l for l in lines if not l["done"]]
    pairs = [(score, o, i) for o in fresh if o["amount"] < 0 for i in fresh if i["amount"] > 0 and (score := fits(o, i)) is not None]
    for score, o, i in sorted(pairs, key=lambda p: (-p[0], abs((p[1]["date"] - p[2]["date"]).days), p[1]["date"], p[1]["account"], p[1]["text"], p[2]["account"], p[2]["text"])):
        if o["done"] or i["done"]: continue
        rivals = [1 for n, a, b in pairs if n == score and (a is o) != (b is i) and not a["done"] and not b["done"]]
        o["done"] = i["done"] = True
        it = item(o["date"], o["account"], i["account"], i["value"] if L.unit(o["account"]) else o["value"], f"{o['account']}: {o['text']} | {i['account']}: {i['text']}", quantity=o["quantity"] or i["quantity"])
        if not score: it["confirm"].append("same amount left one account and reached another: a move?")
        elif rivals: it["confirm"].append("more than one line could be the other side of this move")
        elif L.unit(o["account"]) != L.unit(i["account"]): it["confirm"].append(f"a conversion at {it['amount'] / it['quantity']:,.2f}?")
        follow(L, it, []); items.append(it)

    for l in lines:
        if l["done"]: continue
        acc, amt, text = l["account"], l["value"], f"{l['account']}: {l['text']}"
        who, last = l["party"], l["past"][-HISTORY:]
        it = item(l["date"], acc if l["amount"] < 0 else (who or "?"), (who or "?") if l["amount"] < 0 else acc, amt, text, quantity=l["quantity"])
        if l["doubt"]: it["confirm"].append(l["doubt"])
        elif len({e["party"] for e in last}) > 1: it["confirm"].append("the last few differ: " + ", ".join(sorted({e["party"] for e in last})))
        if not who: it["ask"].append("new: who or what is this?")
        told = [t for t in L.tx if not t.get("taken") and not any(a == acc for a, _ in parts(t)) and abs(L.measure(t, acc) - abs(l["amount"])) < 0.005 and abs((t["date"] - l["date"]).days) <= DAYS
                and (acc == (t["sink"] if l["amount"] > 0 else t["source"])) and (who is None or who in (t["source"], t["sink"]))]
        if told:
            told[0]["taken"] = l["merged"] = True
            it.update(merge_row=told[0]["row"], source=told[0]["source"], sink=told[0]["sink"], category=told[0]["category"], shares=told[0]["shares"], quantity=told[0]["quantity"], ask=[])
            it["confirm"] = [f"the same as row {told[0]['row']}, which you told me about?"]
        elif who: follow(L, it, [e["t"] for e in l["past"] if e["party"] == who], acc)
        else:
            if L.limit and amt >= L.limit: it["confirm"].append(f"{L.limit:,.0f} or more")
        if who and not told and it["category"] != "" and any(t["amount"] == amt and abs((t["date"] - l["date"]).days) <= 1 and who in (t["source"], t["sink"])
                                                            and acc not in (t["source"], t["sink"]) for t in L.tx):
            it["confirm"].append("a similar payment is already recorded: a duplicate?")
        if who and not told: complete(L, it)
        items.append(it)

    for m in incoming.get("messages", []):
        it = item(day(m["date"]), m.get("source") or "?", m.get("sink") or "?", float(m["amount"]), "Message: " + m.get("text", "").replace("|", "/").replace(": ", " "),
                  m.get("category") or "", m.get("shares") or "", told=True, quantity=m.get("quantity"))
        for side in ("source", "sink"):
            if it[side] == "?": it["ask"].append(f"{side} not given")
            elif it[side] not in L.parties:
                it["ask"].append(f"{it[side]} is new: Mine, Person or Outside?")
        if not it["ask"]:
            out = L.kind(it["sink"]) == "Outside"; follow(L, it, history(L, it["sink"] if out else it["source"], not out)); complete(L, it)
        dup = [t for t in L.tx if abs(t["amount"] - it["amount"]) < 0.005 and abs((t["date"] - day(it["date"])).days) <= DAYS and {t["source"], t["sink"]} == {it["source"], it["sink"]}]
        if dup: it["confirm"].append(f"row {dup[0]['row']} looks the same: a duplicate?")
        items.append(it)

    for s, acc, unit, rate, start, end, fresh, first in covered:
        mine = [t for t in L.tx if acc in (t["source"], t["sink"])]
        unseen = [t for t in mine if start <= t["date"] <= end and not t.get("taken") and t["category"] != OPENING and not any(a == acc for a, _ in parts(t))]
        for t in unseen: notes.append(f"Row {t['row']} ({t['source']} to {t['sink']}, {t['amount']:,.0f} on {short(t['date'])}) isn't on the {acc} statement. It may come on the next one.")
        if first:
            due = round(s["opening"] - sum(L.effect(t, acc) for t in mine if t["date"] < start and not t.get("taken")), 6)
            if abs(due) > 0.005:
                a, b = (OPENING, acc) if due > 0 else (acc, OPENING)
                items.append(item(start, a, b, abs(due) * (rate[min(rate)] if unit else 1), "", OPENING, quantity=abs(due) if unit else None))
        else:
            off = round(sum(L.effect(t, acc) for t in mine if t["date"] <= end and t not in unseen) + sum(l["amount"] for l in fresh if not l.get("merged")) - s["closing"], 2)
            if abs(off) > 0.01: notes.append(f"{acc}: the ledger would differ from the statement by {off:,.2f}. A statement in between may be missing.")

    told_by_bank = {a for t in L.tx for a, _ in parts(t) if a != "Message"} | {s["account"] for s in incoming.get("statements", [])}
    for n, p in L.parties.items():
        active = [t["date"] for t in L.tx if n in (t["source"], t["sink"])] + [day(i["date"]) for i in items if n in (i["source"], i["sink"])]
        latest = max([day(i["date"]) for i in items], default=dt.date.min)
        if p["kind"] == "Mine" and not p["unit"] and n not in told_by_bank and incoming.get("statements") and active and (latest - max(active)).days <= 60:
            b = L.balance(n) + sum((i["amount"] if i["sink"] == n else 0) - (i["amount"] if i["source"] == n else 0) for i in items if not i["merge_row"])
            if abs(b) > 0.5: notes.append(f"{n} has no statement. The ledger says {b:,.0f}: is that right?")
    items.sort(key=lambda i: (i["date"], i["text"]))
    for n, i in enumerate(items, 1):
        i["id"] = n; i["status"] = "ask" if i["ask"] else "confirm" if i["confirm"] else "automatic"; i["why"] = i.pop("ask") + i.pop("confirm"); i.pop("told", None)
    # one question for each end, however many lines, accounts and directions it is on. The largest come first.
    groups = {}
    for i in items:
        if i["status"] != "automatic":
            text = i["text"].split(": ", 1)[-1]; moved = (L.kind(i["source"]), L.kind(i["sink"])) == ("Mine", "Mine") and " | " in i["text"]
            i["end"] = "own accounts" if moved else end_of(text) or text
            ends = frozenset((i["source"], i["sink"])) - {n for n, p in L.parties.items() if p["kind"] == "Mine"} if i["status"] == "confirm" and not moved else 0
            groups.setdefault((i["status"] == "ask", squeeze(i["end"]), ends, i["category"], i["shares"], i["merge_row"], tuple(i["why"]) if moved else 0), []).append(i)
    for q, k in enumerate(sorted(groups, key=lambda k: (k[0], -sum(i["amount"] for i in groups[k]), groups[k][0]["id"])), 1):
        for i in groups[k]: i["question"] = q
    return {"stopped": stopped, "notes": notes, "already_recorded": skipped, "items": items}

def summary(L, plan, cur=""):
    """What the message to the person needs, and nothing else. The full list stays in the plan."""
    out = [f"STOP {s}" for s in plan["stopped"]] + list(plan["notes"])
    if plan["already_recorded"]: out.append(f"{plan['already_recorded']} lines were already recorded.")
    auto, sums = [i for i in plan["items"] if i["status"] == "automatic"], defaultdict(float)
    for i in auto:
        ks = (L.kind(i["source"]), L.kind(i["sink"]))
        label = ("second side of a move" if i["merge_row"] else OPENING.lower() if i["category"] == OPENING else f"{i['source']} to {i['sink']}" if "Person" in ks and not i["category"]
                 else "moved between own accounts" if ks == ("Mine", "Mine") else ("back: " if ks[0] == "Outside" and i["category"] != "Income" else "") + i["category"])
        sums[label] += i["amount"]
    if auto: out.append(f"AUTOMATIC ({len(auto)}): " + "; ".join(f"{k} {v:,.0f}" for k, v in sorted(sums.items(), key=lambda x: (-x[1], x[0]))))
    for status in ("confirm", "ask"):
        groups = defaultdict(list)
        for i in plan["items"]:
            if i["status"] == status: groups[i["question"]].append(i)
        if groups: out.append(status.upper())
        for q in sorted(groups):
            g = groups[q]; a = g[0]; mine = lambda n: L.kind(n) == "Mine"
            when = short(day(a["date"])) + (f" to {short(day(g[-1]['date']))}" if g[-1]["date"] != a["date"] else "")
            out_, in_ = [i for i in g if mine(i["source"]) and not mine(i["sink"])], [i for i in g if mine(i["sink"]) and not mine(i["source"])]
            total = lambda w, x: f"{w} {sum(i['amount'] for i in x):,.0f}" + (f" ({len(x)} x, largest {max(i['amount'] for i in x):,.0f})" if len(x) > 1 else "")
            amount = ", ".join(total(w, x) for w, x in (("out", out_), ("in", in_), ("moved", [i for i in g if i not in out_ and i not in in_])) if x)
            if a["quantity"] and len(g) == 1: amount += f" for {a['quantity']:g} {L.unit(a['source']) or L.unit(a['sink']) or ''}".rstrip()
            accounts = ", ".join(sorted({n for i in g for n in (i["source"], i["sink"]) if mine(n)}))
            guess = ", ".join(sorted({n for i in g for n in (i["source"], i["sink"]) if n != "?" and not mine(n)}))
            why = list(dict.fromkeys(w for i in g for w in i["why"]))
            out.append(f"{q} | {a['end'][:60]} | {when} | {accounts} | {amount} | {guess or '-'} | {a['category'] or '-'}{' | ' + a['shares'] if a['shares'] else ''} | {'; '.join(why)}")
    return "\n".join(out)

# ---------- rows ----------
def rows(L, plan, answers):
    """answers: {"accept_all": true, "items": {"4": {"party","kind","category","shares","source","sink","amount","quantity","unit","skip","new"}}}"""
    given, new, merges, parties, left, errors = {}, [], [], {}, [], []
    keys = {i.strip(): v for k, v in answers.get("items", {}).items() for i in str(k).split(",")}
    for it in plan["items"]:
        a = keys.get(f"#{it['id']}", keys.get(str(it.get("question"))))
        if a is not None: given[str(it["id"])] = a
    strays = set(keys) - {f"#{i['id']}" for i in plan["items"]} - {str(i["question"]) for i in plan["items"] if "question" in i}
    if strays: errors.append(f"no such question or line: {', '.join(sorted(strays))}")
    for e in answers.get("extra", []):
        plan["items"].append(dict(item(day(e["date"]), e["source"], e["sink"], e["amount"], e.get("text", "" if e.get("category") == OPENING else "Message: told in the check"), e.get("category", ""), e.get("shares", ""), quantity=e.get("quantity")), id="extra", status="confirm", why=[], given=e))
    for p in answers.get("parties", []): parties[p["name"]] = [p["name"], p["kind"], p.get("unit")]
    kind = lambda n: L.kind(n) or (parties.get(n) or [0, None])[1]
    unit = lambda n: L.unit(n) or (parties[n][2] if n in parties and parties[n][1] == "Mine" else None)
    for it in plan["items"]:
        a = given.get(str(it["id"]), it.get("given"))
        if a and a.get("skip"): continue
        if it["status"] == "ask" and a is None or it["status"] == "confirm" and a is None and not answers.get("accept_all"):
            left.append(it["question"]); continue
        a, it = a or {}, dict(it)
        if a.get("party"):
            side = "source" if it["source"] == "?" else "sink" if it["sink"] == "?" else "sink" if kind(it["source"]) == "Mine" else "source"
            it[side] = a["party"]
        for k in ("source", "sink", "category", "shares", "amount", "quantity"):
            if k in a: it[k] = a[k]
        if a.get("new"): it["merge_row"] = None
        for side in ("source", "sink"):
            if it[side] == "?": errors.append(f"{it['id']}: {side} is still missing")
            elif not kind(it[side]):
                if a.get("kind") in ("Mine", "Person", "Outside"): parties[it[side]] = [it[side], a["kind"], a.get("unit")]
                else: errors.append(f"{it['id']}: {it[side]} is new, so it needs a kind (Mine, Person or Outside)")
        if it["merge_row"]:
            old = next(t for t in L.tx if t["row"] == it["merge_row"])
            merges.append({"cell": f"H{it['merge_row']}", "value": " | ".join(x for x in (old["text"], it["text"]) if x)}); continue
        ks = (kind(it["source"]), kind(it["sink"]))
        if "Outside" in ks and not it["category"]: errors.append(f"{it['id']}: needs a category")
        if it["category"] and it["category"] not in L.categories: errors.append(f"{it['id']}: '{it['category']}' isn't in the category list")
        if it["category"] == "Income" and ks[1] != "Mine": errors.append(f"{it['id']}: Income has to reach something of the owner's")
        if ks == ("Mine", "Mine"): it["category"] = ""
        try:
            for who in parse_shares(it["shares"]):
                if kind(who) != "Person": errors.append(f"{it['id']}: {who} in the shares isn't a Person in Parties")
            if it["shares"] and it["category"] in ("", "Income", OPENING): errors.append(f"{it['id']}: only spending can be shared, so it needs a category")
        except ValueError as e: errors.append(f"{it['id']}: {e}")
        changed = any(k in a for k in ("party", "source", "sink", "category", "shares"))
        units = {unit(n) for n in (it["source"], it["sink"])} - {None}
        if len(units) > 1: errors.append(f"{it['id']}: {' and '.join(sorted(units))} are two units. Record it as two transactions, through Cash")
        elif units and it["quantity"] is None: errors.append(f"{it['id']}: needs a quantity, in {units.pop()} (0 if it only adds to the cost)")
        elif not units: it["quantity"] = None
        why = "Automatic" if it["status"] == "automatic" and not a else "Answered" if it["status"] == "ask" else "Corrected" if changed else "Confirmed" + (": " + "; ".join(it["why"]) if it["why"] else "")
        new.append([it["date"], it["source"], it["sink"], it["amount"], it["quantity"], it["category"] or None, it["shares"] or None, it["text"] or None, why])
    if errors: return {"errors": errors}
    new.sort(key=lambda r: r[0])
    put = lambda sheet, cell, body: {"kind": "writeCells", "sheet": sheet, "topLeft": cell, "rows": body}
    people, prices = list(parties.values()), []
    for q in answers.get("prices", []):
        if not unit(q["party"]): errors.append(f"{q['party']} has no unit, so it can't have a price")
        prices.append([q["date"], q["party"], q["price"], q.get("source")])
    if errors: return {"errors": errors}
    edits = ([put("Prices", f"A{L.last_price + 1}", prices)] if prices else []) + ([put("Parties", f"A{L.last_party + 1}", people)] if people else []) + [put("Transactions", m["cell"], [[m["value"]]]) for m in merges]
    batches, size = [edits[i:i + 50] for i in range(0, len(edits), 50)], 200
    for i in range(0, len(new), size):
        block = put("Transactions", f"A{L.last_tx + 1 + i}", new[i:i + size])
        if i == 0 and batches: batches[-1].append(block)
        else: batches.append([block])
    return {"edits": batches, "summary": {"new_transactions": len(new), "updated_transactions": len(merges), "new_parties": [r[0] for r in people], "prices": len(prices),
                                          "questions_left_out": sorted(set(left)), "updates_to_send": len(batches)}}

def written(L, batches):
    """Compare each cell of the edits with the sheet, so that a slip in sending them can't go unseen."""
    from openpyxl.utils import coordinate_to_tuple
    same = lambda a, b: (a or None) == (b or None) or hasattr(b, "isoformat") and str(a)[:10] == b.isoformat()[:10] or isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 0.005
    bad, n = [], 0
    for e in [e for b in batches for e in b if e["kind"] == "writeCells"]:
        r0, c0 = coordinate_to_tuple(e["topLeft"])
        for i, row in enumerate(e["rows"]):
            for j, want in enumerate(row):
                n += 1; got = L.wb[e["sheet"]].cell(r0 + i, c0 + j).value
                if not same(want, got): bad.append({"sheet": e["sheet"], "row": r0 + i, "column": c0 + j, "should_be": want, "is": str(got)})
    return {"ok": not bad, "cells": n, "wrong": bad[:20]}

# ---------- verify ----------
def months(L): return sorted({t["date"].strftime("%Y-%m") for t in L.tx if L.meaning(t) != OPENING})  # what was owned before the ledger starts no month

def month_totals(L, ym):
    cats, income = defaultdict(float), 0.0
    for t in L.tx:
        if t["date"].strftime("%Y-%m") != ym: continue
        if L.meaning(t) == "Income": income += t["amount"]
        elif L.mine_part(t): cats[t["category"]] += L.mine_part(t)
    return round(income, 2), round(sum(cats.values()), 2), {k: round(v, 2) for k, v in cats.items()}

def verify(L):
    bad = []
    for r in L.wb["Transactions"].iter_rows(min_row=2, max_col=13, values_only=True):
        if r[12]: bad.append(f"Transactions: {r[0]} {r[1]} to {r[2]}: {r[12]}")
    sheet = {r[0]: r[2] for r in L.wb["Balances"].iter_rows(min_row=7, max_col=3, values_only=True) if r[0]}
    for n, p in L.parties.items():
        if p["kind"] in ("Mine", "Person") and abs((sheet.get(n) or 0) - L.balance(n)) > 0.011: bad.append(f"Balances: {n} shows {sheet.get(n)}, should be {L.balance(n)}")
    tab = {r[0]: r for r in L.wb["Net worth"].iter_rows(min_row=7, max_col=9, values_only=True) if r[0]}
    lines = L.worth()
    for w in lines:
        g = tab.get(w["name"]) or [None] * 9
        for label, a, b in (("value", g[1], w["value"]), ("holding", g[3], w["held"]), ("cost", g[5], w["cost"]), ("gain on sales", g[8], w["realised"])):
            if abs((a or 0) - b) > 0.02: bad.append(f"Net worth: {label} of {w['name']} shows {a}, should be {b}")
    ms = {day(r[0]).strftime("%Y-%m"): r for r in L.wb["Monthly"].iter_rows(min_row=2, max_col=25, values_only=True) if r[0]}
    head = [c.value for c in L.wb["Monthly"][1]]
    for ym in months(L):
        inc, spent, cats = month_totals(L, ym); r = ms.get(ym)
        if not r: bad.append(f"Monthly: {ym} is missing"); continue
        if abs(r[1] - inc) > 0.011 or abs(r[2] - spent) > 0.011: bad.append(f"Monthly {ym}: shows {r[1]} in, {r[2]} spent; should be {inc}, {spent}")
        for c, v in cats.items():
            if c not in head or abs((r[head.index(c)] or 0) - v) > 0.011: bad.append(f"Monthly {ym}, {c}: should be {v}")
    mine = {t["sink"] for t in L.tx if L.meaning(t) != "Refund" and L.mine_part(t)}  # what was wholly for others is not the owner's vendor
    want = {v: f for v, f in vendor_totals(L).items() if v in mine}
    grid = list(L.wb["Vendors"].iter_rows(min_row=1, max_col=16, values_only=True))
    got = {r[0]: r for r in grid[1:] if r[0]}
    for v, figures in want.items():
        if v not in got or any(abs((a or 0) - b) > 0.011 for a, b in zip(got[v][1:4], figures)): bad.append(f"Vendors: {v} shows {got.get(v, [None] * 4)[1:4]}, should be {figures}")
    for j in range(4, 16):
        ym = day(grid[0][j]).strftime("%Y-%m"); col = vendor_totals(L, ym)
        for v, r in got.items():
            if abs((r[j] or 0) - col.get(v, (0,))[0]) > 0.011: bad.append(f"Vendors: {v} in {ym} shows {r[j]}, should be {col.get(v, (0,))[0]}")
    return {"ok": not bad, "problems": bad, "people": {n: L.words(n) for n, p in L.parties.items() if p["kind"] == "Person"},
            "accounts": {n: L.balance(n) for n, p in L.parties.items() if p["kind"] == "Mine" and not p["unit"]},
            "assets": {w["name"]: f"{w['held']:g} {w['unit']}, cost {w['cost']:,.0f}, value {w['value']:,.0f}{f" at {w['price']:,.2f} on {w['on']}" if w['price'] else ' (no price saved, so at cost)'}, gain on sales {w['realised']:,.0f}" for w in lines if w["unit"]},
            "net_worth": round(sum(w["value"] for w in lines), 2),
            "months": {m: dict(zip(("income", "spent", "left"), (i, o, round(i - o, 2)))) for m in months(L)[-3:] for i, o, _ in [month_totals(L, m)]}}

def vendor_totals(L, ym=None):
    out = {}
    for t in L.tx:
        m = L.meaning(t)
        if m not in SPENT or ym and t["date"].strftime("%Y-%m") != ym: continue
        v = t["source"] if m == "Refund" else t["sink"]; a = out.setdefault(v, [0, 0, 0])
        a[0] += L.mine_part(t); a[1] += -t["amount"] if m == "Refund" else t["amount"]; a[2] += m != "Refund"
    return {k: (round(a, 2), round(b, 2), n) for k, (a, b, n) in out.items()}

# ---------- printing ----------
def pdf(out, title, footer, story):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor
    from reportlab.platypus import SimpleDocTemplate
    from reportlab.pdfgen import canvas
    class Numbered(canvas.Canvas):
        def __init__(self, *a, **k): super().__init__(*a, **k); self.pages = []
        def showPage(self): self.pages.append(dict(self.__dict__)); self._startPage()
        def save(self):
            for n, state in enumerate(self.pages, 1):
                self.__dict__.update(state); self.setFont("Helvetica", 8); self.setFillColor(HexColor("#6b7280"))
                self.drawString(28 * mm, 10 * mm, footer); self.drawRightString(A4[0] - 16 * mm, 10 * mm, f"Page {n} of {len(self.pages)}"); super().showPage()
            super().save()
    # the wide left margin leaves room for punch holes
    SimpleDocTemplate(out, pagesize=A4, leftMargin=28 * mm - 6, rightMargin=16 * mm - 6, topMargin=17 * mm, bottomMargin=18 * mm, title=title).build(story, canvasmaker=Numbered)

def kit():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Spacer, Table, TableStyle, KeepTogether
    from xml.sax.saxutils import escape
    INK, SOFT, LINE, BAR = [HexColor(c) for c in ("#1f2430", "#6b7280", "#d5d8de", "#3f6b5c")]
    W = A4[0] - 44 * mm
    def p(text, size=9, color=INK, font="Helvetica", align=0, lead=1.3):
        return Paragraph(escape(str(text)), ParagraphStyle("s", fontName=font, fontSize=size, leading=size * lead, textColor=color, alignment=align))
    def soft(text, size=8.5): return p(text, size, SOFT)
    def heading(text): return p(text, 12.5, font="Times-Bold", lead=1.6)
    def table(head, body, widths, right=()):
        data = [[p(h, 8, SOFT, align=2 if i in right else 0) for i, h in enumerate(head)]] + [[p(c, align=2 if i in right else 0) for i, c in enumerate(r)] for r in body]
        t = Table(data, colWidths=[w * W for w in widths], repeatRows=1)
        t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, 0), 0.8, INK), ("LINEBELOW", (0, 1), (-1, -1), 0.3, LINE), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (0, -1), 0),
                               ("RIGHTPADDING", (-1, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 2.6), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6)]))
        return t
    def figures(pairs):
        t = Table([[soft(a) for a, _ in pairs], [p(b, 17, font="Times-Roman") for _, b in pairs]], colWidths=[W / len(pairs)] * len(pairs))
        t.setStyle(TableStyle([("LINEABOVE", (0, 0), (-1, 0), 0.8, INK), ("LINEBELOW", (0, 1), (-1, 1), 0.8, INK), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, 0), 7), ("BOTTOMPADDING", (0, 1), (-1, 1), 9)]))
        return t
    def bars(pairs):
        top, data = max([v for _, v in pairs] + [1]), []
        for name, v in pairs:
            b = Table([[""]], colWidths=[max(0.5, 0.5 * W * max(v, 0) / top)], rowHeights=[6]); b.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), BAR if v > 0 else LINE)])); b.hAlign = "LEFT"
            data.append([p(name), b, p(money(v), align=2)])
        t = Table(data, colWidths=[0.25 * W, 0.55 * W, 0.2 * W])
        t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (0, -1), 0), ("RIGHTPADDING", (-1, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]))
        return t
    return p, soft, heading, table, figures, bars, lambda h=6: Spacer(1, h * mm), KeepTogether

def money(n): return ("-" if round(n) < 0 else "") + f"{abs(round(n)):,}"
def short(d): return f"{d.day} {d.strftime('%b')}"
def long(d): return f"{d.day} {d.strftime('%b %Y')}"

def page(L, ym, out):
    p, soft, heading, table, figures, bars, gap, keep = kit()
    title = dt.date.fromisoformat(ym + "-01").strftime("%B %Y")
    tx = sorted([t for t in L.tx if t["date"].strftime("%Y-%m") == ym and L.meaning(t) != OPENING], key=lambda t: (t["date"], t["row"]))
    inc, spent, cats = month_totals(L, ym)
    story = [p(title, 28, font="Times-Roman", lead=1.15), soft(f"{L.owner}'s ledger", 10), gap(7), figures([(a, f"{L.cur} {money(b)}") for a, b in (("Income", inc), ("Spent", spent), ("Left", inc - spent))]), gap(7)]
    if cats: story += [keep([heading(f"Where it went ({L.cur})"), bars(sorted(cats.items(), key=lambda c: -c[1]))]), gap()]
    vendors = sorted([v for v in vendor_totals(L, ym).items() if v[1][0]], key=lambda v: (-v[1][0], v[0]))
    if vendors:
        story += [keep([heading(f"Vendors ({L.cur})"), table(["Vendor", "Payments", "Full bill", "My part"], [[v, n, money(b), money(a)] for v, (a, b, n) in vendors[:12]], [0.46, 0.18, 0.18, 0.18], (1, 2, 3))]
                       + ([soft(f"And {len(vendors) - 12} more.")] if len(vendors) > 12 else [])), gap()]
    end = min((dt.date.fromisoformat(ym + "-01") + dt.timedelta(days=32)).replace(day=1) - dt.timedelta(days=1), max([dt.date.today()] + [t["date"] for t in L.tx] + [d for d, _, _ in L.prices]))
    people = [n for n, q in L.parties.items() if q["kind"] == "Person" and (abs(L.balance(n, end)) >= 0.5 or any(L.effect(t, n) for t in tx))]
    if people:
        body = [[n, money(sum(L.effect(t, n) for t in tx)), L.words(n, L.balance(n, end))] for n in people]
        story += [keep([heading(f"Who owes whom ({L.cur})"), table(["Person", "Change this month", "After balancing everything"], body, [0.3, 0.2, 0.5], (1,)), gap(1.5), soft(f"On {long(end)}.", 8)]), gap()]
    worth = [w for w in L.worth(end) if abs(w["value"]) >= 0.5 or abs(w["cost"]) >= 0.5]
    if worth:
        plain = [w for w in worth if not w["unit"]]; owned = [w for w in worth if w["unit"]]
        body = [["My accounts", "", money(sum(w["value"] for w in plain if w["kind"] == "Mine")), money(sum(w["value"] for w in plain if w["kind"] == "Mine")), ""]]
        body += [[w["name"], f"{w['held']:,g} {w['unit']}" + (f" at {f"{w['price']:,.2f}".removesuffix('.00')} ({short(w['on'])})" if w["price"] else ", at cost"), money(w["cost"]), money(w["value"]), money(w["value"] - w["cost"])] for w in owned]
        owed = sum(w["value"] for w in plain if w["kind"] == "Person")
        if abs(owed) >= 0.5: body.append(["Owed to me, less what I owe", "", money(owed), money(owed), ""])
        body.append(["Net worth", "", money(sum(w["cost"] for w in worth)), money(sum(w["value"] for w in worth)), money(sum(w["value"] - w["cost"] for w in worth))])
        story += [keep([heading(f"Net worth ({L.cur})"), table(["", "Holding and price", "Cost", "Value", "Paper gain"], body, [0.27, 0.33, 0.13, 0.14, 0.13], (2, 3, 4)), gap(1.5), soft(f"On {long(end)}. Paper gains aren't income until something is sold.", 8)]), gap()]
    body = [[short(t["date"]), t["source"], t["sink"], t["category"] or L.meaning(t), t["shares"], money(t["amount"]), money(L.mine_part(t)) if L.mine_part(t) else ""] for t in tx]
    story += [heading(f"Transactions ({L.cur})"), table(["Date", "From", "To", "What for", "Others' shares", "Amount", "My spending"], body, [0.08, 0.16, 0.17, 0.17, 0.2, 0.11, 0.11], (5, 6))]
    pdf(out, f"Ledger {title}", title, story)
    return {"income": inc, "spent": spent, "left": round(inc - spent, 2), "file": out}

def person(L, name, out):
    if L.kind(name) != "Person": raise SystemExit(f"{name} isn't a Person in Parties")
    p, soft, heading, table, figures, bars, gap, keep = kit()
    tx = sorted([t for t in L.tx if L.effect(t, name)], key=lambda t: (t["date"], t["row"]))
    show, run, body = lambda n: L.owner if L.kind(n) == "Mine" else n, 0, []
    for t in tx:
        e = L.effect(t, name); run = round(run + e, 2)
        body.append([long(t["date"]), show(t["source"]), show(t["sink"]), t["category"] if L.meaning(t) in SPENT else L.meaning(t) if L.meaning(t) == OPENING else "Between us", money(t["amount"]), money(e), money(run)])
    b = L.balance(name)
    line = "Settled" if abs(b) < 0.5 else f"{name} owes {L.owner} {L.cur} {abs(b):,.0f}" if b > 0 else f"{L.owner} owes {name} {L.cur} {abs(b):,.0f}"
    story = [p(f"{name} and {L.owner}", 26, font="Times-Roman", lead=1.15), soft(f"Statement on {long(dt.date.today())}", 10), gap(6), p(line, 15, font="Times-Roman"), gap(6),
             table(["Date", "Paid by", "Paid to", "What for", "Amount", "Change", "Balance"], body, [0.15, 0.17, 0.2, 0.15, 0.11, 0.11, 0.11], (4, 5, 6)), gap(2),
             soft(f"Plus means {name} owes {L.owner}. Minus means {L.owner} owes {name}.", 8)]
    pdf(out, f"{name} and {L.owner}", f"{name} and {L.owner}", story)
    return {"balance": line, "file": out}

if __name__ == "__main__":
    if len(sys.argv) < 3: raise SystemExit(__doc__)
    if sys.argv[1] == "setup":
        import os
        owner, currency, limit, zone, locale = sys.argv[2:7]
        text = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "references", "setup.json"), encoding="utf-8").read()
        text = text.replace('"<LIMIT>"', str(float(limit)).removesuffix(".0")).replace("<NUMBER_FORMAT>", "#,##0")
        for a, b in (("<OWNER>", owner), ("<CURRENCY>", currency), ("<TIME_ZONE>", zone), ("<LOCALE>", locale)): text = text.replace(a, json.dumps(b, ensure_ascii=False)[1:-1])
        for n, edits in enumerate(json.loads(text)["updates"], 1): print(f"--- update {n}, base {n}\n" + json.dumps({"kind": "applyEdits", "base": n, "edits": edits}, ensure_ascii=False, separators=(",", ":")))
        raise SystemExit
    read = lambda f: json.load(open(f, encoding="utf-8"))
    def save(x, f): json.dump(x, open(f, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    if sys.argv[1] == "extract":
        try: got = extract(sys.argv[2], sys.argv[3])
        except Unreadable as e: print("LOCKED" if str(e) == "LOCKED" else f"CAN'T READ IT: {e}. Follow references/statements.md"); raise SystemExit
        save(got, sys.argv[4]); sys.argv = [sys.argv[0], "balance", sys.argv[4]]
    if sys.argv[1] == "balance":
        for f in sys.argv[2:]:
            for st in read(f).get("statements", []):
                off = round(st["opening"] + sum(l["amount"] for l in st["lines"]) - st["closing"], 2)
                dates = sorted(str(day(l["date"])) for l in st["lines"]) or ["-"]
                print(f"{st['account']}: {len(st['lines'])} lines, {dates[0]} to {dates[-1]}, " + ("balance matches" if abs(off) < 0.01 else f"DOES NOT ADD UP, off by {off:,.2f}"))
        raise SystemExit
    cmd, L, rest = sys.argv[1], Ledger(sys.argv[2]), sys.argv[3:]
    if cmd == "check":
        incoming = {"statements": [], "messages": []}
        for f in sorted(rest[1:]):
            for k, v in read(f).items(): incoming[k] += v
        plan = check(L, incoming); save(plan, rest[0]); print(summary(L, plan))
    elif cmd == "names":
        import os
        files = {f: read(f) for f in sorted(rest[1:])}
        wrong, todo, done, total = names(L, files, read(rest[0]) if os.path.exists(rest[0]) else {})
        for f, data in files.items(): save(data, f)
        print(f"{done} of {total} lines have their end marked."); print("\n".join([f"WRONG {w}" for w in wrong] + todo))
    elif cmd == "list":
        for i in read(rest[0])["items"]:
            print(f"#{i['id']} {i['status']} {i['date']} {i['source']} -> {i['sink']} {i['amount']:,.2f} {i['category'] or '-'}{' [' + i['shares'] + ']' if i['shares'] else ''} {'; '.join(i['why'])} <{i['text']}>")
    elif cmd == "rows":
        result = rows(L, read(rest[0]) if rest[0] != "-" else {"items": []}, read(rest[1]))
        if "errors" in result: print(json.dumps(result, ensure_ascii=False))
        else: save(result["edits"], rest[2]); print(json.dumps(result["summary"], ensure_ascii=False))
    elif cmd == "written": print(json.dumps(written(L, read(rest[0])), ensure_ascii=False))
    elif cmd == "verify": print(json.dumps(verify(L), ensure_ascii=False))
    elif cmd == "prices":
        on = day(rest[0]); any_held = False
        for w in L.worth(on):
            if w["unit"] and abs(w["held"]) > 1e-6: any_held = True; print(f"{w['name']}: {w['held']:g} {w['unit']}, " + (f"last price {w['price']:,.2f} on {w['on']}, {(on - w['on']).days} days old" if w["price"] else "no price saved, so shown at cost"))
        if not any_held: print("nothing held that needs a price")
    elif cmd == "find":
        w = rest[0].upper().replace(",", "")
        hits = [t for t in L.tx if w in f"{t['source']}|{t['sink']}|{t['category']}|{t['shares']}|{t['text']}|{t['date']}".upper() or w == f"{t['amount']:g}"]
        for t in hits[-40:]: print(f"row {t['row']}: {t['date']} {t['source']} -> {t['sink']} {t['amount']:,.2f} {t['category'] or '-'}{' [' + t['shares'] + ']' if t['shares'] else ''} <{t['text'][:60]}>")
        print(f"{len(hits)} found, {sum(t['amount'] for t in hits):,.2f} in all")
    elif cmd == "page": print(json.dumps(page(L, rest[0], rest[1])))
    elif cmd == "person": print(json.dumps(person(L, rest[0], rest[1]), ensure_ascii=False))
    else: raise SystemExit(__doc__)
