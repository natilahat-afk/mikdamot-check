#!/usr/bin/env python3
"""בדיקת מקדמות לעצמאי: מס הכנסה + ביטוח לאומי + בריאות.

אינו ייעוץ מס. מחשב תחזית שנתית לפי הנתונים שהוזנו, ומשווה למקדמות ששולמו.

שימוש:
  python3 mikdamot.py check --data תנועות.xlsx [--profile פרופיל.json] [--out תיקייה]
                            [--outputs line,letter,excel] [--as-of 2026-10-31]
  python3 mikdamot.py template --out תבנית.xlsx
"""
import argparse
import csv
import datetime as dt
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------- נתוני שנה

_RATES = None


def rates_for_letter():
    global _RATES
    if _RATES is None:
        _RATES = load_rates()
    return _RATES


def load_rates(path=None):
    with open(path or os.path.join(HERE, "rates_2026.json"), encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------- קריאת קבצים

DATE_ALIASES = ["תאריך", "תאריך מסמך", "תאריך הפקה", "תאריך חשבונית", "תאריך ערך", "date", "document date", "issue date"]
NET_ALIASES = ["סכום לפני מעמ", "סכום ללא מעמ", "לפני מעמ", "סכום נטו", "סכום", "amount before vat", "net", "amount", "subtotal"]
GROSS_ALIASES = ["סכום כולל מעמ", "כולל מעמ", "סהכ כולל מעמ", "total", "total incl vat", "gross"]
TYPE_ALIASES = ["סוג", "סוג תנועה", "הכנסה/הוצאה", "type", "kind"]
INCOME_COL_ALIASES = ["הכנסה", "הכנסות", "income"]
EXPENSE_COL_ALIASES = ["הוצאה", "הוצאות", "expense", "expenses"]
DESC_ALIASES = ["תיאור", "פרטים", "לקוח", "ספק", "description", "details"]

INCOME_WORDS = {"הכנסה", "הכנסות", "income", "חשבונית", "חשבונית מס", "חשבונית מס קבלה", "מכירה", "in", "invoice", "tax invoice"}
EXPENSE_WORDS = {"הוצאה", "הוצאות", "expense", "expenses", "קנייה", "רכישה", "out"}
RECEIPT_WORDS = {"קבלה", "receipt"}
CREDIT_WORDS = {"חשבונית זיכוי", "זיכוי", "credit note", "credit"}


def _starts(t, words):
    """התאמה לפי מילה מלאה בתחילת התווית: 'הוצאה - דלק' = הוצאה, אבל 'קבלה' אינה 'קבלן'."""
    for w in sorted({_norm(x) for x in words}, key=len, reverse=True):
        if t == w or re.match(re.escape(w) + r"(?=[\s\-–:/(,.]|$)", t):
            return True
    return False


def classify_label(label):
    """סיווג תווית סוג: income / expense / receipt / credit / unknown, או None כשאין תווית."""
    t = _norm(label)
    if not t:
        return None
    if _starts(t, CREDIT_WORDS) or "זיכוי" in t:
        return "credit"
    if _starts(t, EXPENSE_WORDS):
        return "expense"
    if _starts(t, RECEIPT_WORDS):
        return "receipt"
    if _starts(t, INCOME_WORDS):
        return "income"
    return "unknown"


UNKNOWN_PREFIX = "❓ "


def count_he(n, one, many):
    return one if n == 1 else "%d %s" % (n, many)


def _norm(h):
    h = str(h or "").strip().lower()
    h = h.replace('"', "").replace("'", "").replace("״", "").replace("׳", "")
    return re.sub(r"\s+", " ", h)


def _find(headers, aliases):
    normed = [_norm(h) for h in headers]
    for a in aliases:
        a = _norm(a)
        if a in normed:
            return normed.index(a)
    return None


def _parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y", "%d/%m/%y", "%d.%m.%y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s.split(" ")[0], fmt).date()
        except ValueError:
            pass
    return None


def _parse_amount(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("₪", "").replace(",", "").replace("ש\"ח", "").strip()
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def read_rows(path):
    """מחזיר (כותרות, שורות) מ-CSV או XLSX (הגיליון הראשון / 'תנועות')."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb["תנועות"] if "תנועות" in wb.sheetnames else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        with open(path, encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            rows = [r for r in csv.reader(f, dialect)]
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if not rows:
        raise ValueError("הקובץ ריק")
    # שורת הכותרת = הראשונה שיש בה עמודת תאריך מוכרת
    for i, r in enumerate(rows[:15]):
        if _find(r, DATE_ALIASES) is not None:
            return [str(c or "") for c in r], rows[i + 1:]
    raise ValueError("לא נמצאה עמודת תאריך. שמות מוכרים: " + ", ".join(DATE_ALIASES[:5]))


def parse_transactions(path, business_type="murshe", vat_rate=0.18):
    headers, rows = read_rows(path)
    i_date = _find(headers, DATE_ALIASES)
    i_net = _find(headers, NET_ALIASES)
    i_gross = _find(headers, GROSS_ALIASES)
    i_type = _find(headers, TYPE_ALIASES)
    i_inc = _find(headers, INCOME_COL_ALIASES)
    i_exp = _find(headers, EXPENSE_COL_ALIASES)
    notes, skipped, tx = [], 0, []
    unknown, receipts, has_invoice = {}, [], False
    gross_mode = i_net is None and i_gross is not None and i_inc is None
    if gross_mode and business_type == "murshe":
        notes.append("בקובץ יש רק סכומים כולל מע\"מ. חילקתי ב-%.2f כדי לקבל סכום לפני מע\"מ." % (1 + vat_rate))
    if i_net is None and i_gross is None and i_inc is None and i_exp is None:
        raise ValueError("לא נמצאה עמודת סכום (למשל 'סכום לפני מע\"מ', או עמודות 'הכנסה' ו'הוצאה')")
    for r in rows:
        def cell(i):
            return r[i] if i is not None and i < len(r) else None
        d = _parse_date(cell(i_date))
        if d is None:
            skipped += 1
            continue
        pairs = []
        if i_inc is not None or i_exp is not None:
            a = _parse_amount(cell(i_inc))
            b = _parse_amount(cell(i_exp))
            if a:
                pairs.append(("income", abs(a)))
            if b:
                pairs.append(("expense", abs(b)))
        else:
            amt = _parse_amount(cell(i_net if i_net is not None else i_gross))
            if amt is None:
                skipped += 1
                continue
            if gross_mode and business_type == "murshe":
                amt = amt / (1 + vat_rate)
            label = cell(i_type) if i_type is not None else None
            cls = classify_label(label)
            if cls is None:
                kind = "expense" if amt < 0 else "income"
            elif cls == "unknown":
                # לא מנחשים: שורה עם סוג לא מוכר לא נספרת, ונשאלת בצ'אט
                k = str(label).strip()
                n, total = unknown.get(k, (0, 0.0))
                unknown[k] = (n + 1, total + abs(amt))
                continue
            elif cls == "receipt":
                receipts.append({"date": d, "kind": "income", "amount": round(abs(amt), 2)})
                continue
            elif cls == "credit":
                kind = "income"
                amt = -abs(amt)
            else:
                kind = cls
                has_invoice = has_invoice or cls == "income"
            pairs.append((kind, amt if cls == "credit" else abs(amt)))
        for kind, amt in pairs:
            tx.append({"date": d, "kind": kind, "amount": round(amt, 2)})
    if receipts and has_invoice:
        notes.append("בקובץ יש גם חשבוניות וגם קבלות (%s, %s). כדי לא לספור את אותה מכירה פעמיים, ספרתי רק את החשבוניות. "
                     "אם הקבלות הן על מכירות אחרות, צריך לסמן אותן כ'הכנסה'." % (count_he(len(receipts), "קבלה אחת", "קבלות"), ils(sum(r["amount"] for r in receipts))))
    else:
        tx.extend(receipts)
    if unknown:
        parts = ["'%s' (%s, %s)" % (k, count_he(n, "שורה אחת", "שורות"), ils(v)) for k, (n, v) in sorted(unknown.items())]
        notes.append(UNKNOWN_PREFIX + "שורות עם סוג שלא זיהיתי לא נספרו בחישוב: %s. האם הן הכנסה, הוצאה, או לא רלוונטיות?" % ", ".join(parts))
    if skipped:
        notes.append("%d שורות דולגו (בלי תאריך או סכום תקין)." % skipped)
    return tx, notes


# ---------------------------------------------------------------- חישובי מס

def income_tax(taxable, rates):
    tax, prev = 0.0, 0.0
    for top, rate in rates["income_tax_brackets"]:
        cap = float("inf") if top is None else top
        if taxable > prev:
            tax += (min(taxable, cap) - prev) * rate
        prev = cap
    s = rates["surtax"]
    if taxable > s["threshold"]:
        tax += (taxable - s["threshold"]) * s["rate"]
    return tax


def bl_self(profit, salary, rates):
    """ביטוח לאומי + בריאות של עצמאי על רווח שנתי. משכורת מנצלת קודם את המדרגה המופחתת."""
    b = rates["bl_self_employed"]
    base = max(profit, 0.0)
    if base > 0 and salary <= 0:
        base = max(base, b["min_income_annual"])
    room_reduced = max(0.0, b["reduced_step_annual"] - salary)
    room_total = max(0.0, b["ceiling_annual"] - salary)
    base = min(base, room_total)
    low = min(base, room_reduced)
    high = max(0.0, base - low)
    ni = low * b["reduced"]["ni"] + high * b["full"]["ni"]
    health = low * b["reduced"]["health"] + high * b["full"]["health"]
    return {"ni": ni, "health": health, "total": ni + health}


def pension_effect(deposits, profit, rates):
    p = rates["pension"]
    if not deposits or profit <= 0:
        return 0.0, 0.0
    ded_cap = min(profit * p["s47_deduction_share"], p["s47_deduction_max"])
    deduction = min(deposits, ded_cap)
    rest = deposits - deduction
    credit_base = min(rest, profit * p["s45a_base_share"], p["s45a_base_max"])
    return deduction, credit_base * p["s45a_credit_rate"]


def _is_woman(prof):
    return str(prof.get("gender") or "").strip().lower() in ("woman", "f", "female", "אישה")


def children_birth_years(prof):
    """רשימת שנות לידה מהפרופיל, או None כשלא נמסר מידע על ילדים. 0 / 'אין' = אין ילדים."""
    v = prof.get("children_birth_years")
    if v in (None, ""):
        c = prof.get("children")
        if c in (0, "0", "אין", "none", "no", False):
            return []
        return None
    if isinstance(v, (int, float)):
        v = [v]
    if isinstance(v, str):
        if _norm(v) in ("0", "אין", "none", "no"):
            return []
        v = re.findall(r"\d{4}", v)
    return [int(y) for y in v]


def child_points(prof, rates):
    years = children_birth_years(prof) or []
    year = int(prof.get("tax_year") or rates["tax_year"])
    role = str(prof.get("child_points_parent") or ("mother" if _is_woman(prof) else "father")).lower()
    col = 2 if role == "mother" else 3
    total = 0.0
    for by in years:
        age = year - by
        for band in rates["child_credit_points"]["bands"]:
            if band[0] <= age <= band[1]:
                total += band[col]
                break
    return total


def credit_points(prof, rates):
    """נקודות זיכוי: ערך מפורש גובר; אחרת לפי מגדר (woman=2.75, man=2.25) ועוד נקודות לילדים לפי גיל."""
    if prof.get("credit_points") not in (None, ""):
        return float(prof["credit_points"])
    base = rates["default_credit_points"]["woman" if _is_woman(prof) else "man"]
    return base + child_points(prof, rates)


def liabilities(revenue, expenses, prof, rates):
    """חבות שנתית של העסק (מס הכנסה המיוחס לעסק + ב"ל ובריאות)."""
    salary = float(prof.get("annual_salary") or 0)
    if prof.get("business_type") == "zair":
        profit = revenue * (1 - rates["esek_zair_normative_expense"])
    else:
        profit = revenue - expenses
    bl = bl_self(profit, salary, rates)
    ded, credit = pension_effect(float(prof.get("pension_deposits") or 0), profit, rates)
    points = float(credit_points(prof, rates))
    taxable = salary + max(profit, 0) - rates["bl_ni_deduction_share"] * bl["ni"] - ded
    total_tax = max(0.0, income_tax(max(taxable, 0), rates) - points * rates["credit_point_value"] - credit)
    if salary > 0:
        withheld = prof.get("salary_tax_withheld")
        if withheld in (None, ""):
            withheld = max(0.0, income_tax(salary, rates) - points * rates["credit_point_value"])
        biz_tax = max(0.0, total_tax - float(withheld))
    else:
        biz_tax = total_tax
    return {"profit": profit, "income_tax": biz_tax, "bl": bl["total"], "bl_ni": bl["ni"], "bl_health": bl["health"]}


# ---------------------------------------------------------------- תחזית

def monthly_totals(tx, year):
    inc = [0.0] * 13
    exp = [0.0] * 13
    for t in tx:
        if t["date"].year != year:
            continue
        (inc if t["kind"] == "income" else exp)[t["date"].month] += t["amount"]
    return inc, exp


def scenarios(tx, year, as_of_month):
    inc, exp = monthly_totals(tx, year)
    pinc, _ = monthly_totals(tx, year - 1)
    done = list(range(1, as_of_month + 1))
    ytd_inc = sum(inc[m] for m in done)
    ytd_exp = sum(exp[m] for m in done)
    remaining = 12 - as_of_month
    active = [m for m in done if inc[m] > 0 or exp[m] > 0]
    first = active[0] if active else 1
    months_active = max(1, as_of_month - first + 1)
    avg_ytd = ytd_inc / months_active
    last3 = [inc[m] for m in done[-3:]]
    avg_last3 = sum(last3) / max(1, len(last3))
    method = "קצב חודשי (ממוצע מתחילת השנה וממוצע 3 החודשים האחרונים)"
    expected_monthly = (avg_ytd + avg_last3) / 2
    expected_rest = expected_monthly * remaining
    prev_same = sum(pinc[m] for m in done)
    prev_rest = sum(pinc[m] for m in range(as_of_month + 1, 13))
    if prev_same > 0 and prev_rest > 0:
        growth = ytd_inc / prev_same
        expected_rest = prev_rest * growth
        method = "עונתיות: החודשים שנותרו בשנה שעברה × קצב הצמיחה השנה (%.0f%%)" % (growth * 100)
    exp_ratio = (ytd_exp / ytd_inc) if ytd_inc > 0 else 0.0
    out = {}
    for name, factor in (("pessimistic", 0.8), ("expected", 1.0), ("optimistic", 1.2)):
        rest = expected_rest * factor
        out[name] = {"revenue": ytd_inc + rest, "expenses": ytd_exp + rest * exp_ratio, "rest_revenue": rest}
    return {
        "ytd_income": ytd_inc, "ytd_expense": ytd_exp, "remaining_months": remaining,
        "monthly_income": inc[1:], "monthly_expense": exp[1:], "method": method, "scenarios": out,
    }


# ---------------------------------------------------------------- הבדיקה

def check(tx, prof, rates, as_of=None):
    year = int(prof.get("tax_year") or rates["tax_year"])
    if as_of is None:
        dates = [t["date"] for t in tx if t["date"].year == year]
        if not dates:
            raise ValueError("אין תנועות בשנת %d" % year)
        as_of = max(dates)
    as_of_month = as_of.month if as_of.year == year else 12
    sc = scenarios(tx, year, as_of_month)
    rem = sc["remaining_months"]
    rate_now = float(prof.get("mikdamot_rate_percent") or 0) / 100.0
    paid_tax = prof.get("mikdamot_paid_ytd")
    paid_tax = float(paid_tax) if paid_tax not in (None, "") else sc["ytd_income"] * rate_now
    wh = float(prof.get("withholding_ytd") or 0)
    wh_ratio = (wh / sc["ytd_income"]) if sc["ytd_income"] > 0 else 0.0
    bl_month = float(prof.get("bl_monthly_advance") or 0)
    paid_bl = prof.get("bl_paid_ytd")
    paid_bl = float(paid_bl) if paid_bl not in (None, "") else bl_month * as_of_month
    res = {"year": year, "as_of": as_of.isoformat(), "forecast": sc, "paid_tax_ytd": paid_tax,
           "paid_bl_ytd": paid_bl, "withholding_ytd": wh, "scenarios": {}, "warnings": []}
    for name, s in sc["scenarios"].items():
        L = liabilities(s["revenue"], s["expenses"], prof, rates)
        future_wh = s["rest_revenue"] * wh_ratio
        future_tax = s["rest_revenue"] * rate_now
        future_bl = bl_month * rem
        gap_tax = L["income_tax"] - paid_tax - wh - future_wh - future_tax
        gap_bl = L["bl"] - paid_bl - future_bl
        rec_rate = ((L["income_tax"] - paid_tax - wh - future_wh) / s["rest_revenue"] * 100) if s["rest_revenue"] > 0 else None
        rec_bl = ((L["bl"] - paid_bl) / rem) if rem > 0 else None
        res["scenarios"][name] = dict(L, revenue=s["revenue"], expenses=s["expenses"],
                                      gap_tax=gap_tax, gap_bl=gap_bl, gap_total=gap_tax + gap_bl,
                                      recommended_rate=None if rec_rate is None else max(0.0, rec_rate),
                                      recommended_bl_monthly=None if rec_bl is None else max(0.0, rec_bl))
    e = res["scenarios"]["expected"]
    liab = e["income_tax"] + e["bl"]
    gap = e["gap_total"]
    if gap > max(10000, 0.15 * liab):
        light = "red"
    elif abs(gap) > max(3000, 0.05 * liab):
        light = "yellow"
    else:
        light = "green"
    res["light"] = light
    # אזהרות
    bt = prof.get("business_type")
    if bt == "zair":
        res["warnings"].append("עסק זעיר בדרך כלל לא משלם מקדמות מס הכנסה. החישוב מראה רק את המס הצפוי (עם ניכוי נורמטיבי של 30%). כדאי לוודא את המעמד מול רואה החשבון.")
    if bt in ("patur", "zair"):
        ceil = rates["osek_patur_ceiling"]
        proj = e["revenue"]
        if proj > ceil:
            res["warnings"].append("לפי התחזית המחזור השנתי (%s) יעבור את תקרת עוסק פטור (%s). חובת ההודעה חלה כבר עכשיו, לפני החשבונית שחוצה את התקרה." % (ils(proj), ils(ceil)))
        elif sc["ytd_income"] >= 0.7 * ceil:
            res["warnings"].append("המחזור מתחילת השנה הוא %d%% מתקרת עוסק פטור." % round(sc["ytd_income"] / ceil * 100))
    if prof.get("mikdamot_paid_ytd") in (None, "") and rate_now > 0:
        res["warnings"].append("המקדמות ששולמו השנה לא הוזנו. הערכתי אותן כ-%s%% מההכנסות (%s). אם הסכום ששולם שונה, צריך לתקן אותו." % (prof.get("mikdamot_rate_percent"), ils(paid_tax)))
    if prof.get("bl_paid_ytd") in (None, "") and bl_month > 0:
        res["warnings"].append("ביטוח לאומי ששולם השנה לא הוזן. הערכתי %d חודשים × %s = %s." % (as_of_month, ils(bl_month), ils(paid_bl)))
    if wh > 0:
        res["warnings"].append("ניכוי במקור מלקוחות: %s מתחילת השנה (%.1f%% מההכנסות). הנחתי שימשיך באותו שיעור עד סוף השנה." % (ils(wh), wh_ratio * 100))
    if children_birth_years(prof) is None and prof.get("credit_points") in (None, ""):
        res["children_unknown"] = True
    if rate_now == 0 and bt != "zair":
        res["warnings"].append("לא הוזן שיעור מקדמות נוכחי. הנחתי שאין מקדמות עד סוף השנה.")
    if bl_month == 0:
        res["warnings"].append("לא הוזנה מקדמה חודשית לביטוח לאומי. הנחתי שאין תשלומים עד סוף השנה.")
    if rem > 0 and abs(e["gap_bl"]) > 0.1 * max(e["bl"], 1):
        res["warnings"].append("בביטוח לאומי אפשר לבקש תיקון מקדמות פעם ברבעון, כשההכנסה השתנתה ב-10% לפחות.")
    return res


# ---------------------------------------------------------------- פלט

def ils(x):
    return "%s ₪" % format(int(round(x)), ",")


LIGHT = {"red": "🔴", "yellow": "🟡", "green": "🟢"}


def render_line(res):
    e = res["scenarios"]["expected"]
    g = e["gap_total"]
    if res["light"] == "green":
        msg = "המקדמות בסדר. הפער הצפוי בסוף השנה קטן (%s)." % ils(abs(g))
    elif g > 0:
        msg = "צפוי הפרש של כ-%s לתשלום בסוף השנה (מס הכנסה %s, ביטוח לאומי %s)." % (ils(g), ils(max(e["gap_tax"], 0)), ils(max(e["gap_bl"], 0)))
    else:
        msg = "צפוי תשלום ביתר של כ-%s. הכסף הזה חוזר רק אחרי הדוח השנתי." % ils(-g)
    return "%s %s" % (LIGHT[res["light"]], msg)


SCEN_HE = {"pessimistic": "שמרני", "expected": "צפוי", "optimistic": "אופטימי"}
SCEN_DESC = {"pessimistic": "החודשים שנותרו ב-80% מהקצב", "expected": "לפי הקצב הנוכחי",
             "optimistic": "החודשים שנותרו ב-120% מהקצב"}
CHECK_MONTHS = (1, 3, 5, 7, 9, 11)  # בתחילת כל תקופת מקדמות, לפני התשלום ב-15


def render_choices(res):
    """שלושת התרחישים בקצרה, כדי שהעצמאי יבחר אחד למכתב."""
    out = ["איזה תרחיש להכין לרואה החשבון?"]
    for i, k in enumerate(("pessimistic", "expected", "optimistic"), 1):
        x = res["scenarios"][k]
        g = x["gap_total"]
        word = "חוב צפוי" if g > 0 else "תשלום ביתר"
        out.append("%d. %s (%s): מחזור %s · %s %s" % (i, SCEN_HE[k], SCEN_DESC[k], ils(x["revenue"]), word, ils(abs(g))))
    return "\n".join(out)


def recommendation(res, prof, scenario):
    """המלצה אחת לכל גוף: מס הכנסה וביטוח לאומי. מחזיר (טקסט מס, טקסט ב"ל)."""
    x = res["scenarios"][scenario]
    rem = res["forecast"]["remaining_months"]
    liab_tax = max(x["income_tax"], 1)
    rate_now = float(prof.get("mikdamot_rate_percent") or 0)
    small = max(1500, 0.05 * liab_tax)
    if prof.get("business_type") == "zair":
        tax = "עסק זעיר בדרך כלל אינו משלם מקדמות. מס הכנסה צפוי לשנה: כ-%s. לוודא שהמעמד וההפרשה בצד מתאימים." % ils(x["income_tax"])
    elif abs(x["gap_tax"]) <= small:
        tax = "**להשאיר את שיעור המקדמות (%s%%).** הפער הצפוי קטן (%s)." % (rate_now, ils(x["gap_tax"]))
    elif rem == 0:
        tax = "השנה הסתיימה. צפוי %s של כ-%s בדוח השנתי." % ("חוב" if x["gap_tax"] > 0 else "החזר", ils(abs(x["gap_tax"])))
    elif rem <= 3 and x["gap_tax"] > 0:
        tax = ("**תשלום יזום חד-פעמי של כ-%s למס הכנסה עכשיו.** נותרו %d חודשים, ושינוי שיעור היה מחייב שיעור חריג (כ-%.0f%%). "
               "חלופה שכדאי לבדוק: הפקדה לפנסיה או לקרן השתלמות לעצמאים עד סוף השנה מקטינה את המס עצמו, ולפעמים עדיפה על תשלום.") % (
            ils(x["gap_tax"]), rem, x["recommended_rate"] or 0)
    elif x["gap_tax"] > 0:
        tax = "**להעלות את שיעור המקדמות מ-%s%% לכ-%.1f%%** מהמחזור, מהתקופה הבאה ועד סוף השנה." % (rate_now, x["recommended_rate"])
    else:
        tax = ("**להוריד את שיעור המקדמות מ-%s%% לכ-%.1f%%.** אחרת צפוי תשלום ביתר של כ-%s, שיחזור רק אחרי הדוח השנתי. "
               "אם יתברר בסוף השנה שהשיעור נמוך מדי, על החוב יחולו הפרשי הצמדה וריבית.") % (
            rate_now, x["recommended_rate"], ils(-x["gap_tax"]))
    bl_now = float(prof.get("bl_monthly_advance") or 0)
    if rem <= 3 and rem > 0 and abs(x["gap_bl"]) > max(1500, 0.05 * max(x["bl"], 1)):
        side = "חוב" if x["gap_bl"] > 0 else "תשלום ביתר"
        bl = ("צפוי %s של כ-**%s** בביטוח לאומי (הכנסה שנתית צפויה כ-%s). נותרו %d חודשים, ותיקון מקדמות אפשרי רק פעם ברבעון, "
              "ולכן השאלה היא **איך נכון לסגור את הפער: עדכון הצהרת ההכנסה עכשיו, או בשומה הסופית.**") % (
            side, ils(abs(x["gap_bl"])), ils(x["profit"]), rem)
    elif rem == 0 or abs(x["gap_bl"]) <= max(1500, 0.05 * max(x["bl"], 1)):
        bl = "**להשאיר את המקדמה החודשית לביטוח לאומי (%s).** הפער הצפוי קטן (%s)." % (ils(bl_now), ils(x["gap_bl"]))
    else:
        bl = "**לעדכן את הצהרת ההכנסה לביטוח לאומי לכ-%s בשנה**, כך שהמקדמה החודשית תעבור מ-%s לכ-%s עד סוף השנה." % (
            ils(x["profit"]), ils(bl_now), ils(x["recommended_bl_monthly"]))
        if (x["recommended_bl_monthly"] or 0) < bl_now:
            bl += (" הצהרת הכנסה נמוכה יותר עלולה להקטין גמלאות שמחושבות לפיה (למשל דמי לידה ודמי פגיעה בעבודה), "
                   "ואם יתברר שההכנסה גבוהה יותר, ייתכנו הפרשי הצמדה וריבית.")
    return tax, bl


def next_year(res, prof, rates, scenario, growth):
    """המלצה למקדמות בשנה הבאה, לפי השנה הנוכחית בתרחיש שנבחר ושיעור צמיחה צפוי."""
    x = res["scenarios"][scenario]
    rev = x["revenue"] * (1 + growth)
    exp = x["expenses"] * (1 + growth)
    L = liabilities(rev, exp, prof, rates)
    return {"revenue": rev, "profit": L["profit"], "income_tax": L["income_tax"], "bl": L["bl"],
            "rate": (L["income_tax"] / rev * 100) if rev > 0 else 0.0, "bl_monthly": L["bl"] / 12, "growth": growth}


def next_check_date(as_of, today=None):
    """הבדיקה הבאה: 3 לחודש שבו נפתחת תקופת המקדמות הבאה, לפני התשלום ב-15.
    נמדד מהמאוחר מבין תאריך הנתונים להיום, כדי לא לקבוע תזכורת להיום או לעבר."""
    today = max(as_of, today or dt.date.today())
    y, m = today.year, today.month + 1
    while True:
        if m > 12:
            y, m = y + 1, 1
        if m in CHECK_MONTHS:
            d = dt.date(y, m, 3)
            if d > today:
                return d
        m += 1


def write_ics(when, path):
    stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    day = when.strftime("%Y%m%d")
    body = "\r\n".join([
        "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//mikdamot-check//HE", "CALSCALE:GREGORIAN",
        "BEGIN:VEVENT", "UID:mikdamot-%s@mikdamot-check" % day, "DTSTAMP:" + stamp,
        "DTSTART;VALUE=DATE:" + day,
        "SUMMARY:בדיקת מקדמות — מס הכנסה וביטוח לאומי",
        "DESCRIPTION:לעדכן את טבלת ההכנסות וההוצאות ולהריץ שוב את בדיקת המקדמות. המקדמה הבאה משולמת ב-15 לחודש.",
        "BEGIN:VALARM", "TRIGGER:PT9H", "ACTION:DISPLAY", "DESCRIPTION:בדיקת מקדמות", "END:VALARM",
        "END:VEVENT", "END:VCALENDAR", ""])
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(body)


def points_note(prof):
    if prof.get("credit_points") not in (None, ""):
        return " (כפי שהוזן)"
    years = children_birth_years(prof)
    if years is None:
        return " (לפי מגדר בלבד; לא נמסר מידע על ילדים)"
    if not years:
        return " (לפי מגדר, בלי ילדים)"
    return " (לפי מגדר %s, לפי שנות הלידה %s)" % ("וילד אחד" if len(years) == 1 else "ו-%d ילדים" % len(years), ", ".join(str(y) for y in sorted(years)))


def render_letter(res, prof, scenario="expected", ny=None):
    f = res["forecast"]
    x = res["scenarios"][scenario]
    tax_rec, bl_rec = recommendation(res, prof, scenario)
    lines = [
        "# בדיקת מקדמות %d — לעיון רואה החשבון" % res["year"],
        "",
        "נכון ל-%s. הופק אוטומטית מנתוני ההכנסות וההוצאות. **אינו ייעוץ מס** ואינו דוח שהוגש." % res["as_of"],
        "",
        "## מה קרה עד עכשיו",
        "",
        "| | סכום |",
        "|---|---|",
        "| הכנסות מתחילת השנה (לפני מע\"מ) | %s |" % ils(f["ytd_income"]),
        "| הוצאות מתחילת השנה | %s |" % ils(f["ytd_expense"]),
        "| מקדמות מס הכנסה ששולמו | %s |" % ils(res["paid_tax_ytd"]),
        "| מקדמות ביטוח לאומי ששולמו | %s |" % ils(res["paid_bl_ytd"]),
    ] + (["| ניכוי במקור מלקוחות | %s |" % ils(res["withholding_ytd"])] if res.get("withholding_ytd") else []) + [
        "",
        "## התחזית שבחרתי: %s" % SCEN_HE[scenario],
        "",
        "%s. שיטה: %s. נותרו %d חודשים." % (SCEN_DESC[scenario], f["method"], f["remaining_months"]),
        "",
        "| | סכום |",
        "|---|---|",
        "| מחזור שנתי צפוי | %s |" % ils(x["revenue"]),
        "| רווח שנתי צפוי | %s |" % ils(x["profit"]),
        "| מס הכנסה על העסק | %s |" % ils(x["income_tax"]),
        "| ביטוח לאומי ובריאות | %s |" % ils(x["bl"]),
        "| פער צפוי במס הכנסה | %s |" % ils(x["gap_tax"]),
        "| פער צפוי בביטוח לאומי | %s |" % ils(x["gap_bl"]),
        "",
        "פער חיובי = צפוי חוב בסוף השנה. פער שלילי = תשלום ביתר.",
        "",
        "## ההמלצה",
        "",
        "- **מס הכנסה:** " + tax_rec,
        "- **ביטוח לאומי:** " + bl_rec,
        "",
        "אשמח לאישורך, או לתיקון אם יש נתונים שלא נכללו כאן (הפקדות פנסיה, הכנסות אחרות, הוצאות שלא הוכרו, ניכוי במקור מלקוחות).",
    ]
    if ny:
        lines += ["", "## המלצה לשנה הבאה (%d)" % (res["year"] + 1), "",
                  "בהנחת %s של %d%% במחזור לעומת השנה:" % ("צמיחה" if ny["growth"] >= 0 else "ירידה", round(abs(ny["growth"]) * 100)),
                  "",
                  "- מחזור צפוי: %s · רווח צפוי: %s" % (ils(ny["revenue"]), ils(ny["profit"])),
                  "- **שיעור מקדמות מס הכנסה: כ-%.1f%%** מהמחזור (מס צפוי כ-%s)" % (ny["rate"], ils(ny["income_tax"])),
                  "- **מקדמה לביטוח לאומי: כ-%s לחודש** (הצהרת הכנסה של כ-%s)" % (ils(ny["bl_monthly"]), ils(ny["profit"])),
                  "",
                  "_לפי מדרגות ושיעורי %d. השיעורים של %d עוד לא פורסמו._" % (res["year"], res["year"] + 1)]
    if res["warnings"]:
        lines += ["", "## הערות", ""] + ["- " + w for w in res["warnings"]]
    if res.get("next_check"):
        lines += ["", "## הבדיקה הבאה", "", "%s, לפני תשלום המקדמה ב-15 לחודש. בודקים כל חודשיים." % res["next_check"]]
    lines += ["", "## הנחות החישוב", "",
              "- מדרגות מס, נקודות זיכוי ושיעורי ביטוח לאומי לשנת %d." % res["year"],
              "- נקודות זיכוי: %s%s." % (credit_points(prof, rates_for_letter()), points_note(prof)),
              "- ניכוי 52% מדמי הביטוח הלאומי (בלי בריאות) מההכנסה החייבת. הנחה שיש לאמת.",
              "- לא חושבו: מס יסף על הכנסות הוניות, זיכויים מיוחדים, הוצאות שאינן מוכרות%s." % ("" if res.get("withholding_ytd") else ", ניכוי במקור (לא הוזן)"),
              ] + ([
              "- ההכנסה מהעסק חושבה בביטוח לאומי כהכנסה של עצמאי. מי שהוא גם שכיר ואינו עונה על הגדרת \"עצמאי\" בביטוח לאומי "
              "(למשל בגלל היקף עבודה קטן) מחויב על ההכנסה הזו כ\"הכנסה שלא מעבודה\", בשיעורים אחרים. לוודא את הסיווג."
              ] if float(prof.get("annual_salary") or 0) > 0 else []) + [
              "", "_מקור הכללים: סקילי Skills IL (agentskills.co.il). החישוב המחייב הוא של רשות המסים ושל המוסד לביטוח לאומי._"]
    return "\n".join(lines) + "\n"


def write_excel(res, tx, prof, path):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "סיכום"
    ws.sheet_view.rightToLeft = True
    bold = Font(bold=True)
    fill = {"red": "F8CBAD", "yellow": "FFE699", "green": "C6EFCE"}[res["light"]]
    ws.append(["בדיקת מקדמות", res["as_of"]])
    ws.append([render_line(res)])
    ws["A2"].fill = PatternFill("solid", fgColor=fill)
    ws.append([])
    ws.append(["", "שמרני", "צפוי", "אופטימי"])
    for c in ws[4]:
        c.font = bold
    keys = ("pessimistic", "expected", "optimistic")
    for label, k in (("מחזור שנתי", "revenue"), ("רווח שנתי", "profit"), ("מס הכנסה על העסק", "income_tax"),
                     ("ביטוח לאומי ובריאות", "bl"), ("פער מס הכנסה", "gap_tax"), ("פער ביטוח לאומי", "gap_bl"),
                     ("שיעור מקדמות מומלץ %", "recommended_rate"), ("מקדמת ב\"ל חודשית מומלצת", "recommended_bl_monthly")):
        ws.append([label] + [None if res["scenarios"][x][k] is None else round(res["scenarios"][x][k], 1) for x in keys])
    ws.column_dimensions["A"].width = 30
    m = wb.create_sheet("חודשים")
    m.sheet_view.rightToLeft = True
    m.append(["חודש", "הכנסות", "הוצאות", "רווח"])
    f = res["forecast"]
    for i in range(12):
        m.append([i + 1, round(f["monthly_income"][i]), round(f["monthly_expense"][i]),
                  round(f["monthly_income"][i] - f["monthly_expense"][i])])
    t = wb.create_sheet("תנועות")
    t.sheet_view.rightToLeft = True
    t.append(["תאריך", "סוג", "סכום לפני מע\"מ"])
    for x in sorted(tx, key=lambda r: r["date"]):
        t.append([x["date"], "הכנסה" if x["kind"] == "income" else "הוצאה", x["amount"]])
    p = wb.create_sheet("פרופיל")
    p.sheet_view.rightToLeft = True
    for k, (label, _) in PROFILE_FIELDS.items():
        p.append([label, prof.get(k), k])
    wb.save(path)


PROFILE_FIELDS = {
    "tax_year": ("שנת מס", 2026),
    "business_type": ("סוג עוסק (murshe / patur / zair)", "murshe"),
    "gender": ("מגדר (man / woman)", None),
    "credit_points": ("נקודות זיכוי (ריק = לפי מגדר וילדים)", None),
    "children_birth_years": ("שנות לידה של הילדים, מופרדות בפסיק (0 = אין ילדים)", None),
    "child_points_parent": ("ההורה שמקבל קצבת ילדים (mother / father, ריק = לפי מגדר)", None),
    "mikdamot_rate_percent": ("שיעור מקדמות מס הכנסה (%)", None),
    "mikdamot_paid_ytd": ("מקדמות מס הכנסה ששולמו השנה", None),
    "bl_monthly_advance": ("מקדמה חודשית לביטוח לאומי", None),
    "bl_paid_ytd": ("ביטוח לאומי ששולם השנה", None),
    "annual_salary": ("משכורת שנתית צפויה (אם גם שכיר)", None),
    "salary_tax_withheld": ("מס שינוכה מהמשכורת השנה", None),
    "pension_deposits": ("הפקדות פנסיה כעצמאי השנה", None),
    "withholding_ytd": ("ניכוי במקור שנוכה מלקוחות השנה", None),
}


def write_template(path):
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    t = wb.active
    t.title = "תנועות"
    t.sheet_view.rightToLeft = True
    t.append(["תאריך", "סוג", "סכום לפני מע\"מ", "תיאור"])
    for c in t[1]:
        c.font = Font(bold=True)
    t.append([dt.date(2026, 1, 5), "הכנסה", 12000, "דוגמה: לקוח א"])
    t.append([dt.date(2026, 1, 20), "הוצאה", 850, "דוגמה: תוכנה"])
    for col, w in zip("ABCD", (14, 10, 18, 30)):
        t.column_dimensions[col].width = w
    p = wb.create_sheet("פרופיל")
    p.sheet_view.rightToLeft = True
    p.append(["שדה", "ערך", "מפתח (לא לשנות)"])
    for k, (label, default) in PROFILE_FIELDS.items():
        p.append([label, default, k])
    p.column_dimensions["A"].width = 40
    wb.save(path)


def load_profile(profile_path, data_path):
    prof = {}
    if data_path and data_path.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(data_path, data_only=True, read_only=True)
        if "פרופיל" in wb.sheetnames:
            for r in wb["פרופיל"].iter_rows(values_only=True):
                if r and len(r) >= 3 and r[2] in PROFILE_FIELDS and r[1] not in (None, ""):
                    prof[r[2]] = r[1]
    if profile_path:
        with open(profile_path, encoding="utf-8") as f:
            prof.update(json.load(f))
    return prof


# ---------------------------------------------------------------- CLI

def main(argv=None):
    ap = argparse.ArgumentParser(description="בדיקת מקדמות לעצמאי")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check")
    c.add_argument("--data", required=True)
    c.add_argument("--profile")
    c.add_argument("--out", default=".")
    c.add_argument("--outputs", default="line,letter")
    c.add_argument("--as-of")
    c.add_argument("--json", action="store_true")
    c.add_argument("--scenario", choices=("pessimistic", "expected", "optimistic"), default="expected",
                   help="התרחיש שהעצמאי בחר למכתב")
    c.add_argument("--next-year", choices=("auto", "yes", "no"), default="auto",
                   help="המלצה לשנה הבאה. auto = מבדיקת נובמבר ואילך")
    c.add_argument("--growth", type=float, default=0.0, help="צמיחה צפויה בשנה הבאה, באחוזים (למשל 10)")
    t = sub.add_parser("template")
    t.add_argument("--out", required=True)
    a = ap.parse_args(argv)
    if a.cmd == "template":
        write_template(a.out)
        print("✅ התבנית נשמרה: %s" % a.out)
        return 0
    rates = load_rates()
    prof = load_profile(a.profile, a.data)
    tx, notes = parse_transactions(a.data, prof.get("business_type", "murshe"), rates["vat_rate"])
    as_of = dt.date.fromisoformat(a.as_of) if a.as_of else None
    res = check(tx, prof, rates, as_of)
    res["chat_notes"] = [n[len(UNKNOWN_PREFIX):] for n in notes if n.startswith(UNKNOWN_PREFIX)]
    notes = [n for n in notes if not n.startswith(UNKNOWN_PREFIX)]
    if res["chat_notes"]:
        notes.append("חלק מהשורות בקובץ לא זוהו ולא נספרו. החישוב חלקי עד שיתברר מה הן.")
    res["warnings"] = notes + res["warnings"]
    if res.get("children_unknown"):
        res["chat_notes"].append("לא ידוע אם יש ילדים מתחת לגיל 19. כל ילד מוסיף 0.5 עד 4.5 נקודות זיכוי (%s לנקודה בשנה), "
                                 "וזה יכול לשנות את התוצאה באלפי שקלים. כמה ילדים ובאיזו שנה כל אחד נולד?" % ils(rates["credit_point_value"]))
    last_full = (dt.date.today().replace(day=1) - dt.timedelta(days=1))
    if dt.date.fromisoformat(res["as_of"]) < last_full.replace(day=1) and last_full.year == res["year"]:
        res["chat_notes"].append("אין בקובץ נתונים על %s. חודש שנגמר ולא הוזן מוריד את התחזית. האם לא הייתה הכנסה, או שהנתונים חסרים?" % last_full.strftime("%m/%Y"))
    nc = next_check_date(dt.date.fromisoformat(res["as_of"]) if as_of is None else as_of)
    res["next_check"] = nc.isoformat()
    want_ny = a.next_year == "yes" or (a.next_year == "auto" and res["forecast"]["remaining_months"] <= 2)
    ny = next_year(res, prof, rates, a.scenario, a.growth / 100.0) if want_ny else None
    outs = {o.strip() for o in a.outputs.split(",")}
    if "choices" in outs:
        print(render_choices(res))
    os.makedirs(a.out, exist_ok=True)
    if a.json:
        print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
    if "line" in outs:
        print(render_line(res))
    if "letter" in outs:
        p = os.path.join(a.out, "מכתב-לרואה-החשבון.md")
        with open(p, "w", encoding="utf-8") as f:
            f.write(render_letter(res, prof, a.scenario, ny))
        print("📄 מכתב: %s" % p)
    if "excel" in outs:
        p = os.path.join(a.out, "בדיקת-מקדמות.xlsx")
        write_excel(res, tx, prof, p)
        print("📊 אקסל: %s" % p)
    if "remind" in outs:
        p = os.path.join(a.out, "תזכורת-בדיקת-מקדמות.ics")
        write_ics(nc, p)
        print("🔔 תזכורת ליומן: %s" % p)
    for w in res["warnings"]:
        print("⚠️ " + w)
    for w in res["chat_notes"]:
        print("❓ " + w)
    print("🗓️ הבדיקה הבאה: %s" % res["next_check"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
