"""בדיקות למנוע המקדמות. הרצה: python3 -m unittest discover -s tests"""
import csv
import datetime as dt
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "mikdamot-check", "scripts"))
import mikdamot as M  # noqa: E402

R = M.load_rates()
EX = os.path.join(os.path.dirname(__file__), "..", "mikdamot-check", "assets")


def write_csv(rows):
    f = tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, encoding="utf-8", newline="")
    csv.writer(f).writerows(rows)
    f.close()
    return f.name


def flat_year(monthly_income, monthly_expense=0, months=12, year=2026):
    tx = []
    for m in range(1, months + 1):
        tx.append({"date": dt.date(year, m, 10), "kind": "income", "amount": monthly_income})
        if monthly_expense:
            tx.append({"date": dt.date(year, m, 20), "kind": "expense", "amount": monthly_expense})
    return tx


class TestIncomeTax(unittest.TestCase):
    def test_first_bracket(self):
        self.assertAlmostEqual(M.income_tax(84120, R), 8412)

    def test_2026_bracket3_is_wide(self):
        # 2026: 20% עד 228,000 (ב-2025 זה היה 193,800)
        t = M.income_tax(228000, R)
        self.assertAlmostEqual(t, 8412 + 36600 * 0.14 + 107280 * 0.20)

    def test_surtax(self):
        a = M.income_tax(721560, R)
        b = M.income_tax(731560, R)
        self.assertAlmostEqual(b - a, 10000 * 0.50)


class TestBituachLeumi(unittest.TestCase):
    def test_two_tiers(self):
        b = M.bl_self(200000, 0, R)
        exp = 92436 * 0.077 + (200000 - 92436) * 0.18
        self.assertAlmostEqual(b["total"], exp, places=2)

    def test_ceiling(self):
        self.assertAlmostEqual(M.bl_self(2_000_000, 0, R)["total"], M.bl_self(622920, 0, R)["total"])

    def test_minimum_income(self):
        self.assertAlmostEqual(M.bl_self(10000, 0, R)["total"], 41304 * 0.077, places=2)

    def test_salary_consumes_reduced_tier(self):
        # מי שגם שכיר מעל המדרגה המופחתת משלם 18% מהשקל הראשון של העסק
        b = M.bl_self(50000, 120000, R)
        self.assertAlmostEqual(b["total"], 50000 * 0.18, places=2)


class TestCheck(unittest.TestCase):
    def prof(self, **kw):
        p = {"business_type": "murshe", "credit_points": 2.25, "mikdamot_rate_percent": 0, "bl_monthly_advance": 0}
        p.update(kw)
        return p

    def test_accurate_advances_are_green(self):
        tx = flat_year(20000, 3000, months=6)
        base = M.check(tx, self.prof(), R)
        e = base["scenarios"]["expected"]
        rate = e["income_tax"] / e["revenue"] * 100
        bl_m = e["bl"] / 12
        res = M.check(tx, self.prof(mikdamot_rate_percent=rate, bl_monthly_advance=bl_m), R)
        self.assertEqual(res["light"], "green")
        self.assertLess(abs(res["scenarios"]["expected"]["gap_total"]), 1)

    def test_no_advances_is_red(self):
        res = M.check(flat_year(25000, 4000, months=6), self.prof(), R)
        self.assertEqual(res["light"], "red")
        self.assertIn("🔴", M.render_line(res))

    def test_overpaying_is_flagged(self):
        res = M.check(flat_year(10000, 2000, months=6), self.prof(mikdamot_rate_percent=25, bl_monthly_advance=3000), R)
        self.assertNotEqual(res["light"], "green")
        self.assertLess(res["scenarios"]["expected"]["gap_total"], 0)
        self.assertIn("ביתר", M.render_line(res))

    def test_patur_ceiling_forecast_warning(self):
        # 70K עד יוני => תחזית 140K מעל התקרה, גם אם האחוז מתחילת השנה נראה בסדר
        res = M.check(flat_year(11700, 0, months=6), self.prof(business_type="patur"), R)
        self.assertTrue(any("תקרת עוסק פטור" in w for w in res["warnings"]))

    def test_zair_uses_normative_expense_and_warns(self):
        res = M.check(flat_year(8000, 7000, months=12), self.prof(business_type="zair"), R)
        self.assertAlmostEqual(res["scenarios"]["expected"]["profit"], 96000 * 0.7)
        self.assertTrue(any("עסק זעיר" in w for w in res["warnings"]))

    def test_salary_moves_business_to_higher_bracket(self):
        tx = flat_year(5000, 0, months=12)
        alone = M.check(tx, self.prof(), R)["scenarios"]["expected"]["income_tax"]
        with_salary = M.check(tx, self.prof(annual_salary=300000), R)["scenarios"]["expected"]["income_tax"]
        self.assertGreater(with_salary, alone * 2)

    def test_late_year_suggests_one_time_payment(self):
        res = M.check(flat_year(25000, 4000, months=10), self.prof(mikdamot_rate_percent=3), R)
        letter = M.render_letter(res, self.prof(mikdamot_rate_percent=3))
        self.assertIn("תשלום יזום חד-פעמי", letter)

    def test_letter_has_one_scenario_and_one_recommendation(self):
        res = M.check(flat_year(25000, 4000, months=6), self.prof(mikdamot_rate_percent=3), R)
        letter = M.render_letter(res, self.prof(mikdamot_rate_percent=3), "pessimistic")
        self.assertIn("התחזית שבחרתי: שמרני", letter)
        self.assertNotIn("אופטימי", letter)
        self.assertNotIn("| צפוי |", letter)
        self.assertEqual(letter.count("- **מס הכנסה:**"), 1)
        self.assertEqual(letter.count("- **ביטוח לאומי:**"), 1)
        # ההמלצה במכתב נגזרת מהתרחיש שנבחר, לא מהצפוי
        rate = res["scenarios"]["pessimistic"]["recommended_rate"]
        self.assertIn("%.1f%%" % rate, letter)

    def test_accurate_advances_say_keep(self):
        tx = flat_year(20000, 3000, months=6)
        e = M.check(tx, self.prof(), R)["scenarios"]["expected"]
        p = self.prof(mikdamot_rate_percent=e["income_tax"] / e["revenue"] * 100, bl_monthly_advance=e["bl"] / 12)
        tax, bl = M.recommendation(M.check(tx, p, R), p, "expected")
        self.assertIn("להשאיר", tax)
        self.assertIn("להשאיר", bl)

    def test_overpay_says_lower(self):
        p = self.prof(mikdamot_rate_percent=25)
        tax, _ = M.recommendation(M.check(flat_year(10000, 2000, months=6), p, R), p, "expected")
        self.assertIn("להוריד", tax)

    def test_next_year_recommendation(self):
        res = M.check(flat_year(20000, 3000, months=12), self.prof(), R)
        ny0 = M.next_year(res, self.prof(), R, "expected", 0.0)
        ny10 = M.next_year(res, self.prof(), R, "expected", 0.10)
        self.assertAlmostEqual(ny0["revenue"], 240000)
        self.assertAlmostEqual(ny0["bl_monthly"], res["scenarios"]["expected"]["bl"] / 12, places=2)
        self.assertGreater(ny10["rate"], ny0["rate"])  # מדרגות: יותר הכנסה = שיעור גבוה יותר
        letter = M.render_letter(res, self.prof(), "expected", ny10)
        self.assertIn("המלצה לשנה הבאה (2027)", letter)
        self.assertIn("עוד לא פורסמו", letter)


class TestLateYear(unittest.TestCase):
    def test_bl_late_year_is_a_question_not_a_huge_monthly(self):
        p = {"business_type": "murshe", "mikdamot_rate_percent": 3, "bl_monthly_advance": 1000}
        res = M.check(flat_year(25000, 4000, months=10), p, R)
        _, bl = M.recommendation(res, p, "expected")
        self.assertIn("פעם ברבעון", bl)
        self.assertNotIn("לחודש", bl)

    def test_missing_month_question_not_in_letter(self):
        d = tempfile.mkdtemp()
        M.main(["check", "--data", os.path.join(EX, "sample-freelancer.csv"), "--profile", os.path.join(EX, "sample-profile.json"),
                "--as-of", "2026-01-31", "--out", d, "--outputs", "letter"])
        letter = open(os.path.join(d, "מכתב-לרואה-החשבון.md"), encoding="utf-8").read()
        self.assertNotIn("חודש שנגמר ולא הוזן", letter)


class TestGender(unittest.TestCase):
    def test_woman_default_points(self):
        self.assertEqual(M.credit_points({"gender": "woman"}, R), 2.75)
        self.assertEqual(M.credit_points({}, R), 2.25)
        self.assertEqual(M.credit_points({"gender": "woman", "credit_points": 5}, R), 5)

    def test_woman_pays_less(self):
        tx = flat_year(20000, 3000, months=6)
        m = M.check(tx, {"business_type": "murshe"}, R)["scenarios"]["expected"]["income_tax"]
        w = M.check(tx, {"business_type": "murshe", "gender": "woman"}, R)["scenarios"]["expected"]["income_tax"]
        self.assertAlmostEqual(m - w, 0.5 * 2904, places=0)

    def test_line_is_gender_neutral(self):
        res = M.check(flat_year(25000, 4000, months=6), {"business_type": "murshe"}, R)
        line = M.render_line(res)
        self.assertNotIn("אתה", line)
        self.assertNotIn("את ", line)

    def test_estimated_paid_is_disclosed(self):
        res = M.check(flat_year(25000, 4000, months=6), {"business_type": "murshe", "mikdamot_rate_percent": 6, "bl_monthly_advance": 2000}, R)
        self.assertTrue(any("לא הוזנו" in w for w in res["warnings"]))
        self.assertTrue(any("לא הוזן" in w for w in res["warnings"]))


class TestSchedule(unittest.TestCase):
    def test_every_two_months_before_the_15th(self):
        d = M.next_check_date
        today = dt.date(2026, 1, 1)
        self.assertEqual(d(dt.date(2026, 6, 30), today), dt.date(2026, 7, 3))
        self.assertEqual(d(dt.date(2026, 7, 3), today), dt.date(2026, 9, 3))
        self.assertEqual(d(dt.date(2026, 12, 31), today), dt.date(2027, 1, 3))

    def test_never_today_or_past(self):
        # נתונים עד אוקטובר, אבל מריצים ב-4 בדצמבר => ינואר, לא נובמבר שכבר עבר
        self.assertEqual(M.next_check_date(dt.date(2026, 10, 31), dt.date(2026, 12, 4)), dt.date(2027, 1, 3))
        self.assertEqual(M.next_check_date(dt.date(2026, 10, 31), dt.date(2026, 11, 3)), dt.date(2027, 1, 3))

    def test_ics_file(self):
        p = os.path.join(tempfile.mkdtemp(), "r.ics")
        M.write_ics(dt.date(2027, 1, 3), p)
        body = open(p, encoding="utf-8", newline="").read()
        self.assertIn("DTSTART;VALUE=DATE:20270103", body)
        self.assertIn("BEGIN:VALARM", body)
        self.assertIn("\r\n", body)

    def test_seasonality_uses_last_year(self):
        tx = flat_year(10000, 0, months=12, year=2025)
        tx += [{"date": dt.date(2025, 12, 1), "kind": "income", "amount": 90000}]
        tx += flat_year(10000, 0, months=6, year=2026)
        sc = M.scenarios(tx, 2026, 6)
        self.assertIn("עונתיות", sc["method"])
        self.assertAlmostEqual(sc["scenarios"]["expected"]["rest_revenue"], 150000)


class TestParsing(unittest.TestCase):
    def test_hebrew_net_column_and_type(self):
        p = write_csv([["תאריך", "סוג", "סכום לפני מע\"מ"], ["05/03/2026", "הכנסה", "1,000"], ["06/03/2026", "הוצאה", "200"]])
        tx, _ = M.parse_transactions(p)
        self.assertEqual([(t["kind"], t["amount"]) for t in tx], [("income", 1000), ("expense", 200)])

    def test_separate_income_expense_columns(self):
        p = write_csv([["תאריך", "הכנסה", "הוצאה"], ["2026-01-01", "500", ""], ["2026-01-02", "", "80"]])
        tx, _ = M.parse_transactions(p)
        self.assertEqual(sum(t["amount"] for t in tx if t["kind"] == "income"), 500)
        self.assertEqual(sum(t["amount"] for t in tx if t["kind"] == "expense"), 80)

    def test_gross_only_is_divided_for_murshe(self):
        p = write_csv([["תאריך", "סכום כולל מע\"מ"], ["2026-01-01", "1180"]])
        tx, notes = M.parse_transactions(p, "murshe")
        self.assertAlmostEqual(tx[0]["amount"], 1000)
        self.assertTrue(notes)

    def test_gross_not_divided_for_patur(self):
        p = write_csv([["תאריך", "סכום כולל מע\"מ"], ["2026-01-01", "1180"]])
        tx, _ = M.parse_transactions(p, "patur")
        self.assertAlmostEqual(tx[0]["amount"], 1180)

    def test_negative_amount_without_type_is_expense(self):
        p = write_csv([["date", "amount"], ["2026-02-01", "-300"]])
        tx, _ = M.parse_transactions(p)
        self.assertEqual(tx[0]["kind"], "expense")

    def test_missing_amount_column_fails_loudly(self):
        p = write_csv([["תאריך", "תיאור"], ["2026-01-01", "x"]])
        with self.assertRaises(ValueError):
            M.parse_transactions(p)

    def test_template_roundtrip(self):
        d = tempfile.mkdtemp()
        path = os.path.join(d, "t.xlsx")
        M.write_template(path)
        tx, _ = M.parse_transactions(path)
        self.assertEqual(len(tx), 2)
        prof = M.load_profile(None, path)
        self.assertEqual(prof["business_type"], "murshe")

    def test_sample_runs_end_to_end(self):
        d = tempfile.mkdtemp()
        rc = M.main(["check", "--data", os.path.join(EX, "sample-freelancer.csv"),
                     "--profile", os.path.join(EX, "sample-profile.json"),
                     "--as-of", "2026-06-30", "--out", d, "--outputs", "choices,line,letter,excel,remind",
                     "--scenario", "pessimistic"])
        self.assertEqual(rc, 0)
        self.assertTrue(os.path.exists(os.path.join(d, "בדיקת-מקדמות.xlsx")))
        self.assertTrue(os.path.exists(os.path.join(d, "תזכורת-בדיקת-מקדמות.ics")))


if __name__ == "__main__":
    unittest.main()


class ReviewFindings(unittest.TestCase):
    """ממצאי הסקירה של Skills IL (issue #2)."""

    def test_child_points_by_age_band(self):
        # הדוגמה מהסקיל: אישה עם ילדים בני 3 ו-7 = 8.25
        self.assertEqual(M.credit_points({"gender": "woman", "children_birth_years": "2023, 2019"}, R), 8.25)
        # אב: שנת לידה 2.5, בן 6 = 1.0, שנת 18 = 0
        self.assertEqual(M.credit_points({"gender": "man", "children_birth_years": [2026, 2020, 2008]}, R), 5.75)
        # בני 1-2 = 4.5, האם מקבלת 0.5 בשנת ה-18
        self.assertEqual(M.credit_points({"gender": "woman", "children_birth_years": [2025, 2008]}, R), 2.75 + 4.5 + 0.5)
        self.assertEqual(M.credit_points({"gender": "man", "children": 0}, R), 2.25)
        self.assertEqual(M.credit_points({"gender": "man", "credit_points": 7}, R), 7.0)

    def test_children_lower_tax(self):
        tx = flat_year(30000, 5000)
        base = {"business_type": "murshe", "gender": "woman", "mikdamot_rate_percent": 10, "bl_monthly_advance": 3000}
        a = M.check(tx, dict(base, children=0), R, dt.date(2026, 6, 30))
        b = M.check(tx, dict(base, children_birth_years="2025,2023"), R, dt.date(2026, 6, 30))
        diff = a["scenarios"]["expected"]["income_tax"] - b["scenarios"]["expected"]["income_tax"]
        self.assertAlmostEqual(diff, (4.5 + 3.5) * R["credit_point_value"], delta=1)

    def test_children_unknown_is_asked(self):
        res = M.check(flat_year(20000), {"business_type": "murshe", "mikdamot_rate_percent": 5}, R, dt.date(2026, 6, 30))
        self.assertTrue(res.get("children_unknown"))
        res = M.check(flat_year(20000), {"business_type": "murshe", "children": 0}, R, dt.date(2026, 6, 30))
        self.assertFalse(res.get("children_unknown"))

    def test_unknown_types_not_counted_as_income(self):
        p = write_csv([["תאריך", "סוג", "סכום לפני מע\"מ"],
                       ["2026-01-10", "חשבונית מס", "10000"],
                       ["2026-02-03", "הוצאה - דלק", "500"],
                       ["2026-02-05", "רכישת ציוד", "3000"],
                       ["2026-02-06", "קבלן משנה", "2000"]])
        tx, notes = M.parse_transactions(p)
        inc = sum(t["amount"] for t in tx if t["kind"] == "income")
        exp = sum(t["amount"] for t in tx if t["kind"] == "expense")
        self.assertEqual(inc, 10000)
        self.assertEqual(exp, 500)
        q = [n for n in notes if n.startswith(M.UNKNOWN_PREFIX)]
        self.assertEqual(len(q), 1)
        self.assertIn("רכישת ציוד", q[0])
        self.assertIn("קבלן משנה", q[0])

    def test_invoice_and_receipt_not_double_counted(self):
        p = write_csv([["תאריך", "סוג", "סכום לפני מע\"מ"],
                       ["2026-01-10", "חשבונית מס", "10000"],
                       ["2026-01-12", "קבלה", "10000"]])
        tx, notes = M.parse_transactions(p)
        self.assertEqual(sum(t["amount"] for t in tx if t["kind"] == "income"), 10000)
        self.assertTrue(any("קבלות" in n for n in notes))

    def test_receipts_only_are_income(self):
        # עוסק פטור מוציא קבלות בלבד: הן ההכנסה
        p = write_csv([["תאריך", "סוג", "סכום"], ["2026-01-10", "קבלה", "4000"], ["2026-02-10", "קבלה", "6000"]])
        tx, _ = M.parse_transactions(p, "patur")
        self.assertEqual(sum(t["amount"] for t in tx if t["kind"] == "income"), 10000)

    def test_credit_note_reduces_income(self):
        p = write_csv([["תאריך", "סוג", "סכום"], ["2026-01-10", "חשבונית", "10000"], ["2026-01-20", "חשבונית זיכוי", "1500"]])
        tx, _ = M.parse_transactions(p)
        self.assertEqual(sum(t["amount"] for t in tx if t["kind"] == "income"), 8500)

    def test_withholding_reduces_gap(self):
        tx = flat_year(30000, 0)
        base = {"business_type": "murshe", "children": 0, "mikdamot_rate_percent": 5, "bl_monthly_advance": 3000}
        a = M.check(tx, base, R, dt.date(2026, 6, 30))
        b = M.check(tx, dict(base, withholding_ytd=9000), R, dt.date(2026, 6, 30))
        # 9,000 עד יוני, ובאותו שיעור עד סוף השנה = 18,000
        self.assertAlmostEqual(a["scenarios"]["expected"]["gap_tax"] - b["scenarios"]["expected"]["gap_tax"], 18000, delta=1)

    def test_lowering_lines(self):
        tx = flat_year(15000, 3000)
        prof = {"business_type": "murshe", "children": 0, "mikdamot_rate_percent": 25, "bl_monthly_advance": 6000}
        res = M.check(tx, prof, R, dt.date(2026, 4, 30))
        tax, bl = M.recommendation(res, prof, "expected")
        self.assertIn("להוריד", tax)
        self.assertIn("הצמדה וריבית", tax)
        self.assertIn("דמי לידה", bl)

    def test_year_end_pension_alternative(self):
        tx = flat_year(40000, 2000)
        prof = {"business_type": "murshe", "children": 0, "mikdamot_rate_percent": 3, "bl_monthly_advance": 1000}
        res = M.check(tx, prof, R, dt.date(2026, 10, 31))
        tax, _ = M.recommendation(res, prof, "expected")
        self.assertIn("חד-פעמי", tax)
        self.assertIn("קרן השתלמות", tax)

    def test_employee_bl_classification_line(self):
        tx = flat_year(10000, 0)
        prof = {"business_type": "murshe", "children": 0, "annual_salary": 120000, "mikdamot_rate_percent": 5, "bl_monthly_advance": 500}
        res = M.check(tx, prof, R, dt.date(2026, 6, 30))
        self.assertIn("הכנסה שלא מעבודה", M.render_letter(res, prof))
        prof.pop("annual_salary")
        res = M.check(tx, prof, R, dt.date(2026, 6, 30))
        self.assertNotIn("הכנסה שלא מעבודה", M.render_letter(res, prof))
