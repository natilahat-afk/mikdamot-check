# בדיקת מקדמות לעצמאים

סקיל לסוכני AI (Claude ודומיו) שבודק כל חודש אם המקדמות למס הכנסה ולביטוח לאומי מתאימות למה שהעצמאי באמת מרוויח, ומכין שאלה מדויקת לרואה החשבון.

**אינו ייעוץ מס.** החישוב המחייב הוא של רשות המסים ושל ביטוח לאומי.

## מה מקבלים
- 🚦 שורה ברמזור: "אתה בדרך להפרש של כ-16,000 ₪ בסוף השנה"
- 🔀 שלושה תרחישים (שמרני · צפוי · אופטימי). העצמאי בוחר אחד
- 📄 מכתב של עמוד לרואה החשבון: התרחיש שנבחר, והמלצה אחת למס הכנסה ואחת לביטוח לאומי
- 📅 המלצה למקדמות של השנה הבאה (מנובמבר)
- 🔔 תזכורת לבדוק שוב בעוד חודשיים
- 📊 אקסל מעודכן, ותבנית ריקה למי שאין לו

## התקנה ב-Claude (הכי פשוט)
1. מורידים את הקובץ: **[mikdamot-check.zip](https://github.com/natilahat-afk/mikdamot-check/releases/latest/download/mikdamot-check.zip)** (לא לפתוח אותו)
2. ב-Claude: הגדרות ← יכולות (Capabilities) ← מוודאים שהרצת קוד פעילה
3. באותו מסך, באזור הסקילים: העלאת סקיל ← בוחרים את הקובץ שהורדתם
4. פותחים שיחה חדשה ומצרפים טבלת הכנסות והוצאות: "תבדוק לי את המקדמות"

## התקנה ב-Claude Code
מעתיקים את התיקייה `mikdamot-check/` (זו שבתוך הריפו) ל-`~/.claude/skills/mikdamot-check`.
דרישות: Python 3.9+ ו-`openpyxl` (רק לאקסל).

## נסו
```
cd mikdamot-check && python3 scripts/mikdamot.py check --data assets/sample-freelancer.csv \
  --profile assets/sample-profile.json --as-of 2026-06-30 --outputs line,letter,excel --out out
```
הדוגמה בדויה לגמרי.

## בדיקות
`python3 -m unittest discover -s tests`

מקורות: `mikdamot-check/references/sources.md` · רישיון MIT · מאת נתי להט
