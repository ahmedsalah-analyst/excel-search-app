<div dir="rtl">

# بحث في Excel و MySQL

**برنامج ديسكتوب صغير بيدوّر في أي ملف Excel أو CSV أو جدول MySQL: تكتب كلمة، والصفوف اللي فيها الكلمة
تظهر على طول.**

> **للكمبيوتر (ويندوز).**

## بيعمل إيه

- **«اختر ملف»**: تفتح ملف Excel أو CSV، وتختار الشيت.
- **«تحميل جداول MySQL»**: تكتب بيانات الاتصال وتختار جدول، وبياناته تتعرض (لحد 100 ألف صف).
- **البحث**: أول ما تكتب، بيدوّر في **كل الأعمدة**، ومش فارق معاه الحروف كابيتال ولا سمول، والرموز زي `(` بتتدوّر
  عليها كنص عادي.
- تحدد عدد الصفوف والأعمدة اللي تتعرض، وتتنقّل بين الأعمدة بالأسهم ← →.
- البرنامج بيفتح على الشاشة كلها: زرار **«خروج»** أو **Esc** بيقفله.

## التشغيل

</div>

```bash
pip install -r requirements.txt
python optimized_search_app.py
```

<div dir="rtl">

**الترخيص:** MIT.

</div>

---

**English:** a small Tkinter desktop app (Windows) that searches any Excel/CSV sheet or MySQL table: type a word and every row containing it in any column shows up instantly (case-insensitive, symbols treated as plain text). Choose how many rows and columns to show and scroll through columns. Run `pip install -r requirements.txt`, then `python optimized_search_app.py`. Esc or the exit button closes the full-screen window.
