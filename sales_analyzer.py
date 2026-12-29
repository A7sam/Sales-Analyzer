# -*- coding: utf-8 -*-
"""
محلل المبيعات: يقرأ ملف Excel أو CSV ويطلع تقرير عربي مفهوم مع نصائح.
التثبيت:  pip install openpyxl
التشغيل:  python sales_analyzer.py            (تفتح نافذة اختيار الملف)
          python sales_analyzer.py sales.xlsx
"""
import sys, re, html, csv, math, webbrowser
from pathlib import Path
from datetime import date, datetime, timedelta
import openpyxl

# أسماء الأعمدة المحتملة. إذا ملفك فيه اسم مختلف أضفه هنا
COLUMNS = {
    "date":    ["التاريخ", "تاريخ", "date"],
    "product": ["المنتج", "منتج", "الصنف", "صنف", "اسم المادة", "product", "item"],
    "qty":     ["الكمية", "كمية", "العدد", "quantity", "qty"],
    "price":   ["سعر الوحدة", "السعر", "سعر", "unit price", "price"],
    "total":   ["الإجمالي", "اجمالي", "المجموع", "المبلغ", "قيمة المبيعات", "المبيعات", "total", "amount", "sales", "revenue"],
    "cost":    ["تكلفة الوحدة", "سعر التكلفة", "التكلفة", "unit cost", "cost"],
    "branch":  ["الفرع", "فرع", "المدينة", "branch", "city"],
    "seller":  ["البائع", "المندوب", "الموظف", "salesperson", "seller"],
}
DAYS = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"]

UNKNOWN = "غير محدد"
AR = str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789.")

def clean(v):
    if v is None: return ""
    if not isinstance(v, str): return v
    return " ".join(re.sub("[\u200b-\u200f\u061c\ufeff]", "", v).split())

def norm(v):
    s = str(v).strip().lower().replace("_", " ")
    return re.sub("[أإآ]", "ا", s).replace("ة", "ه")

def find_columns(head):
    found, used = {}, set()
    for exact in (True, False):          # تطابق كامل أولاً ثم جزئي
        for key, names in COLUMNS.items():
            if key in found: continue
            for name in map(norm, names):
                i = next((i for i, h in enumerate(head) if i not in used and h != "" and
                          (norm(h) == name if exact else name in norm(h))), None)
                if i is not None:
                    found[key] = i; used.add(i); break
    return found

def number(v):
    if isinstance(v, (int, float)): return float(v)
    s = re.sub(r"[^\d.\-]", "", str(v).translate(AR)).strip(".")
    try: return float(s)
    except ValueError: return math.nan

def parse_date(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, (int, float)):
        return date(1899, 12, 30) + timedelta(days=int(v)) if 30000 < v < 60000 else None
    t = str(v).translate(AR)
    a = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$", t)
    if a: y, m, d = map(int, a.groups())
    else:
        a = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?: .*)?$", t)
        if not a: return None
        d, m, y = map(int, a.groups())
    try: return date(y, m, d) if 2000 <= y <= 2100 else None
    except ValueError: return None

def read_file(path):
    if path.lower().endswith(".csv"):
        for enc in ("utf-8-sig", "cp1256"):
            try:
                with open(path, encoding=enc, newline="") as f: return list(csv.reader(f))
            except UnicodeDecodeError: pass
        raise ValueError("ترميز ملف CSV غير معروف.")
    wb = openpyxl.load_workbook(path, data_only=True)
    return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]

def money(x): return f"{math.floor(x + 0.5):,} ريال"

def analyze(raw):
    # ١. صف العناوين ثم التنظيف
    start = next((i for i, r in enumerate(raw[:10])
                  if sum(isinstance(v, str) and bool(v.strip()) for v in r) > 1), 0)
    raw = raw[start:]
    if not raw: raise ValueError("الملف فاضي.")
    width = max(map(len, raw))
    table = [[clean(v) for v in r] + [""] * (width - len(r)) for r in raw]
    c = find_columns(table[0])
    if "total" not in c and not {"qty", "price"} <= set(c):
        raise ValueError("لازم عمود «الإجمالي»، أو «الكمية» مع «السعر».")
    seen, d = set(), []
    dupes = skipped = bad_dates = 0
    bad_sum = 0.0
    for r in table[1:]:
        if all(v == "" for v in r): continue
        if tuple(r) in seen: dupes += 1; continue
        seen.add(tuple(r))
        if any(k in c and re.search("الإجمالي|الاجمالي|المجموع|total", str(r[c[k]]), re.I)
               for k in ("product", "date")): continue
        t = number(r[c["total"]]) if "total" in c else number(r[c["qty"]]) * number(r[c["price"]])
        if not math.isfinite(t): skipped += 1; continue
        o = {"t": t}
        for k in ("product", "branch", "seller"):
            if k in c: o[k] = str(r[c[k]]) if r[c[k]] != "" else UNKNOWN
        if "date" in c:
            o["date"] = parse_date(r[c["date"]])
            if o["date"] is None: bad_dates += 1; bad_sum += t
        if "cost" in c and "qty" in c:
            o["cost"] = number(r[c["cost"]]) * number(r[c["qty"]])
        d.append(o)
    total = sum(o["t"] for o in d)
    if total <= 0: raise ValueError("ما لقيت مبيعات صالحة للتحليل في الملف.")

    def group(key):
        g = {}
        for o in d:
            k = key(o)
            if k is not None: g[k] = g.get(k, 0) + o["t"]
        return sorted(g.items(), key=lambda x: -x[1])
    line = lambda x: f"{x[0]}: {money(x[1])} ({x[1] / total:.1%})"
    known = lambda g: [x for x in g if x[0] != UNKNOWN]

    tips = []
    summary = [f"إجمالي المبيعات {money(total)} من {len(d)} سطر بيع، ومتوسط السطر {money(total / len(d))}."]
    if skipped: summary.append(f"تجاهلت {skipped} سطر بدون قيمة مقروءة.")
    if dupes: summary.append(f"تم حذف {dupes} سطور مكررة بالكامل قبل الحساب. إذا كانت بعضها عمليات بيع حقيقية متشابهة، أضف عمود رقم الفاتورة.")
    if bad_dates: summary.append(f"{bad_dates} سطور تاريخها فاضي أو غير صالح، بقيمة {money(bad_sum)}: محسوبة في الإجمالي، ومستبعدة فقط من تحليل الأشهر والأيام.")
    summary.append("النسب مقربة لمنزلة عشرية واحدة، فقد يختلف مجموعها قليلاً عن 100%.")
    costed = [o for o in d if math.isfinite(o.get("cost", math.nan))]
    sales = sum(o["t"] for o in costed)
    if sales > 0:
        profit = sales - sum(o["cost"] for o in costed)
        summary.append(f"الربح التقريبي {money(profit)} (هامش {profit / sales:.1%})، على اعتبار أن التكلفة للوحدة.")
        if profit / sales < 0.15: tips.append("هامش الربح ضعيف: راجع التسعير أو التكلفة.")
    sections = [("الملخص", summary)]

    if "product" in c:
        p = group(lambda o: o["product"])
        n = max(1, min(3, len(p) // 2))
        sections.append(("أقوى المنتجات", [line(x) for x in p[:n]]))
        if len(p) > 1: sections.append(("أضعف المنتجات", [line(x) for x in p[::-1][:n]]))
        k = known(p)
        if len(k) > 1: tips.append(f"جرّب عرض يجمع «{k[0][0]}» مع «{k[-1][0]}».")
        if k: tips.append(f"«{k[0][0]}» هو الأعلى مبيعاً: لا تخليه ينقطع، واعرضه بمكان واضح.")
        if len(p) > 2 and p[0][0] != UNKNOWN and p[0][1] / total > 0.4:
            tips.append("اعتمادك على منتج واحد كبير، حاول تقوي منتجات ثانية.")

    if any(o.get("date") for o in d):
        m = group(lambda o: f"{o['date']:%Y-%m}" if o.get("date") else None)
        days = group(lambda o: o["date"].weekday() if o.get("date") else None)
        lines = [f"أعلى شهر {m[0][0]} بمبيعات {money(m[0][1])}."]
        if len(m) > 1: lines.append(f"أقل شهر {m[-1][0]} بمبيعات {money(m[-1][1])} (تأكد أنه شهر مكتمل).")
        if len(days) > 1:
            a, b = DAYS[days[0][0]], DAYS[days[-1][0]]
            lines.append(f"أقوى يوم {a}، وأضعف يوم {b}.")
            tips.append(f"سوّ عرض خاص يوم {b}، وزود المخزون يوم {a}.")
        sections.append(("المبيعات عبر الوقت", lines))

    for key, title, tip in (("branch", "الفروع", "شوف وش يميز «{0}» وطبقه في «{1}»."),
                            ("seller", "البائعين", "خل «{0}» يشارك أسلوبه مع «{1}».")):
        if key in c:
            g = group(lambda o: o[key])
            sections.append((title, [line(x) for x in g]))
            q = known(g)
            if len(q) > 1: tips.append(tip.format(q[0][0], q[-1][0]))

    tips.append("اقترح منتج مكمل عند الدفع، وتابع عملاءك السابقين بعروض.")
    top = []
    dated = [o for o in d if o.get("date")]
    ym = lambda o: f"{o['date']:%Y-%m}"
    months = sorted({ym(o) for o in dated})
    if len(months) > 1:
        a, b = months[-2:]
        for key, word in (("product", "المنتج"), ("branch", "الفرع")):
            if key not in c: continue
            worst = None
            for name in dict.fromkeys(o[key] for o in dated):
                if name == UNKNOWN: continue
                prev, last = (sum(o["t"] for o in dated if o[key] == name and ym(o) == m) for m in (a, b))
                drop = prev - last
                if drop > 0 and (worst is None or drop > worst[1]): worst = (name, drop, prev)
            if worst:
                top.append(f"مبيعات {word} «{worst[0]}» نزلت {money(worst[1])} ({worst[1] / worst[2]:.1%}) من شهر {a} إلى {b}: راجع السبب، وتأكد أن الشهر مكتمل.")
    n = 3 - len(top)
    top += tips[:n]
    del tips[:n]
    sections.insert(1, ("أهم 3 أشياء تسويها", top))
    sections.append(("نصائح لزيادة المبيعات", tips))
    return sections

def save_report(sections, out):
    body = "".join(f"<h2>{html.escape(t)}</h2><ul>" +
                   "".join(f"<li>{html.escape(l)}</li>" for l in lines) + "</ul>"
                   for t, lines in sections)
    out.write_text(f"""<!doctype html><html lang="ar" dir="rtl"><meta charset="utf-8">
<title>تقرير المبيعات</title><style>body{{font-family:Tahoma,Arial;max-width:750px;margin:30px auto;padding:0 16px;line-height:1.9}}
h2{{color:#0b6e4f;border-bottom:2px solid #ddd}}</style><h1>تقرير المبيعات</h1>{body}</html>""", encoding="utf-8")

def main():
    if len(sys.argv) > 1:
        path = sys.argv[1]
    else:
        from tkinter import Tk, filedialog
        root = Tk(); root.withdraw()
        path = filedialog.askopenfilename(filetypes=[("ملفات المبيعات", "*.xlsx *.xlsm *.csv")])
        root.destroy()
    if not path: return
    try:
        sections = analyze(read_file(path))
    except Exception as e:
        print("خطأ:", e); input("اضغط Enter للخروج..."); return
    out = Path(path).with_name(Path(path).stem + "_report.html").resolve()
    save_report(sections, out)
    print("تم حفظ التقرير:", out)
    webbrowser.open(out.as_uri())

if __name__ == "__main__":
    main()
