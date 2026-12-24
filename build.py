#!/usr/bin/env python3
"""讀 content.xlsx，產生整個網站到 _site/。用法：python3 build.py"""
import re, shutil, sys
from datetime import date, datetime
from html import escape
from pathlib import Path
from urllib.parse import quote
import openpyxl

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "_site"
warnings = []


def text(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def rows(wb, name):
    """第一列是欄位名稱，之後每列一筆；整列空白就跳過。"""
    if name not in wb.sheetnames:
        sys.exit(f"✗ content.xlsx 找不到「{name}」分頁，請不要改分頁名稱")
    it = wb[name].iter_rows()
    head = [text(c.value) for c in next(it)]
    out = []
    for n, r in enumerate(it, 2):
        d = {h: text(c.value) for h, c in zip(head, r) if h}
        for h, c in zip(head, r):  # 貼上的文字若帶超連結，也接受
            if h == "連結" and c.hyperlink and c.hyperlink.target and not d[h].startswith("http"):
                d[h] = c.hyperlink.target
        if any(d.values()):
            d["_at"] = f"「{name}」第 {n} 列"
            out.append(d)
    return out


def year(s):
    m = re.search(r"(?:19|20)\d\d", s)
    return m.group() if m else "年份未填"


def newest(items, key):
    return sorted(items, key=lambda d: d.get(key, "").replace("/", "-"), reverse=True)


def url(d, key):
    u = d.get(key, "")
    if u and not re.match(r"https?://", u):
        warnings.append(f"{d['_at']}：{key}要以 http:// 或 https:// 開頭，已略過「{u}」")
        return ""
    return u


def file(d, key="檔案"):
    f = d.get(key, "")
    if not f:
        return ""
    if f.startswith(("http://", "https://")):
        return f
    if "/" in f or not (ROOT / "files" / f).is_file():
        warnings.append(f"{d['_at']}：files 資料夾裡沒有「{f}」，網站上先不放連結")
        return ""
    return "files/" + quote(f)


def a(href, label, cls=""):
    ext = ' target="_blank" rel="noopener"' if href.startswith("http") else ""
    c = f' class="{cls}"' if cls else ""
    return f'<a{c} href="{escape(href)}"{ext}>{escape(label)}</a>'


NAV = [("index.html", "Home"), ("research.html", "Research"), ("cv.html", "CV"),
       ("student.html", "Student"), (None, "Voice Tank"), ("others.html", "Others")]


def page(info, fn, title, body):
    links = []
    for href, label in NAV:
        if href is None:
            if info["voicetank"]:
                links.append(f'<a href="{escape(info["voicetank"])}" target="_blank" rel="noopener" '
                             f'aria-label="Voice Tank（另開新分頁）">{label} ↗</a>')
        else:
            cur = ' aria-current="page"' if href == fn else ""
            links.append(f'<a href="{href}"{cur}>{label}</a>')
    name = escape(info["姓名"])
    full = name if fn == "index.html" else f"{escape(title)}｜{name}"
    (OUT / fn).write_text(f"""<!doctype html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{full}</title>
<meta name="description" content="{escape(info['簡介'][:120])}">
<link rel="stylesheet" href="assets/style.css">
</head>
<body class="{fn.removesuffix('.html')}">
<a class="skip" href="#main">跳到主要內容</a>
<header><div class="wrap bar">
<a class="site" href="index.html">{name}</a>
<nav aria-label="主選單">{''.join(links)}</nav>
</div></header>
<main id="main" class="wrap">
{body}
</main>
<footer class="wrap">最後更新：{date.today():%Y-%m-%d}</footer>
</body>
</html>
""", encoding="utf-8")


def catalogue(items):
    """依年份分組的清單。items: (年份, html)"""
    if not items:
        return '<p class="empty">內容整理中。</p>'
    h = []
    for y in dict.fromkeys(i[0] for i in items):
        h.append(f'<section class="year"><h2>{escape(y)}</h2><ul>')
        h += [f"<li>{b}</li>" for yy, b in items if yy == y]
        h.append("</ul></section>")
    return "\n".join(h)


def joined(*parts):
    return "，".join(escape(p) for p in parts if p)


def main():
    wb = openpyxl.load_workbook(ROOT / "content.xlsx", data_only=True)
    raw = {r["欄位"]: r for r in rows(wb, "基本資料")}
    info = {k: raw.get(k, {}).get("內容", "") for k in ("姓名", "英文姓名", "職稱", "簡介", "Email", "思想坦克連結")}
    info["voicetank"] = url({"思想坦克連結": info["思想坦克連結"], "_at": "「基本資料」"}, "思想坦克連結")

    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir()
    shutil.copytree(ROOT / "assets", OUT / "assets")
    shutil.copytree(ROOT / "files", OUT / "files", ignore=shutil.ignore_patterns(".*", "說明.txt"))

    # Home
    def timeline(items, main_key, sub_key):
        if not items:
            return '<p class="empty">內容整理中。</p>'
        return '<dl class="time">' + "".join(
            f'<div><dt>{escape(d.get("期間", ""))}</dt><dd><strong>{escape(d.get(main_key, ""))}</strong>'
            f'<span>{escape(d.get(sub_key, ""))}</span></dd></div>' for d in items) + "</dl>"

    # 補助單位以「國科會」開頭的列入國科會計畫，其餘列入其他計畫
    nstc, other = [], []
    for d in rows(wb, "計畫"):
        (nstc if d.get("補助單位與角色", "").startswith("國科會") else other).append(d)
    grants = "".join(f"<h3>{h}</h3>{timeline(g, '計畫名稱', '補助單位與角色')}"
                     for h, g in (("國科會計畫", nstc), ("其他計畫", other)) if g)

    about = "".join(f"<p>{escape(p)}</p>" for p in info["簡介"].splitlines() if p.strip())
    mail = f'<p>{a("mailto:" + info["Email"], info["Email"])}</p>' if info["Email"] else ""
    page(info, "index.html", "Home", f"""<div class="intro"><h1>{escape(info['姓名'])}</h1>
<p class="en" lang="en">{escape(info['英文姓名'])}</p><p class="role">{escape(info['職稱'])}</p></div>
<section class="block" id="about"><h2>About</h2><div class="prose">{about}{mail}</div></section>
<section class="block" id="experience"><h2>Experience</h2><div><h3>職務</h3>{timeline(rows(wb, "職務"), "職稱", "單位")}
{grants}</div></section>
<section class="block" id="education"><h2>Education</h2><div>{timeline(rows(wb, "學歷"), "學位", "學校")}</div></section>""")

    # Research
    items = []
    for d in newest(rows(wb, "出版品"), "年份"):
        link, f = url(d, "連結"), file(d)
        t = d.get("題名", "")
        buy = url(d, "購買連結")
        extra = " ".join(x for x in (a(f, "下載全文") if f else "", a(buy, "購買書籍") if buy else "") if x)
        b = (a(link, t, "t") if link else f'<span class="t">{escape(t)}</span>') + \
            f'<span class="m">{joined(d.get("作者"), d.get("出處"), d.get("類型"))}</span>{extra}'
        items.append((year(d.get("年份", "")), b))
    page(info, "research.html", "Research", "<h1>Research</h1>" + catalogue(items))

    # CV
    cards = []
    for d in rows(wb, "CV"):
        f, label = file(d), escape(d.get("語言", "") + " CV")
        if f:
            day = f'<span class="m">最近更新：{escape(d["更新日期"])}</span>' if d.get("更新日期") else ""
            act = (f'<span class="act"><a href="{escape(f)}" target="_blank" rel="noopener" aria-label="開啟 {label}">開啟</a>'
                   f'<a href="{escape(f)}" download aria-label="下載 {label}">下載</a></span>')
        else:
            day, act = '<span class="m">檔案準備中</span>', ""
        cards.append(f'<li><span class="t">{label}</span>{day}{act}</li>')
    page(info, "cv.html", "CV", f'<h1>CV</h1><ul class="plain">{"".join(cards)}</ul>')

    # Student
    items = []
    for d in newest(rows(wb, "學生"), "畢業年份"):
        link, t = url(d, "連結"), d.get("論文題目", "")
        b = (a(link, t, "t") if link else f'<span class="t">{escape(t)}</span>') + \
            f'<span class="m">{joined(d.get("姓名"), d.get("系所"), d.get("學位"), "與" + d["共同指導"] + "共同指導" if d.get("共同指導") else "")}</span>'
        items.append((year(d.get("畢業年份", "")), b))
    page(info, "student.html", "Student", "<h1>Student</h1>" + catalogue(items))

    # Others（社論與其他文章）
    items, seen = [], {}
    for d in newest(rows(wb, "文章"), "日期"):
        link, bak, t = url(d, "連結"), url(d, "備份連結"), d.get("標題", "")
        if not t:
            warnings.append(f"{d['_at']}：沒有標題，訪客只會看到網址")
            t = link
        if link and link in seen:
            warnings.append(f"{d['_at']}：網址和{seen[link]}重複")
        seen[link] = d["_at"]
        b = (a(link, t, "t") if link else f'<span class="t">{escape(t)}</span>') + \
            f'<span class="m">{joined(d.get("來源"), d.get("日期"), d.get("主題"))}</span>' + (a(bak, "備份頁") if bak else "")
        items.append((year(d.get("日期", "")), b))
    page(info, "others.html", "Others", "<h1>Others</h1><p class=\"lead\">社論、專欄與其他文章</p>"
         + catalogue(items))

    left = [ws.title for ws in wb if ws.title != "說明" and any("範例" in text(c.value) for r in ws.iter_rows() for c in r)]
    if left:
        warnings.append("還有「範例」內容沒換掉的分頁：" + "、".join(left))
    for w in warnings:
        print("⚠", w)
    print(f"✓ 完成，請打開 _site/index.html 預覽（文章 {len(items)} 篇）")


if __name__ == "__main__":
    main()
