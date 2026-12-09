"""Расчёт показателей Good Point за один месяц из трёх Excel-выгрузок.

  python3 scripts/compute.py 2026-11 <психологи.xlsx> <стажёры.xlsx> <новые_контакты.xlsx> > month.json

Если стажёров в месяце не было, вместо файла стажёров передайте «-».

Столбцы ищутся по названию. Если в выгрузке нет «Дата создания» или PROMOCODE,
недельная/дневная динамика и промокоды за этот месяц будут пустыми (null).
"""
import sys, re, json, datetime as dt
from collections import Counter, defaultdict
from urllib.parse import urlparse, parse_qs
import openpyxl


def rows(path):
    ws = openpyxl.load_workbook(path, data_only=True).active
    it = ws.iter_rows(values_only=True)
    head = [str(h).strip() if h is not None else "" for h in next(it)]
    return head, [r for r in it if any(v is not None for v in r)]


def pdate(s):
    if isinstance(s, dt.datetime): return s.date()
    return dt.datetime.strptime(str(s).strip(), "%d.%m.%Y %H:%M:%S").date()


def week_key(d):  # понедельник недели
    return d - dt.timedelta(days=d.weekday())


# ---------- имена специалистов ----------
ALIASES = {  # варианты написания одного и того же специалиста (подтверждены)
    "настя осипова": "Анастасия Осипова",
    "даша бахтеева": "Дарья Бахтеева",
    "ксюша карпова": "Ксения Карпова",
}


def norm_name(s):
    s = re.sub(r"\s+", " ", str(s)).strip()
    key = s.lower().replace("ё", "е")
    if key in ALIASES: return ALIASES[key]
    return " ".join(w[:1].upper() + w[1:].lower() for w in s.split(" "))


def kind_of(text):
    t = text.lower()
    return ("Семейная" if "семейн" in t else "Детская" if "детск" in t
            else "Очная" if "очн" in t else "Индивидуальная")


P_BOOK = re.compile(r"^\s*\d{1,2} \S+ \d{1,2}:\d{2} - \d+x\d+ = \d+\s+(.+?)\s*$")   # 12 октября 20:00 - 1x4400 = 4400 Имя
P_NAME_DATE = re.compile(r"^\s*([^\d]+?)\s+\d{1,2} \S+ \d{1,2}:\d{2}\s*$")          # Имя 27 ноября 17:00
P_PAY = re.compile(r"^\s*(Оплата [^\d]*?консультации(?: онлайн)?)\s+([^\d]+?)(?:\s+-\s+\d+x\d+ = \d+)?\s*$")
P_PACK = re.compile(r"^\s*Пакет \d+")
P_TAIL_NAME = re.compile(r"([А-ЯЁA-Zа-яёa-z]+ [А-ЯЁA-Zа-яёa-z]+)\s*$")


def parse_psy(text):
    """-> (специалист, тип консультации). Одна строка = одна сессия (пакет = одна строка)."""
    text = str(text)
    m = P_BOOK.match(text)
    if m: return norm_name(m.group(1)), "Индивидуальная"
    if P_PACK.match(text):
        m = P_TAIL_NAME.search(text)
        if m: return norm_name(m.group(1)), "Пакет консультаций"
    m = P_PAY.match(text)
    if m: return norm_name(m.group(2)), kind_of(m.group(1))
    m = P_NAME_DATE.match(text)
    if m: return norm_name(m.group(1)), "Индивидуальная"
    if not re.search(r"\d", text) and not text.lower().startswith(("оплата", "пакет")):
        return norm_name(text), "Индивидуальная"   # только имя специалиста
    raise ValueError("Не распознана строка: " + text)


def col(head, *names):
    for n in names:
        if n in head: return head.index(n)
    return None


def val(r, i):
    if i is None: return None
    v = r[i]
    return str(v).strip() or None if v is not None else None


def compute(month, psy_path, tr_path, new_path):
    y, mo = map(int, month.split("-"))
    m_start = dt.date(y, mo, 1)
    m_end = (dt.date(y + mo // 12, mo % 12 + 1, 1) - dt.timedelta(days=1))
    out = {"month": month, "has_dates": False, "has_promo": False}

    # ---- психологи
    h, data = rows(psy_path)
    i_d, i_txt, i_pr = col(h, "Дата создания"), col(h, "Дата записи 1"), col(h, "PROMOCODE")
    assert i_txt is not None, h
    psy = []
    for r in data:
        if r[i_txt] is None: continue
        name, kind = parse_psy(r[i_txt])
        psy.append(dict(d=pdate(r[i_d]) if i_d is not None and r[i_d] else None,
                        name=name, kind=kind, promo=val(r, i_pr)))
    # ---- стажёры («-» — стажёров в месяце не было)
    has_tr = tr_path != "-"
    h, data = rows(tr_path) if has_tr else (["Этап сделки"], [])
    i_n, i_d2, i_pr2 = col(h, "Этап сделки"), col(h, "Дата создания"), col(h, "PROMOCODE")
    i_src, i_med, i_cmp = col(h, "utm_source"), col(h, "utm_medium"), col(h, "utm_campaign")
    tr = []
    for r in data:
        if not r[i_n]: continue
        tr.append(dict(d=pdate(r[i_d2]) if i_d2 is not None and r[i_d2] else None,
                       name=norm_name(r[i_n]), promo=val(r, i_pr2),
                       utm_source=val(r, i_src), utm_medium=val(r, i_med), utm_campaign=val(r, i_cmp)))
    # ---- новые контакты
    h, data = rows(new_path)
    assert h[0] == "Сделки", h
    # сделка = список заявок; заявка — ссылка на страницу, Telegram-бот или другая форма без ссылки
    def lead(item):
        u = re.search(r"https?://[^\s,]+", item)
        if u: return u.group(0)
        return "tg-bot" if item.strip().lower().startswith("telegram") else "other"
    deals = [[lead(x) for x in re.split(r",\s*(?=Lead from:|Заявка |Telegram)", str(r[0])) if x.strip()]
             for r in data if r[0] and str(r[0]).strip()]

    has_dates = all(x["d"] for x in psy) and (not has_tr or (i_d2 is not None and all(x["d"] for x in tr)))
    has_promo = i_pr is not None and (not has_tr or i_pr2 is not None)
    out["has_dates"], out["has_promo"], out["has_tr"] = has_dates, has_promo, has_tr
    out["period"] = dict(start=m_start.isoformat(), end=m_end.isoformat())

    weeks, days = [], []
    if has_dates:
        w = week_key(m_start)
        while w <= m_end:
            a, b = max(w, m_start), min(w + dt.timedelta(days=6), m_end)
            weeks.append(dict(key=w.isoformat(), start=a.isoformat(), end=b.isoformat(), days=(b - a).days + 1))
            w += dt.timedelta(days=7)
        days = [(m_start + dt.timedelta(days=i)).isoformat() for i in range((m_end - m_start).days + 1)]
    out["weeks"], out["days"] = weeks or None, days or None

    def weekly(items, keyf=None):
        if not has_dates: return None
        res = defaultdict(Counter)
        for x in items: res[keyf(x) if keyf else "all"][week_key(x["d"]).isoformat()] += 1
        return {k: [v.get(w["key"], 0) for w in weeks] for k, v in res.items()}

    def daily(items):
        if not has_dates: return None
        c = Counter(x["d"].isoformat() for x in items)
        return [c.get(d, 0) for d in days]

    wp, wt = weekly(psy), weekly(tr)
    out["psy"] = dict(total=len(psy), by_name=Counter(x["name"] for x in psy).most_common(),
                      weekly_total=wp["all"] if wp else None,
                      weekly_by_name=weekly(psy, lambda x: x["name"]), daily=daily(psy),
                      kinds=Counter(x["kind"] for x in psy).most_common(),
                      pack_rows=sum(x["kind"] == "Пакет консультаций" for x in psy))
    out["tr"] = dict(total=len(tr), by_name=Counter(x["name"] for x in tr).most_common(),
                     weekly_total=wt["all"] if wt else None,
                     weekly_by_name=weekly(tr, lambda x: x["name"]), daily=daily(tr))
    if not has_tr: out["tr"] = None
    out["tr_utm_source"] = None if not has_tr else Counter(x["utm_source"] or "Не указан" for x in tr).most_common()
    out["tr_utm_combo"] = None if not has_tr else Counter(
        " / ".join(v or "—" for v in (x["utm_source"], x["utm_medium"], x["utm_campaign"]))
        for x in tr if x["utm_source"] or x["utm_medium"] or x["utm_campaign"]).most_common()

    if has_promo:
        promo = defaultdict(lambda: [0, 0])
        for x in psy:
            if x["promo"]: promo[x["promo"]][0] += 1
        for x in tr:
            if x["promo"]: promo[x["promo"]][1] += 1
        pw, tw = weekly([x for x in psy if x["promo"]]), weekly([x for x in tr if x["promo"]])
        out["promo"] = dict(psy_rows=sum(1 for x in psy if x["promo"]), tr_rows=sum(1 for x in tr if x["promo"]),
                            codes=sorted(([k, a, b] for k, (a, b) in promo.items()), key=lambda r: -(r[1] + r[2])),
                            weekly_psy=(pw or {}).get("all", [0] * len(weeks)) if has_dates else None,
                            weekly_tr=(tw or {}).get("all", [0] * len(weeks)) if has_dates else None)
    else:
        out["promo"] = None

    # новые контакты: источник — по ПЕРВОЙ ссылке в сделке
    def page_type(u):
        path = urlparse(u).path.strip("/").lower()
        if path == "trainee1": return "Запись к стажёрам (/trainee1)"
        if path == "interns-program": return "Программа стажёров (/interns-program)"
        if path == "pay": return "Страница оплаты (/pay)"
        if path in ("specialists", "depression"): return "Каталог и подборки специалистов"
        if path in ("", "contacts", "user_agreement"): return "Главная и служебные страницы"
        return "Личная страница психолога"

    def utm_src(u):
        return parse_qs(urlparse(u.split("#")[0]).query).get("utm_source", [None])[0]

    by_type, first_path, src, per = Counter(), Counter(), Counter(), Counter()
    for urls in deals:
        first = urls[0]
        if first in ("tg-bot", "other"):
            label = "Telegram-бот" if first == "tg-bot" else "Другое (без ссылки)"
            by_type[label] += 1; first_path[label] += 1; src["Не указан"] += 1
        else:
            by_type[page_type(first)] += 1
            first_path["/" + urlparse(first).path.strip("/")] += 1
            src[utm_src(first) or "Не указан"] += 1
        per[len(urls)] += 1
    out["new"] = dict(total=len(deals), leads_total=sum(map(len, deals)), by_type=by_type.most_common(),
                      first_path=first_path.most_common(), utm_source=src.most_common(),
                      leads_per_deal=sorted(per.items()))
    return out


if __name__ == "__main__":
    json.dump(compute(*sys.argv[1:5]), sys.stdout, ensure_ascii=False, indent=1)
