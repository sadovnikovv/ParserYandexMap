# -*- coding: utf-8 -*-

from __future__ import annotations

import json
import re
import time
from typing import Any, Dict, List, Tuple

import requests
from bs4 import BeautifulSoup

from .config import Settings
from .models import Company
from .selenium_pool import SeleniumPool
from .utils import dedup_keep_order, json_dumps_safe, log, pick_n, safe_str

_PHONE_RE = re.compile(r"\+?\d[\d\s().-]{6,}\d")

_RE_RATING_VALUE = re.compile(r'"ratingValue"\s*:\s*"?([0-9]+(?:[.,][0-9]+)?)"?', re.I)
_RE_REVIEW_COUNT = re.compile(r'"reviewCount"\s*:\s*"?(\d{1,10})"?', re.I)
_RE_REVIEWS_ALT = re.compile(r'"reviewsCount"\s*:\s*"?(\d{1,10})"?', re.I)

# НОВОЕ: кол-во оценок (ratingCount / ratingsCount)
_RE_RATING_COUNT = re.compile(r'"ratingCount"\s*:\s*"?(\d{1,10})"?', re.I)
_RE_RATINGS_COUNT_ALT = re.compile(r'"ratingsCount"\s*:\s*"?(\d{1,10})"?', re.I)

_RE_RATING_ALT = re.compile(r'"rating"\s*:\s*"?([0-9]+(?:[.,][0-9]+)?)"?', re.I)

_RE_HOURS_TEXT_1 = re.compile(r'"Hours"\s*:\s*\{[^{}]*"text"\s*:\s*"([^"]{3,200})"', re.I)
_RE_HOURS_TEXT_2 = re.compile(r'"hours"\s*:\s*\{[^{}]*"text"\s*:\s*"([^"]{3,200})"', re.I)

# Полный недельный график в HTML карточки (JSON-состояние страницы):
# "workingTimeText":"пн-ср 12:00–00:00; чт 12:00–21:00; пт-вс 12:00–00:00"
_RE_WORKING_TIME_TEXT = re.compile(r'"workingTimeText"\s*:\s*"([^"]{1,400})"')
def _extract_json_array_after(html: str, key: str) -> str:
    """Достаёт сбалансированный JSON-массив сразу после "key": [...]."""
    i = (html or "").find('"' + key + '"')
    if i < 0:
        return ""
    j = html.find("[", i + len(key) + 2)
    if j < 0:
        return ""
    depth = 0
    in_str = False
    esc = False
    for k in range(j, min(len(html), j + 20000)):
        ch = html[k]
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
            continue
        if ch == '"':
            in_str = True
        elif ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return html[j : k + 1]
    return ""
_RE_OPENING_HOURS_META = re.compile(
    r'<meta[^>]+itemprop=["\']openingHours["\'][^>]*content=["\']([^"\']+)["\']', re.I
)
_RE_META_DAY = re.compile(r"^(Mo|Tu|We|Th|Fr|Sa|Su)\s+(\d{1,2}:\d{2})-(\d{1,2}:\d{2})$")


def normalize_phone_ru(s: str) -> str:
    s = safe_str(s)
    if not s:
        return ""
    digits = re.sub(r"\D+", "", s)
    if len(digits) == 11 and digits.startswith("8"):
        digits = "7" + digits[1:]
    if len(digits) == 10:
        digits = "7" + digits
    if len(digits) == 11 and digits.startswith("7"):
        return "+" + digits
    return s


def _format_rating_1(x: Any) -> str:
    s = safe_str(x).replace(",", ".")
    if not s:
        return ""
    try:
        v = float(s)
    except Exception:
        return ""
    return f"{v:.1f}".replace(".", ",")


def _digits(s: str) -> str:
    s = safe_str(s)
    return "".join(ch for ch in s if ch.isdigit())


def extract_jsonld_blocks(html: str) -> List[Any]:
    blocks = re.findall(
        r"<script[^>]+type=['\"]application/ld\+json['\"][^>]*>(.*?)</script>",
        html or "",
        flags=re.DOTALL | re.IGNORECASE,
    )
    out: List[Any] = []
    for b in blocks:
        b = (b or "").strip()
        if not b:
            continue
        try:
            out.append(json.loads(b))
        except Exception:
            continue
    return out


def extract_embedded_json_objects(html: str) -> List[Any]:
    """
    Часто у Яндекса встречаются <script type="application/json">...</script>
    и/или window.__SOME_STATE__ = {...}
    """
    out: List[Any] = []

    for b in re.findall(
        r"<script[^>]+type=['\"]application/json['\"][^>]*>(.*?)</script>",
        html or "",
        flags=re.DOTALL | re.IGNORECASE,
    ):
        b = (b or "").strip()
        if not b:
            continue
        try:
            out.append(json.loads(b))
        except Exception:
            continue

    for b in re.findall(
        r"window\.__[A-Z0-9_]{3,}\s*=\s*({.*?})\s*;\s*",
        html or "",
        flags=re.DOTALL,
    ):
        b = (b or "").strip()
        if not b:
            continue
        try:
            out.append(json.loads(b))
        except Exception:
            continue

    return out


def walk_find(obj: Any, key: str) -> List[Any]:
    found: List[Any] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == key:
                found.append(v)
            found.extend(walk_find(v, key))
    elif isinstance(obj, list):
        for it in obj:
            found.extend(walk_find(it, key))
    return found


def parse_rating_counts_from_jsonld(html: str) -> Tuple[str, str, str]:
    """
    Возвращает:
      rating_value, rating_count(оценки), review_count(отзывы)
    """
    rating_value = ""
    rating_count = ""
    review_count = ""

    for o in extract_jsonld_blocks(html):
        for agg in walk_find(o, "aggregateRating"):
            if not isinstance(agg, dict):
                continue

            if not rating_value and agg.get("ratingValue") is not None:
                rating_value = _format_rating_1(agg.get("ratingValue"))

            if not rating_count and agg.get("ratingCount") is not None:
                rating_count = safe_str(agg.get("ratingCount"))

            if not review_count and agg.get("reviewCount") is not None:
                review_count = safe_str(agg.get("reviewCount"))

    # Regex fallback
    if not rating_value:
        m = _RE_RATING_VALUE.search(html or "") or _RE_RATING_ALT.search(html or "")
        if m:
            rating_value = _format_rating_1(m.group(1))

    if not rating_count:
        m = _RE_RATING_COUNT.search(html or "") or _RE_RATINGS_COUNT_ALT.search(html or "")
        if m:
            rating_count = safe_str(m.group(1))

    if not review_count:
        m = _RE_REVIEW_COUNT.search(html or "") or _RE_REVIEWS_ALT.search(html or "")
        if m:
            review_count = safe_str(m.group(1))

    return rating_value, rating_count, review_count


def parse_rating_counts_from_embedded_json(html: str) -> Tuple[str, str, str]:
    """
    Возвращает:
      rating_value, rating_count(оценки), review_count(отзывы)
    """
    rating_value = ""
    rating_count = ""
    review_count = ""

    for obj in extract_embedded_json_objects(html):
        if not rating_value:
            for v in walk_find(obj, "ratingValue"):
                s = _format_rating_1(v)
                if s:
                    rating_value = s
                    break

        if not review_count:
            for v in walk_find(obj, "reviewCount"):
                s = safe_str(v)
                if s.isdigit():
                    review_count = s
                    break

        if not review_count:
            for v in walk_find(obj, "reviewsCount"):
                s = safe_str(v)
                if s.isdigit():
                    review_count = s
                    break

        if not rating_count:
            for v in walk_find(obj, "ratingCount"):
                s = safe_str(v)
                if s.isdigit():
                    rating_count = s
                    break

        if not rating_count:
            for v in walk_find(obj, "ratingsCount"):
                s = safe_str(v)
                if s.isdigit():
                    rating_count = s
                    break

        # иногда rating лежит просто как "rating"
        if not rating_value:
            for v in walk_find(obj, "rating"):
                s = _format_rating_1(v)
                if s:
                    rating_value = s
                    break

        if rating_value and rating_count and review_count:
            return rating_value, rating_count, review_count

    # Regex fallback (на всякий)
    if not rating_value:
        m = _RE_RATING_VALUE.search(html or "") or _RE_RATING_ALT.search(html or "")
        if m:
            rating_value = _format_rating_1(m.group(1))

    if not rating_count:
        m = _RE_RATING_COUNT.search(html or "") or _RE_RATINGS_COUNT_ALT.search(html or "")
        if m:
            rating_count = safe_str(m.group(1))

    if not review_count:
        m = _RE_REVIEW_COUNT.search(html or "") or _RE_REVIEWS_ALT.search(html or "")
        if m:
            review_count = safe_str(m.group(1))

    return rating_value, rating_count, review_count


def parse_counts_from_dom(html: str) -> Tuple[str, str]:
    """
    DOM-эвристика:
      - business-rating-amount-view может содержать "XXXX оценок" и/или "YY отзывов"
      - иногда встречается "(5725)" — трактуем как оценки
    """
    soup = BeautifulSoup(html or "", "html.parser")

    rating_count = ""
    review_count = ""

    for el in soup.find_all(True, class_=lambda c: isinstance(c, str) and "business-rating-amount-view" in c):
        t = safe_str(el.get_text(" ", strip=True)).lower()
        d = _digits(t)
        if not d:
            continue
        if ("оцен" in t) and (not rating_count):
            rating_count = d
        if ("отзыв" in t) and (not review_count):
            review_count = d

    if not rating_count:
        el2 = soup.select_one(".business-rating-with-text-view__count")
        if el2:
            d2 = _digits(el2.get_text(" ", strip=True))
            if d2:
                rating_count = d2

    return rating_count, review_count


_WEEKDAY_SHORT_RU = ("пн", "вт", "ср", "чт", "пт", "сб", "вс")


def _fmt_hm(hm: Any) -> str:
    try:
        h = int(hm.get("hours", 0))
        m = int(hm.get("minutes", 0))
    except Exception:
        return ""
    return f"{h:02d}:{m:02d}"


def _fmt_interval(iv: Any) -> str:
    if not isinstance(iv, dict):
        return ""
    a = _fmt_hm(iv.get("from"))
    b = _fmt_hm(iv.get("to"))
    if not a or not b:
        return ""
    if a == "00:00" and b == "00:00":
        return "круглосуточно"
    return f"{a}–{b}"


def _day_schedule(day: Any) -> str:
    """Сжатая строка графика на один день: '12:00–23:00', '' (выходной), 'круглосуточно'."""
    if day is None:
        return ""
    if isinstance(day, dict):
        day = [day]
    if not isinstance(day, list):
        return ""
    parts: List[str] = []
    for iv in day:
        p = _fmt_interval(iv)
        if p and p not in parts:
            parts.append(p)
    if not parts:
        return ""
    if all(p == "круглосуточно" for p in parts):
        return "круглосуточно"
    return ", ".join(p for p in parts if p != "круглосуточно") or "круглосуточно"


def _day_group_label(a: int, b: int) -> str:
    """a..b — индексы 0..6 (пн..вс), a<=b. Возвращает "пн", "пн-ср", "пн,ср,пт"."""
    if a == b:
        return _WEEKDAY_SHORT_RU[a]
    if b - a == 1:
        return f"{_WEEKDAY_SHORT_RU[a]}-{_WEEKDAY_SHORT_RU[b]}"
    return f"{_WEEKDAY_SHORT_RU[a]}-{_WEEKDAY_SHORT_RU[b]}"


def format_weekly_schedule(days: List[str]) -> str:
    """
    Сжимает 7-дневный график (пн..вс, каждый — строка из _day_schedule) в
    компактную строку для Excel:
      все 24/7                        -> "круглосуточно"
      все одинаковые                  -> "ежедневно 12:00–00:00"
      остальные                       -> "пн-ср 12:00–00:00; чт 12:00–21:00; пт-вс 12:00–00:00"
    Соседние одинаковые дни объединяются диапазоном; если одинаковы дни
    на стыке вс/пн — показываются двумя частями ("сб 12:00–23:00; вс-пн ...").
    Выходные дни (пустая строка) опускаются.
    """
    if len(days) != 7 or not any(days):
        return ""
    if all(d == days[0] for d in days):
        if days[0] == "круглосуточно":
            return "круглосуточно"
        return f"ежедневно {days[0]}"

    groups: List[List[Any]] = []
    for i, s in enumerate(days):
        if groups and groups[-1][2] == s and groups[-1][1] == i - 1:
            groups[-1][1] = i
        else:
            groups.append([i, i, s])

    parts: List[str] = []
    for a, b, s in groups:
        if not s:
            continue
        label = _day_group_label(a, b)
        parts.append(f"{label} {s}")
    return "; ".join(parts)


def _parse_working_time_json(match_text: str) -> str:
    # \u2013 в JSON-строках не трогаем, читается только числовая часть.
    try:
        data = json.loads(match_text)
    except Exception:
        return ""
    if not isinstance(data, list) or len(data) != 7:
        return ""
    days = [_day_schedule(d) for d in data]
    return format_weekly_schedule(days)


def _parse_meta_opening_hours(html: str) -> str:
    items = _RE_OPENING_HOURS_META.findall(html or "")
    if not items:
        return ""
    days = [""] * 7
    idx = {"Mo": 0, "Tu": 1, "We": 2, "Th": 3, "Fr": 4, "Sa": 5, "Su": 6}
    for it in items:
        m = _RE_META_DAY.match(safe_str(it))
        if not m:
            continue
        code, a, b = m.group(1), m.group(2), m.group(3)
        a = a.rjust(5, "0") if len(a) == 4 else a
        b = b.rjust(5, "0") if len(b) == 4 else b
        days[idx[code]] = "круглосуточно" if (a == "00:00" and b in ("00:00", "23:59")) else f"{a}–{b}"
    return format_weekly_schedule(days)


def _parse_working_time_json(match_text: str) -> str:
    # \u2013 в JSON-строке (en dash в рабочем тексте) — не трогаем, только числа.
    try:
        data = json.loads(match_text)
    except Exception:
        return ""
    if not isinstance(data, list) or len(data) != 7:
        return ""
    days = [_day_schedule(d) for d in data]
    return format_weekly_schedule(days)


def _parse_meta_opening_hours(html: str) -> str:
    items = _RE_OPENING_HOURS_META.findall(html or "")
    if not items:
        return ""
    days = [""] * 7
    idx = {"Mo": 0, "Tu": 1, "We": 2, "Th": 3, "Fr": 4, "Sa": 5, "Su": 6}
    for it in items:
        m = _RE_META_DAY.match(safe_str(it))
        if not m:
            continue
        code, a, b = m.group(1), m.group(2), m.group(3)
        a = a.rjust(5, "0") if len(a) == 4 else a
        b = b.rjust(5, "0") if len(b) == 4 else b
        days[idx[code]] = "круглосуточно" if (a == "00:00" and b in ("00:00", "23:59")) else f"{a}–{b}"
    return format_weekly_schedule(days)


def parse_schedule_from_html(html: str) -> str:
    """
    Недельный график работы организации в одной строке для Excel.

    Источники (по убыванию надёжности):
      1) JSON "workingTime" в состоянии страницы карточки (7 дней пн..вс);
      2) готовый текст "workingTimeText" (уже сжат Яндексом);
      3) meta itemprop="openingHours" (Mo 07:00-05:00 ...).
    Если ничего нет — "".
    """
    wt_json = _extract_json_array_after(html or "", "workingTime")
    if wt_json:
        s = _parse_working_time_json(wt_json)
        if s:
            return s

    m = _RE_WORKING_TIME_TEXT.search(html or "")
    if m:
        s = safe_str(m.group(1))
        # В тексте Яндекса "ежедневно, " — убираем запятую для компактности.
        s = re.sub(r"^ежедневно,\s*", "ежедневно ", s)
        if s and len(s) <= 300:
            return s

    return _parse_meta_opening_hours(html)


def parse_worktime_from_html(html: str) -> str:
    """
    График работы для колонки «Режим работы».

    Сначала пытаемся взять недельный график (см. parse_schedule_from_html);
    если его нет — оставляем старое поведение (статус "Открыто до ...").
    """
    sched = parse_schedule_from_html(html)
    if sched:
        return sched

    m = _RE_HOURS_TEXT_1.search(html or "") or _RE_HOURS_TEXT_2.search(html or "")
    if m:
        return safe_str(m.group(1))

    soup = BeautifulSoup(html or "", "html.parser")
    for sel in (
        ".business-working-status-view__text",
        ".business-working-status-view",
        "[class*=business-working-status-view]",
    ):
        n = soup.select_one(sel)
        if n is not None:
            t = safe_str(n.get_text(" ", strip=True))
            if t and len(t) < 200:
                return t
    return ""


def parse_web_contacts_fast(html: str) -> Dict[str, Any]:
    soup = BeautifulSoup(html or "", "html.parser")

    # Phones
    tels: List[str] = []
    for a in soup.select('a[href^="tel:"]'):
        href = safe_str(a.get("href"))
        tel = href.replace("tel:", "").strip()
        if tel:
            tels.append(normalize_phone_ru(tel))

    for node in soup.select('[itemprop="telephone"]'):
        t = safe_str(node.get_text(" ", strip=True))
        if t:
            tels.append(normalize_phone_ru(t))

    meta_desc = soup.select_one('meta[name="description"][content]')
    if meta_desc is not None:
        content = safe_str(meta_desc.get("content"))
        for m in _PHONE_RE.findall(content):
            tels.append(normalize_phone_ru(m))

    # Emails
    emails: List[str] = []
    for a in soup.select('a[href^="mailto:"]'):
        href = safe_str(a.get("href"))
        em = href.replace("mailto:", "").strip()
        if em:
            emails.append(em)

    # Site
    site = ""
    aurl = soup.select_one('a[itemprop="url"][href]')
    if aurl is not None:
        site = safe_str(aurl.get("href"))

    return {
        "telephones": dedup_keep_order([x for x in tels if safe_str(x)]),
        "emails": dedup_keep_order([x for x in emails if safe_str(x)]),
        "site": site,
    }


def requests_is_blocked(final_url: str, html: str) -> bool:
    u = safe_str(final_url).lower()
    if "showcaptcha" in u:
        return True

    soup = BeautifulSoup(html or "", "html.parser")
    if soup.select_one("form[action*='showcaptcha']") is not None:
        return True
    if soup.select_one("iframe[src*='captcha'], iframe[src*='showcaptcha']") is not None:
        return True

    txt = safe_str(soup.get_text(" ", strip=True)).lower()
    if "подтвердите, что запросы отправляли вы" in txt:
        return True

    return False


def http_get_org_page(session: requests.Session, oid: str, timeout_sec: int) -> Tuple[str, str]:
    url = f"https://yandex.ru/maps/org/{oid}"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36",
        "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
    }

    last_exc: Exception | None = None
    for attempt in range(1, 4):
        try:
            r = session.get(url, headers=headers, timeout=timeout_sec, allow_redirects=True)
            html = r.text or ""
            final_url = r.url or url

            if r.status_code in (429, 500, 502, 503, 504):
                time.sleep(0.6 * attempt)
                continue

            if r.status_code >= 400:
                raise RuntimeError(f"WEB HTTP {r.status_code} final_url={final_url}")

            return final_url, html

        except (requests.Timeout, requests.ConnectionError) as e:
            last_exc = e
            time.sleep(0.6 * attempt)

    raise RuntimeError(f"requests failed oid={oid} err={last_exc}")


def set_if_needed(c: Company, attr: str, value: str, overwrite: bool) -> int:
    val = safe_str(value)
    if not val:
        return 0
    cur = safe_str(getattr(c, attr))
    if cur and not overwrite:
        return 0
    setattr(c, attr, val)
    return 1


def enrich_company_from_web(st: Settings, c: Company, pool: SeleniumPool, session: requests.Session) -> Tuple[Company, Dict[str, Any]]:
    stats: Dict[str, Any] = {"mode": "WEB"}

    oid = safe_str(getattr(c, "ID", ""))
    if not oid.isdigit():
        stats["skipped"] = "nondigit_oid"
        return c, stats

    used_selenium = False

    final_url, html = http_get_org_page(session, oid, timeout_sec=st.WEB_TIMEOUT_SEC)
    if requests_is_blocked(final_url, html):
        html = pool.get_page_html(f"https://yandex.ru/maps/org/{oid}")
        used_selenium = True

    contacts = parse_web_contacts_fast(html)

    # 1) JSON-LD
    rating_value, rating_count, review_count = parse_rating_counts_from_jsonld(html)

    # 2) embedded-json fallback
    if not rating_value or not rating_count or not review_count:
        r2, rc2, rv2 = parse_rating_counts_from_embedded_json(html)
        rating_value = rating_value or r2
        rating_count = rating_count or rc2
        review_count = review_count or rv2

    # 3) DOM fallback (русские "оценок/отзывов" + "(число)")
    dom_rating_count, dom_review_count = parse_counts_from_dom(html)
    rating_count = rating_count or dom_rating_count
    review_count = review_count or dom_review_count

    # График работы: полный недельный график (из "workingTime" карточки) важнее
    # статуса из выдачи ("Открыто до ..." / "До закрытия N мин") — поэтому
    # перезаписываем всегда, если график найден. Если графика нет — старое
    # поведение: дописываем только пустое поле.
    schedule = parse_schedule_from_html(html)
    worktime = schedule or parse_worktime_from_html(html)

    changed = 0
    overwrite = bool(st.WEB_FORCE_OVERWRITE)

    changed += set_if_needed(c, "Сайт", safe_str(contacts.get("site")), overwrite=overwrite)

    tels = pick_n(contacts.get("telephones") or [], st.MAX_PHONES)
    changed += set_if_needed(c, "Телефон_1", tels[0], overwrite=overwrite)
    changed += set_if_needed(c, "Телефон_2", tels[1], overwrite=overwrite)
    changed += set_if_needed(c, "Телефон_3", tels[2], overwrite=overwrite)

    emails = pick_n(contacts.get("emails") or [], st.MAX_EMAILS)
    changed += set_if_needed(c, "Email_1", emails[0], overwrite=overwrite)
    changed += set_if_needed(c, "Email_2", emails[1], overwrite=overwrite)
    changed += set_if_needed(c, "Email_3", emails[2], overwrite=overwrite)

    changed += set_if_needed(c, "Рейтинг", rating_value, overwrite=overwrite)
    changed += set_if_needed(c, "Количество_оценок", rating_count, overwrite=overwrite)   # <-- НОВОЕ
    changed += set_if_needed(c, "Количество_отзывов", review_count, overwrite=overwrite)

    if schedule:
        if safe_str(getattr(c, "Режим_работы", "")) != schedule:
            setattr(c, "Режим_работы", schedule)
            changed += 1
    else:
        changed += set_if_needed(c, "Режим_работы", worktime, overwrite=False)

    # raw_json trace
    try:
        raw = {}
        try:
            raw = json.loads(safe_str(getattr(c, "raw_json", "")) or "{}")
        except Exception:
            raw = {"raw_json_parse_error": True, "raw_json_raw": safe_str(getattr(c, "raw_json", ""))[:200]}

        if not isinstance(raw, dict):
            raw = {"raw_json_not_dict": True}

        raw["web_enrich"] = {
            "ok": True,
            "used_selenium": used_selenium,
            "final_url": final_url,
            "rating": rating_value,
            "rating_count": rating_count,
            "review_count": review_count,
            "changed": changed,
        }
        setattr(c, "raw_json", json_dumps_safe(raw))
    except Exception:
        pass

    stats["ok"] = True
    stats["used_selenium"] = used_selenium
    stats["changed"] = changed
    return c, stats


def _fmt_eta(seconds: float) -> str:
    """Человекочитаемое «осталось ≈ мм:сс» (или «> 1 ч»)."""
    if seconds is None or seconds != seconds:  # NaN
        return "?"
    try:
        s = int(max(0, round(float(seconds))))
    except Exception:
        return "?"
    if s >= 3600:
        h, rem = divmod(s, 3600)
        m, sec = divmod(rem, 60)
        return f"{h} ч {m:02d} мин"
    m, sec = divmod(s, 60)
    return f"{m}:{sec:02d}"


def _progress_line(done: int, total: int, ok: int, failed: int, elapsed: float) -> str:
    """
    Строка прогресса: «[ENRICH] 45/172 (26%) ok=44 fail=1 | 0.52 шт/с | прошло 1:26 | осталось ≈ 3:04».
    ETA считается по средней скорости (прошедшее время / готовые), поэтому
    после первых 2–3 карточек уже даёт осмысленную оценку.
    """
    pct = int(round(100.0 * done / total)) if total > 0 else 100
    rate = (done / elapsed) if elapsed > 0.1 and done > 0 else 0.0
    eta = ((total - done) / rate) if rate > 0 else float("inf")
    eta_txt = _fmt_eta(eta) if eta != float("inf") else "?"
    return (
        f"[ENRICH] {done}/{total} ({pct}%) ok={ok} fail={failed} | "
        f"{rate:.2f} шт/с | прошло {_fmt_eta(elapsed)} | осталось ≈ {eta_txt}"
    )


def _run_web_enrich_serial(
    st: Settings,
    companies: List[Company],
    pool: SeleniumPool,
    stats: Dict[str, Any],
) -> None:
    """Старое последовательное дозаполнение (WEB_WORKERS <= 1)."""
    t_start = time.time()
    total = 0
    for c in companies:
        oid = safe_str(getattr(c, "ID", ""))
        if oid and not (st.WEB_MAX_ITEMS > 0 and total >= st.WEB_MAX_ITEMS):
            total += 1

    done = 0
    with requests.Session() as session:
        for i, c in enumerate(companies, start=1):
            if st.WEB_MAX_ITEMS > 0 and done >= st.WEB_MAX_ITEMS:
                stats["skipped"] += 1
                continue

            oid = safe_str(getattr(c, "ID", ""))
            if not oid:
                stats["skipped"] += 1
                continue

            done += 1
            stats["attempted"] += 1

            if st.VERBOSE:
                log(f"[ENRICH] {done}/{total} oid={oid} mode=WEB")

            try:
                newc, _ = enrich_company_from_web(st, c, pool, session)
                companies[i - 1] = newc
                stats["success"] += 1
            except Exception as e:
                stats["failed"] += 1
                stats["errors"].append(f"{oid}: {e}")

            if st.VERBOSE:
                log(_progress_line(done, total, stats["success"], stats["failed"], time.time() - t_start))

            pause = float(getattr(st, "WEB_REQUEST_PAUSE_SEC", st.SLEEP_SEC))
            if pause > 0:
                time.sleep(pause)

    if st.VERBOSE and total:
        log(_progress_line(total, total, stats["success"], stats["failed"], time.time() - t_start))


class _Throttle:
    """
    Общий ограничитель частоты стартов запросов на все потоки.

    Каждый поток под замком резервирует себе ближайший «слот» (last + interval)
    и ВНЕ замка спит до него — так потоки не мешают друг другу, а суммарная
    частота запросов к Яндексу не превышает 1/min_interval (в среднем).
    """

    def __init__(self, min_interval: float, lock: Any) -> None:
        self.min_interval = float(min_interval or 0.0)
        self.lock = lock
        self.next_ts = 0.0

    def wait(self) -> None:
        if self.min_interval <= 0:
            return
        with self.lock:
            now = time.monotonic()
            slot = self.next_ts if self.next_ts > now else now
            self.next_ts = slot + self.min_interval
        delay = slot - time.monotonic()
        if delay > 0:
            time.sleep(delay)


def _run_web_enrich_parallel(
    st: Settings,
    companies: List[Company],
    pool: SeleniumPool,
    stats: Dict[str, Any],
) -> None:
    """
    Параллельное дозаполнение WEB: потоки делают I/O (requests получает
    HTML карточки) и разбор (~0.08 с/шт — GIL не проблема на фоне сетевых
    ожиданий 0.4-0.7 с). Безопасность:
      - у каждого потока своя requests.Session (threading.local) — Session не
        потокобезопасна;
      - Selenium-fallback (капча) сериализуется через sel_lock: WebDriver и
        окно Chrome не потокобезопасны;
      - счётчики stats и вывод лога под lock; запись в companies[i] — по
        уникальному индексу, поэтому без гонок;
      - троттлинг: WEB_MIN_INTERVAL_SEC — общий интервал между стартами
        запросов, WEB_REQUEST_PAUSE_SEC — пауза после каждого запроса в потоке.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed
    import threading

    workers = max(1, int(getattr(st, "WEB_WORKERS", 1)))
    min_interval = float(getattr(st, "WEB_MIN_INTERVAL_SEC", 0.0))
    pause = float(getattr(st, "WEB_REQUEST_PAUSE_SEC", st.SLEEP_SEC))

    local = threading.local()
    sel_lock = threading.Lock()
    thr_lock = threading.Lock()
    throttle = _Throttle(min_interval, thr_lock)
    sessions: List[requests.Session] = []

    def get_session() -> requests.Session:
        s = getattr(local, "session", None)
        if s is None:
            s = requests.Session()
            local.session = s
            with thr_lock:
                sessions.append(s)
        return s

    t_start = time.time()
    done_counter = {"n": 0}

    def enrich_one(i: int, c: Company) -> None:
        oid = safe_str(getattr(c, "ID", ""))
        try:
            throttle.wait()
            session = get_session()
            newc, _ = enrich_company_from_web(st, c, pool, session)
            with thr_lock:
                companies[i] = newc
                stats["success"] += 1
                done_counter["n"] += 1
                done_n = done_counter["n"]
                ok_n, fail_n = stats["success"], stats["failed"]
            if st.VERBOSE:
                line = _progress_line(done_n, stats["attempted"], ok_n, fail_n, time.time() - t_start)
                log(f"{line}  oid={oid} ok")
        except Exception as e:
            with thr_lock:
                stats["failed"] += 1
                stats["errors"].append(f"{oid}: {e}")
                done_counter["n"] += 1
                done_n = done_counter["n"]
                ok_n, fail_n = stats["success"], stats["failed"]
            line = _progress_line(done_n, stats["attempted"], ok_n, fail_n, time.time() - t_start)
            log(f"{line}  oid={oid} ERROR: {safe_str(e)[:200]}")
        finally:
            if pause > 0:
                time.sleep(pause)

    # какие индексы берём
    todo: List[Tuple[int, Company]] = []
    for i, c in enumerate(companies):
        if st.WEB_MAX_ITEMS > 0 and len(todo) >= st.WEB_MAX_ITEMS:
            stats["skipped"] += 1
            continue
        oid = safe_str(getattr(c, "ID", ""))
        if not oid:
            stats["skipped"] += 1
            continue
        stats["attempted"] += 1
        todo.append((i, c))

    # Selenium-fallback под sel_lock: оборачиваем pool.get_page_html
    orig_get_html = pool.get_page_html if pool is not None else None
    if orig_get_html is not None:
        def _locked_get_html(url: str) -> str:
            with sel_lock:
                return orig_get_html(url)
        try:
            pool.get_page_html = _locked_get_html  # type: ignore[method-assign]
        except Exception:
            orig_get_html = None

    try:
        with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="web-enrich") as ex:
            futs = [ex.submit(enrich_one, i, c) for i, c in todo]
            for f in as_completed(futs):
                # исключения уже обработаны внутри enrich_one
                f.result()
    finally:
        if orig_get_html is not None:
            try:
                pool.get_page_html = orig_get_html  # type: ignore[method-assign]
            except Exception:
                pass
        for s in sessions:
            try:
                s.close()
            except Exception:
                pass


def enrich_companies_web(st: Settings, companies: List[Company], pool: SeleniumPool) -> Dict[str, Any]:
    stats: Dict[str, Any] = {
        "attempted": 0,
        "success": 0,
        "failed": 0,
        "skipped": 0,
        "errors": [],
        "workers": int(getattr(st, "WEB_WORKERS", 1) or 1),
        "min_interval_sec": float(getattr(st, "WEB_MIN_INTERVAL_SEC", 0.0)),
        "request_pause_sec": float(getattr(st, "WEB_REQUEST_PAUSE_SEC", st.SLEEP_SEC)),
    }

    workers = int(getattr(st, "WEB_WORKERS", 1) or 1)
    if workers <= 1:
        _run_web_enrich_serial(st, companies, pool, stats)
    else:
        _run_web_enrich_parallel(st, companies, pool, stats)

    return stats
