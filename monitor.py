"""
Shop Monitor - يراقب سكشنات في مواقع التسوق ويبعت Excel بالتغييرات على تليجرام.
الملفات:  config.json (الإعدادات)  |  seen.json (الحالة)  |  monitor.py (الكود)
"""
import json
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse, urlencode, parse_qsl, urlunparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties  # noqa: F401

BASE = Path(__file__).parent
CONFIG_FILE = BASE / "config.json"
SEEN_FILE = BASE / "seen.json"
OUT_DIR = BASE / "output"

MAX_PAGES = 40            # أقصى عدد صفحات للسكشن الواحد
MAX_DETAIL_PAGES = 60     # أقصى عدد صفحات منتجات نفتحها لقراءة المقاسات
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
HEADERS = {"User-Agent": UA, "Accept-Language": "ar,en;q=0.8"}

AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")
PRICE_RE = re.compile(
    r"(?:(?:EGP|LE|L\.E\.?|SAR|AED|USD|\$|€|£|ج\.?\s?م\.?|جنيه|ريال|درهم)\s*([\d][\d.,]*))"
    r"|(?:([\d][\d.,]*)\s*(?:EGP|LE|L\.E\.?|SAR|AED|USD|\$|€|£|ج\.?\s?م\.?|جنيه|ريال|درهم))",
    re.I)
BAD_SIZE_HINT = re.compile(r"disabled|unavailable|sold|out[-_ ]?of[-_ ]?stock|soldout|inactive|not[-_ ]?available|crossed", re.I)


# ----------------------------------------------------------------- أدوات صغيرة
def log(*a):
    print(*a, flush=True)


def to_number(text):
    """حوّل نص سعر زي '1,250.00 ج.م' لرقم."""
    if text is None:
        return None
    t = str(text).translate(AR_DIGITS)
    m = re.search(r"\d[\d.,]*", t)
    if not m:
        return None
    s = m.group(0).rstrip(".,")
    if "," in s and "." in s:
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        parts = s.split(",")
        s = s.replace(",", "") if len(parts[-1]) == 3 else s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def fmt_price(p):
    if p is None:
        return ""
    return str(int(p)) if float(p).is_integer() else f"{p:.2f}"


SIZE_ALIASES = {"XSMALL": "XS", "EXTRASMALL": "XS", "SMALL": "S", "MEDIUM": "M", "LARGE": "L",
                "XLARGE": "XL", "EXTRALARGE": "XL", "XXLARGE": "XXL", "2XLARGE": "XXL", "2XL": "XXL",
                "XXXLARGE": "XXXL", "3XLARGE": "XXXL", "3XL": "XXXL"}


def norm_size(s):
    t = re.sub(r"[\s\-_]+", "", str(s).translate(AR_DIGITS)).upper()
    return SIZE_ALIASES.get(t, t)   # Large = L


def clean(s):
    return re.sub(r"\s+", " ", s or "").strip()


# ----------------------------------------------------------------- جلب الصفحات
class Fetcher:
    """يجرب requests الأول (سريع)، ولو الصفحة فاضية يفتح Playwright (للجافاسكريبت)."""

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self._pw = None
        self._browser = None
        self._ctx = None

    def get_static(self, url):
        r = self.session.get(url, timeout=30)
        if r.status_code in (401, 403, 429, 503):
            raise Blocked(f"الموقع رد بكود {r.status_code} (غالباً بيمنع القراءة الآلية)")
        r.raise_for_status()
        return r.text

    def _start_browser(self):
        if self._ctx:
            return
        from playwright.sync_api import sync_playwright
        self._pw = sync_playwright().start()
        exe = os.environ.get("CHROME_PATH")
        kw = {"executable_path": exe} if exe else {}
        self._browser = self._pw.chromium.launch(args=["--no-sandbox"], **kw)
        self._ctx = self._browser.new_context(user_agent=UA, locale="ar-EG")

    def get_rendered(self, url, scroll=True):
        self._start_browser()
        page = self._ctx.new_page()
        try:
            resp = page.goto(url, wait_until="domcontentloaded", timeout=60000)
            if resp is not None and resp.status in (401, 403, 429, 503):
                raise Blocked(f"الموقع رد بكود {resp.status} (غالباً بيمنع القراءة الآلية)")
            try:
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass
            if scroll:  # صفحات التحميل التلقائي عند النزول
                last = 0
                for _ in range(12):
                    h = page.evaluate("document.body.scrollHeight")
                    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                    page.wait_for_timeout(800)
                    if h == last:
                        break
                    last = h
            return page.content()
        finally:
            page.close()

    def close(self):
        try:
            if self._browser:
                self._browser.close()
            if self._pw:
                self._pw.stop()
        except Exception:
            pass


class Blocked(Exception):
    pass


def looks_blocked(html):
    t = html[:6000].lower()
    return any(w in t for w in ("captcha", "access denied", "are you a robot", "verify you are human",
                                "just a moment", "unusual traffic", "cf-chl"))


# ----------------------------------------------------------------- استخراج المنتجات
def _as_list(x):
    return x if isinstance(x, list) else ([] if x is None else [x])


def _walk_jsonld(node, out):
    if isinstance(node, list):
        for n in node:
            _walk_jsonld(n, out)
    elif isinstance(node, dict):
        types = [str(t).lower() for t in _as_list(node.get("@type"))]
        if "product" in types:
            out.append(node)
        for v in node.values():
            if isinstance(v, (dict, list)):
                _walk_jsonld(v, out)


def products_from_jsonld(soup, base_url):
    items = []
    for tag in soup.find_all("script", type=re.compile("ld\\+json", re.I)):
        try:
            _walk_jsonld(json.loads(tag.string or tag.get_text() or ""), items)
        except Exception:
            continue
    res = []
    for it in items:
        name = clean(it.get("name"))
        url = it.get("url") or ""
        offers = _as_list(it.get("offers"))
        flat = []
        for o in offers:
            if isinstance(o, dict):
                flat.extend(_as_list(o.get("offers")) or [o]) if "offers" in o else flat.append(o)
        prices = [to_number(o.get("price") or o.get("lowPrice")) for o in flat if isinstance(o, dict)]
        prices = [p for p in prices if p is not None]
        sizes = []
        for o in flat:
            if isinstance(o, dict) and o.get("size") and "instock" in str(o.get("availability", "InStock")).lower().replace(" ", ""):
                sizes.append(clean(str(o["size"])))
        if it.get("size"):
            sizes += [clean(s) for s in re.split(r"[,/|]", str(it["size"])) if s.strip()]
        color = clean(str(it.get("color") or ""))
        if name and url:
            res.append({"name": name, "url": urljoin(base_url, url),
                        "price": min(prices) if prices else None,
                        "sizes": sorted(set(sizes), key=norm_size), "color": color})
    return res


def _text_has_price(el):
    return bool(PRICE_RE.search(el.get_text(" ", strip=True).translate(AR_DIGITS)))


def _product_links(el, base_url):
    hrefs = set()
    for a in el.find_all("a", href=True):
        h = a["href"]
        if h.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        hrefs.add(urljoin(base_url, h).split("#")[0])
    return hrefs


def products_from_cards(soup, base_url):
    """لو مفيش JSON-LD: دوّر على 'كروت' فيها لينك + سعر."""
    cards, seen_cards = [], set()
    for a in soup.find_all("a", href=True):
        if a["href"].startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        node, best = a, None
        for _ in range(7):
            if node is None or node.name in ("body", "html", "[document]"):
                break
            links = _product_links(node, base_url)
            if len(links) > 1:
                # ممكن يكون نفس المنتج بلينكات مختلفة شوية (بارامترات): اقبل لو نفس المسار
                paths = {urlparse(l).path for l in links}
                if len(paths) > 1:
                    break
            if _text_has_price(node):
                best = node
            node = node.parent
        if best is not None and id(best) not in seen_cards:
            seen_cards.add(id(best))
            cards.append(best)
    res = []
    for c in cards:
        link = None
        for a in c.find_all("a", href=True):
            if not a["href"].startswith(("#", "javascript:")):
                link = urljoin(base_url, a["href"]).split("#")[0]
                break
        if not link:
            continue
        res.append(_card_to_product(c, link))
    return [r for r in res if r["name"]]


def _card_to_product(card, link):
    # الاسم
    name = ""
    for sel in ("[itemprop=name]", "h1", "h2", "h3", "h4", "[class*=title]", "[class*=name]"):
        e = card.select_one(sel)
        if e and clean(e.get_text()):
            name = clean(e.get_text())
            break
    if not name:
        img = card.find("img", alt=True)
        if img and clean(img["alt"]):
            name = clean(img["alt"])
    if not name:
        for a in card.find_all("a", href=True):
            if clean(a.get_text()) and not PRICE_RE.search(a.get_text().translate(AR_DIGITS)):
                name = clean(a.get_text())
                break
    # السعر: لو في سعر قبل وبعد الخصم ناخد الأقل
    txt = card.get_text(" ", strip=True).translate(AR_DIGITS)
    prices = []
    for m in PRICE_RE.finditer(txt):
        n = to_number(m.group(1) or m.group(2))
        if n:
            prices.append(n)
    price = min(prices) if prices else None
    # المقاسات المتاحة
    sizes = []
    for e in card.select("[class*=size], [class*=Size], [data-size], [data-option-value]"):
        cls = " ".join(e.get("class", [])) + " " + (e.get("aria-disabled") or "")
        if BAD_SIZE_HINT.search(cls) or e.has_attr("disabled") or e.find_parent(class_=BAD_SIZE_HINT):
            continue
        kids = e.find_all(["li", "span", "a", "button", "label", "option"]) or [e]
        for k in kids:
            kc = " ".join(k.get("class", []))
            if BAD_SIZE_HINT.search(kc) or k.has_attr("disabled"):
                continue
            t = clean(k.get("data-size") or k.get_text())
            if t and len(t) <= 8 and "size" not in t.lower() and "مقاس" not in t:
                sizes.append(t)
    # اللون
    color = ""
    for e in card.select("[class*=color], [class*=colour], [class*=swatch], [data-color]"):
        t = clean(e.get("data-color") or e.get("title") or e.get("aria-label") or e.get_text())
        if t and len(t) <= 30:
            color = t
            break
    return {"name": name, "url": link, "price": price,
            "sizes": sorted(set(sizes), key=norm_size), "color": color}


TRACKING = re.compile(r"^(utm_.*|origin|queryid|query_id|gclid|fbclid|ref|referrer|source|sid|position|pos|"
                      r"cm_.*|_ga|mc_.*|trk.*|tracking.*)$", re.I)


def canon_url(u):
    """شيل بارامترات التتبع (زي queryId اللي بتتغير كل مرة) عشان نفس المنتج يفضل بنفس الرابط."""
    p = urlparse(u)
    q = [(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True) if not TRACKING.match(k)]
    return urlunparse(p._replace(query=urlencode(q), fragment=""))


def parse_products(html, base_url):
    soup = BeautifulSoup(html, "html.parser")
    prods = products_from_jsonld(soup, base_url)
    cards = products_from_cards(soup, base_url)
    # لو الاتنين لقوا: كمّل بيانات JSON-LD من الكروت (مقاسات/لون)
    if prods and cards:
        by_url = {c["url"]: c for c in cards}
        for p in prods:
            c = by_url.get(p["url"])
            if c:
                p["sizes"] = p["sizes"] or c["sizes"]
                p["color"] = p["color"] or c["color"]
                if p["price"] is None:
                    p["price"] = c["price"]
    elif cards and not prods:
        prods = cards
    # شيل المكرر
    uniq, seen = [], set()
    for p in prods:
        p["url"] = canon_url(p["url"])
        if p["url"] not in seen:
            seen.add(p["url"])
            uniq.append(p)
    return uniq, soup


def find_next_url(soup, base_url, current_url, page_no):
    link = soup.find("link", rel="next") or soup.find("a", rel="next")
    if link and link.get("href"):
        return urljoin(base_url, link["href"])
    for a in soup.find_all("a", href=True):
        t = clean(a.get_text()).lower()
        lab = (a.get("aria-label") or "").lower()
        if t in ("next", "التالي", "›", "»", ">", "next »", "التالى") or "next" in lab or "التالي" in lab:
            if not a["href"].startswith(("#", "javascript:")):
                return urljoin(base_url, a["href"])
    # آخر محاولة: رقم الصفحة في اللينك ?page=N
    for a in soup.find_all("a", href=True):
        m = re.search(r"[?&](page|p|pg)=(\d+)", a["href"])
        if m and int(m.group(2)) == page_no + 1:
            return urljoin(base_url, a["href"])
    # صفحات الترقيم بأزرار من غير لينكات (React): نجرب نزوّد ?page=N في الرابط
    if soup.select_one("[class*=pagination], nav[aria-label*=agination], [aria-label*=Next]"):
        parts = urlparse(current_url)
        q = [(k, v) for k, v in parse_qsl(parts.query) if k != "page"]
        q.append(("page", str(page_no + 1)))
        return urlunparse(parts._replace(query=urlencode(q)))
    return None


def scrape_section(fetcher, url):
    """يرجّع (منتجات, ملاحظة). يمشي على كل الصفحات."""
    products, seen_urls = [], set()
    cur, page_no, use_browser = url, 1, False
    while cur and page_no <= MAX_PAGES:
        if use_browser:
            html = fetcher.get_rendered(cur)
        else:
            try:
                html = fetcher.get_static(cur)
            except Blocked:
                use_browser = True       # ممكن المتصفح الحقيقي يعدّي
                html = fetcher.get_rendered(cur)
        prods, soup = parse_products(html, cur)
        if not prods and not use_browser:
            if looks_blocked(html):
                raise Blocked("الموقع عرض صفحة تحقق (كابتشا/حماية من البوتات)")
            use_browser = True            # الصفحة غالباً بتتحمل بالجافاسكريبت
            html = fetcher.get_rendered(cur)
            prods, soup = parse_products(html, cur)
        if not prods and looks_blocked(html):
            raise Blocked("الموقع عرض صفحة تحقق (كابتشا/حماية من البوتات)")
        new = [p for p in prods if p["url"] not in seen_urls]
        if not new:
            break
        for p in new:
            seen_urls.add(p["url"])
        products.extend(new)
        nxt = find_next_url(soup, cur, cur, page_no)
        if not nxt or nxt == cur:
            break
        cur, page_no = nxt, page_no + 1
        time.sleep(1)
    return products


def fill_sizes_from_detail(fetcher, products):
    """لو الكروت مفيهاش مقاسات: افتح صفحة المنتج واقرأ المقاسات (محدود العدد)."""
    n = 0
    for p in products:
        if p["sizes"] or n >= MAX_DETAIL_PAGES:
            continue
        n += 1
        try:
            try:
                html = fetcher.get_static(p["url"])
            except Exception:
                html = fetcher.get_rendered(p["url"], scroll=False)
            soup = BeautifulSoup(html, "html.parser")
            jp = products_from_jsonld(soup, p["url"])
            sizes = next((j["sizes"] for j in jp if j["sizes"]), [])
            if not sizes:
                sizes = _card_to_product(soup.body or soup, p["url"])["sizes"]
            if not sizes and not fetcher._ctx:
                html = fetcher.get_rendered(p["url"], scroll=False)
                soup = BeautifulSoup(html, "html.parser")
                sizes = _card_to_product(soup.body or soup, p["url"])["sizes"]
            p["sizes"] = sizes
            if not p["color"]:
                p["color"] = _card_to_product(soup.body or soup, p["url"])["color"]
        except Exception as e:  # صفحة منتج واحدة فشلت: كمل
            log("   تعذر قراءة صفحة المنتج:", p["url"], e)
        time.sleep(0.5)
        # ملاحظة: الدالة بتتنادى بس لو في شرط مقاس


# ----------------------------------------------------------------- الفلترة
def matches(p, sec):
    size = (sec.get("size") or "").strip()
    color = (sec.get("color") or "").strip().lower()
    maxp = sec.get("max_price")
    kws = [k.lower() for k in sec.get("keywords", []) if k.strip()]
    if size and norm_size(size) not in {norm_size(s) for s in p["sizes"]}:
        return False
    if color and color not in (p["color"] + " " + p["name"]).lower():
        return False
    if maxp not in (None, "") and p["price"] is not None and p["price"] > float(maxp):
        return False
    if maxp not in (None, "") and p["price"] is None:
        return False
    if kws and not any(k in p["name"].lower() for k in kws):
        return False
    return True


def size_view(p, sec):
    """المقاس واللون اللي يظهروا في الإكسيل."""
    size = (sec.get("size") or "").strip()
    sizes = [size] if size else p["sizes"]
    parts = []
    if sizes:
        parts.append("مقاس " + "، ".join(sizes))
    if p["color"]:
        parts.append("لون " + p["color"])
    return " - ".join(parts)


# ----------------------------------------------------------------- المقارنة
def diff(old_section, new_products):
    """old_section: {url: {...}} |  يرجّع قائمة تغييرات."""
    changes = []
    for p in new_products:
        o = old_section.get(p["url"])
        if o is None:
            changes.append(("إضافة", p, "منتج جديد"))
            continue
        details = []
        if o.get("price") != p["price"] and p["price"] is not None and o.get("price") is not None:
            details.append(f"السعر كان {fmt_price(o['price'])} وبقى {fmt_price(p['price'])}")
        old_s = {norm_size(s) for s in o.get("sizes", [])}
        for s in p["sizes"]:
            if norm_size(s) not in old_s:
                details.append(f"اتضاف مقاس {s}")
        new_s = {norm_size(s) for s in p["sizes"]}
        for s in o.get("sizes", []):
            if norm_size(s) not in new_s:
                details.append(f"اتشال مقاس {s}")
        if details:
            changes.append(("تغيير", p, " | ".join(details)))
    return changes


# ----------------------------------------------------------------- الإكسيل
def build_excel(rows, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "التغييرات"
    ws.sheet_view.rightToLeft = True
    head = ["نوع التغيير", "السكشن", "اسم المنتج", "المقاس واللون", "السعر الحالي", "تفاصيل التغيير", "رابط المنتج"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
        c.alignment = Alignment(horizontal="center", vertical="center")
    green = PatternFill("solid", fgColor="C6EFCE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    rows = sorted(rows, key=lambda r: 0 if r["type"] == "إضافة" else 1)
    for r in rows:
        ws.append([r["type"], r["section"], r["name"], r["size_color"],
                   r["price"] if r["price"] is not None else "", r["details"], r["url"]])
        row = ws.max_row
        fill = green if r["type"] == "إضافة" else yellow
        for c in ws[row]:
            c.fill = fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        cell = ws.cell(row=row, column=7)
        cell.hyperlink = r["url"]
        cell.font = Font(color="0563C1", underline="single")
    for col, w in zip("ABCDEFG", (12, 24, 40, 24, 14, 40, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)


# ----------------------------------------------------------------- تليجرام
def tg_base():
    return os.environ.get("TELEGRAM_API_BASE", "https://api.telegram.org")


def tg_creds():
    return os.environ.get("TELEGRAM_BOT_TOKEN", "").strip(), os.environ.get("TELEGRAM_CHAT_ID", "").strip()


def tg_hint_chat_ids(token, saved_chat):
    """لو الـ Chat ID غلط: اعرض الـ IDs الحقيقية اللي كلمت البوت (الـ ID مش سر، والتوكن مش بيتطبع)."""
    try:
        r = requests.get(f"{tg_base()}/bot{token}/getUpdates", timeout=30)
        ids = {}
        for u in r.json().get("result", []):
            m = u.get("message") or u.get("channel_post") or {}
            c = m.get("chat") or {}
            if "id" in c:
                ids[c["id"]] = c.get("type", "")
        log("الـ Chat ID المحفوظ:", saved_chat)
        log("الـ Chat IDs اللي كلمت البوت:", ", ".join(f"{k} ({v})" for k, v in ids.items()) or "مفيش (ابعت للبوت رسالة الأول)")
    except Exception as e:  # noqa
        log("تعذر قراءة getUpdates:", type(e).__name__)


def tg_send_text(text):
    token, chat = tg_creds()
    if not token or not chat:
        log("[تليجرام غير مفعّل] الرسالة:", text)
        return False
    r = requests.post(f"{tg_base()}/bot{token}/sendMessage", data={"chat_id": chat, "text": text}, timeout=30)
    if not r.ok:
        log("فشل إرسال الرسالة:", r.status_code, r.text[:200])
        if "chat not found" in r.text:
            tg_hint_chat_ids(token, chat)
    return r.ok


def tg_send_file(path, caption):
    token, chat = tg_creds()
    if not token or not chat:
        log("[تليجرام غير مفعّل] الملف اتحفظ في:", path, "| الرسالة:", caption)
        return False
    with open(path, "rb") as f:
        r = requests.post(f"{tg_base()}/bot{token}/sendDocument",
                          data={"chat_id": chat, "caption": caption},
                          files={"document": (Path(path).name, f)}, timeout=60)
    if not r.ok:
        log("فشل إرسال الملف:", r.status_code, r.text[:200])
    return r.ok


def ar_num(n):
    return str(n).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))


def make_caption(adds, chg):
    parts = []
    if adds:
        parts.append(f"{ar_num(adds)} " + ("إضافة" if adds == 1 else "إضافات"))
    if chg:
        parts.append(f"{ar_num(chg)} " + ("تغيير" if chg == 1 else "تغييرات"))
    return " و".join(parts)


# ----------------------------------------------------------------- التشغيل
def main():
    cfg = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    first_run = not SEEN_FILE.exists()
    seen = json.loads(SEEN_FILE.read_text(encoding="utf-8")) if not first_run else {}
    seen.setdefault("sections", {})
    seen.setdefault("warnings", {})
    base_site = cfg.get("site_url", "")
    fetcher = Fetcher()
    rows, problems = [], []
    try:
        for sec in cfg.get("sections", []):
            name, url = sec["name"], urljoin(base_site, sec["url"])
            log(f"== {name}\n   {url}")
            try:
                products = scrape_section(fetcher, url)
                if not products:
                    raise Blocked("ما قدرتش ألاقي منتجات في الصفحة (ممكن الموقع بيمنع القراءة الآلية أو شكل الصفحة مختلف)")
                if (sec.get("size") or "").strip():
                    fill_sizes_from_detail(fetcher, products)
                matched = [p for p in products if matches(p, sec)]
                log(f"   لقيت {len(products)} منتج، المطابق للشروط: {len(matched)}")
                old = seen["sections"].get(name, {})
                for kind, p, details in diff(old, matched):
                    rows.append({"type": kind, "section": name, "name": p["name"],
                                 "size_color": size_view(p, sec), "price": p["price"],
                                 "details": details, "url": p["url"]})
                seen["sections"][name] = {p["url"]: {"name": p["name"], "price": p["price"],
                                                     "sizes": p["sizes"], "color": p["color"]}
                                          for p in matched}
                seen["warnings"].pop(name, None)
            except Exception as e:
                msg = str(e) if isinstance(e, Blocked) else f"خطأ: {type(e).__name__}: {e}"
                log("   !!", msg)
                # نبلّغ مرة واحدة بس لكل مشكلة عشان ما نزعجش كل 3 ساعات
                if seen["warnings"].get(name) != msg:
                    problems.append((name, msg, f"⚠️ مشكلة في سكشن «{name}»:\n{msg}\n"
                                    f"الحل المقترح: جرّب رابط سكشن تاني من نفس الموقع، أو موقع بديل بيسمح بالقراءة الآلية، "
                                    f"أو راجع الشرح في README."))
    finally:
        fetcher.close()

    for pname, pmsg_key, pmsg in problems:
        if tg_send_text(pmsg):
            seen["warnings"][pname] = pmsg_key  # نفتكر التحذير بس لو وصل فعلاً

    if rows and (not first_run or cfg.get("send_on_first_run", True)):
        OUT_DIR.mkdir(exist_ok=True)
        path = OUT_DIR / f"changes-{datetime.now():%Y-%m-%d_%H-%M}.xlsx"
        build_excel(rows, path)
        adds = sum(1 for r in rows if r["type"] == "إضافة")
        caption = make_caption(adds, len(rows) - adds)
        log("الإرسال:", caption)
        ok = tg_send_file(path, caption)
        if not ok and tg_creds()[0]:
            log("الإرسال فشل: مش هحفظ الحالة عشان التغييرات تتبعت المرة الجاية")
            sys.exit(1)
    else:
        log("مفيش تغييرات: مفيش حاجة هتتبعت.")

    SEEN_FILE.write_text(json.dumps(seen, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
