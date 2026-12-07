#!/usr/bin/env python3
"""
راصد ساما — يرصد أي ذكر للبنك المركزي السعودي (ساما) ومحافظه ومنسوبيه بكل اللغات.

المصادر: Google News (19 لغة / عدة دول) + Bing News + GDELT (قاعدة أخبار عالمية مترجمة آلياً من 65+ لغة).

الأوامر:
  python3 monitor.py backfill --since 2026-01-01   # جمع كل أخبار السنة
  python3 monitor.py run                           # دورة رصد واحدة (آخر 24 ساعة)
  python3 monitor.py loop --every 15               # تشغيل دائم على مدار الساعة (كل 15 دقيقة)
  python3 monitor.py export                        # تصدير Excel + لوحة HTML

التنبيهات (اختيارية) عبر متغيرات البيئة:
  TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID
  SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS, ALERT_EMAIL_TO
"""
import argparse, datetime as dt, email.utils, hashlib, html, json, os, re, sqlite3, smtplib, sys, time
import urllib.parse, urllib.request, urllib.error
import xml.etree.ElementTree as ET
from email.mime.text import MIMEText

BASE = os.path.dirname(os.path.abspath(__file__))
CFG = json.load(open(os.path.join(BASE, "config.json"), encoding="utf-8"))
DB_PATH = os.environ.get("SAMA_DB", os.path.join(BASE, "data", "sama_news.db"))
UA = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"

def log(*a):
    print(dt.datetime.now().strftime("%H:%M:%S"), *a, flush=True)

# ---------------------------------------------------------------- storage
def db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    c = sqlite3.connect(DB_PATH)
    c.execute("""CREATE TABLE IF NOT EXISTS articles(
        id TEXT PRIMARY KEY, title TEXT, url TEXT, source TEXT, lang TEXT, country TEXT,
        published TEXT, found_at TEXT, engine TEXT, matched TEXT, category TEXT,
        confidence TEXT, alerted INTEGER DEFAULT 0)""")
    c.execute("CREATE INDEX IF NOT EXISTS ix_pub ON articles(published)")
    if "snippet" not in [r[1] for r in c.execute("PRAGMA table_info(articles)")]:
        c.execute("ALTER TABLE articles ADD COLUMN snippet TEXT DEFAULT ''")
    c.execute("CREATE TABLE IF NOT EXISTS checked(k TEXT PRIMARY KEY, ok INTEGER, final_url TEXT, checked_at TEXT)")
    c.execute("PRAGMA busy_timeout=30000")
    return c

def norm_title(t):
    t = re.sub(r"\s+[-–|]\s+[^-–|]{2,60}$", "", t)          # strip " - Source"
    t = re.sub(r"[^\w؀-ۿ一-鿿぀-ヿ가-힯]+", "", t.lower())
    return t[:120]

def save(conn, items):
    new = []
    for it in items:
        key = hashlib.sha1(norm_title(it["title"]).encode()).hexdigest()[:20]
        try:
            conn.execute("INSERT INTO articles(id,title,url,source,lang,country,published,found_at,engine,matched,category,confidence,snippet)"
                         " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                         (key, it["title"], it["url"], it.get("source", ""), it.get("lang", ""), it.get("country", ""),
                          it.get("published", ""), dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M"),
                          it["engine"], it["matched"], it["category"], it["confidence"], it.get("snippet", "")))
            new.append(it)
        except sqlite3.IntegrityError:
            pass
    conn.commit()
    return new

# ---------------------------------------------------------------- relevance
OFFICIAL_NAMES = [(n, o["role"]) for o in CFG["officials"] for n in o["ar"] + o["en"]]
OFFICIAL_SURNAMES = [(n, o["role"]) for o in CFG["officials"] for n in o.get("surname_ar", []) + o.get("surname_en", [])]
OFFICIAL_CTX = [w.lower() for w in CFG.get("official_context", [])]
STRONG = {t for l in CFG["languages"] for t in l["terms"] if t not in ("ساما", "SAMA Saudi")}
STRONG |= {"البنك المركزي السعودي", "Saudi Central Bank"}
EXCLUDE = [e.lower() for e in CFG.get("exclude_terms", [])]
# full institution names (any language). "ساما"/"SAMA"/"المركزي السعودي" are only abbreviations and never count alone
FULL_NAMES = sorted({t for t in STRONG if not re.fullmatch(r"(?i)sama.*|ساما.*|المركزي السعودي", t)} |
                    {"البنك المركزي السعودي", "مؤسسة النقد العربي السعودي", "Saudi Central Bank", "Saudi Arabian Monetary Authority"}, key=len, reverse=True)

FOREIGN = r"(المصري|اليمني|العراقي|القطري|الإماراتي|الكويتي|العماني|البحريني|الأردني|اللبناني|السوري|التركي|الصيني|الياباني|الهندي|الروسي|الأوروبي|الأمريكي|الأميركي|الفيدرالي|البريطاني|الإيراني|الجزائري|المغربي|التونسي|الليبي|السوداني|الموريتاني|الفلسطيني|الصومالي|الباكستاني|الماليزي|الإندونيسي|لمصر|مصر|اليمن|العراق|ليبيا|السودان|سوريا|سورية|لبنان|الأردن|عدن|صنعاء|المصرية|الجنيه|الدينار|الليرة)"
SAUDI_CTX = r"(سعود|المملكة|الريال|ريال|ساما|الرياض|مباشر بنوك السعودية|عاجل|عكاظ|الاقتصادية|صحيفة مال|سبق|أرقام|ارقام|Argaam|واس|تواصل|جولة|الوئام|صراحة|أخبار 24|الشرق الأوسط|العربية|صحيفة اليوم|المدينة|البلاد السعودية)"
GOV = r"(محافظ|governor|gouverneur|gobernador|governatore|valisi|управляющ|行长|総裁|총재)"

def refine_cat(text, cat):
    """governor vs. other officials (deputy/vice/assistant governors) vs. the bank"""
    for name, role in OFFICIAL_SURNAMES:
        pat = (r"(?<![\u0600-\u06FF])(?:ل|و|ب)?" + re.escape(name) + r"(?![\u0600-\u06FF])") if not name.isascii() else r"\b" + re.escape(name) + r"\b"
        if re.search(pat, text, re.I):
            return "المحافظ" if role == "المحافظ" else "منسوبو ساما"
    if re.search(r"(وكيل|وكيلة|نائب|نائبة|مساعد|نائباً|نائبا)\s*(?:ل)?(?:ال)?محافظ|(deputy|vice|assistant)[ -]governor", text, re.I):
        return "منسوبو ساما"
    if re.search(GOV, text.lower()):
        return "المحافظ"
    return cat

def real_markazi(text):
    """'المركزي السعودي' meaning the bank, not e.g. 'المطبخ المركزي السعودي'"""
    for mm in re.finditer(r"(\S*)\s+[«\"'“(]?\s*المركزي السعودي|^[«\"'“(]?\s*المركزي السعودي", text):
        w = (mm.group(1) or "") if mm.lastindex else ""
        if not w.startswith("ال") or w in ("البنك",):
            return True
    return bool(re.search(r"(?<![\u0600-\u06FF])(?:و|ب|ل|لل|ف)المركزي السعودي", text))

def classify(title, summary=""):
    """keep only headlines that themselves mention SAMA / its governor / its officials.
    returns (keep, matched, category, confidence)"""
    text = re.sub(r"\s+[-–|]\s+[^-–|]{2,60}$", "", title)   # headline without " - Source"
    src = title[len(text):]
    low = text.lower()
    if any(e in title.lower() for e in EXCLUDE):
        return False, "", "", ""
    for name, role in OFFICIAL_NAMES:
        if name.lower() in low:
            return True, name, ("المحافظ" if role == "المحافظ" else "منسوبو ساما"), "مؤكد"
    has_ctx = any(t.lower() in low for t in FULL_NAMES) or bool(re.search(r"saudi(?: arabia's| arabian)? central bank", low))
    for name, role in OFFICIAL_SURNAMES:          # a common surname needs SAMA context in the headline
        if not has_ctx and name in CFG.get("distinctive_surnames", []):
            # without SAMA context: only "<surname>: ..." at headline start, or preceded by the official's first name
            first = r"(?:أيمن|ايمن|Ayman)" if role == "المحافظ" else r"(?!x)x"
            if re.search(r"^\s*[«\"'“]?" + re.escape(name) + r"(?![\u0600-\u06FF\w])", text) or re.search(first + r".{0,6}" + re.escape(name), text):
                return True, name, ("المحافظ" if role == "المحافظ" else "منسوبو ساما"), "مؤكد"
            continue
        if has_ctx:
            pat = (r"(?<![\u0600-\u06FF])(?:ل|و|ب)?" + re.escape(name) + r"(?![\u0600-\u06FF])") if not name.isascii() else r"\b" + re.escape(name) + r"\b"
            if re.search(pat, text, re.I):
                return True, name, ("المحافظ" if role == "المحافظ" else "منسوبو ساما"), "مؤكد"
    # "ساما"/SAMA/"المركزي السعودي" alone is NOT enough: the full name must appear
    inst = any(t.lower() in low for t in FULL_NAMES) or \
        re.search(r"saudi(?: arabia's| arabian)? central bank|saudi arabian monetary", low)
    if not inst:
        return False, "", "", ""
    cat = refine_cat(text, "البنك المركزي السعودي")
    return True, ("محافظ ساما" if cat == "المحافظ" else "البنك المركزي السعودي"), cat, "مؤكد"

# ---------------------------------------------------------------- HTTP
def fetch(url, tries=4, wait=5):
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "*"})
            with urllib.request.urlopen(req, timeout=40) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code in (429, 503) and i < tries - 1:
                time.sleep(wait * (i + 1) * 2); continue
            log("HTTP", e.code, url[:110]); return None
        except Exception as e:
            if i < tries - 1:
                time.sleep(wait); continue
            log("ERR", e, url[:110]); return None

def parse_date(s):
    try:
        return email.utils.parsedate_to_datetime(s).astimezone(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")
    except Exception:
        return ""

def parse_rss(raw):
    out = []
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        return out
    for item in root.iter("item"):
        g = lambda tag: (item.findtext(tag) or "").strip()
        src_el = item.find("source")
        out.append({"title": html.unescape(g("title")), "url": g("link"),
                    "summary": re.sub("<[^>]+>", " ", html.unescape(g("description"))),
                    "source": (src_el.text if src_el is not None else "") or "",
                    "published": parse_date(g("pubDate"))})
    return out

# ---------------------------------------------------------------- sources
def q_or(terms):
    return " OR ".join(f'"{t}"' if " " in t or not t.isascii() else t for t in terms)

def officials_queries(lang):
    """one query per official for full names, one for the surname (headline filter checks context)"""
    out = []
    for o in CFG["officials"]:
        out.append(q_or(o[lang][:3]))
        for sn in o.get("surname_" + lang, [])[:2]:
            out.append(f'"{sn}" "البنك المركزي"' if lang == "ar" else f'"{sn}" "central bank"')
    return out

def google_news(query, hl, gl, ceid, lang, extra=""):
    q = urllib.parse.quote(f"{query} {extra}".strip())
    url = f"https://news.google.com/rss/search?q={q}&hl={hl}&gl={gl}&ceid={ceid}"
    raw = fetch(url)
    items = parse_rss(raw) if raw else []
    for it in items:
        it.update(lang=lang, country=gl, engine="Google News")
    return items

def bing_news(query, lang, mkt):
    url = f"https://www.bing.com/news/search?q={urllib.parse.quote(query)}&format=rss&setmkt={mkt}&count=100"
    raw = fetch(url)
    items = parse_rss(raw) if raw else []
    for it in items:
        it.update(lang=lang, country=mkt, engine="Bing News")
    return items

_last_gdelt = [0.0]
_gdelt_off = [False]
def gdelt(query, start=None, end=None, timespan=None):
    if _gdelt_off[0]: return []
    gap = time.time() - _last_gdelt[0]
    if gap < 6: time.sleep(6 - gap)
    p = {"query": query, "mode": "artlist", "format": "json", "maxrecords": "250", "sort": "datedesc"}
    if timespan: p["timespan"] = timespan
    else: p["startdatetime"], p["enddatetime"] = start, end
    raw = fetch("https://api.gdeltproject.org/api/v2/doc/doc?" + urllib.parse.urlencode(p), tries=2, wait=8)
    _last_gdelt[0] = time.time()
    out = []
    if not raw or raw.startswith(b"Please limit"):
        _gdelt_off[0] = True  # rate-limited: skip GDELT for the rest of this cycle
        log("GDELT مشغول حالياً — تخطي لهذه الدورة"); return out
    try:
        arts = json.loads(raw.decode("utf-8", "ignore")).get("articles", [])
    except Exception:
        return out
    for a in arts:
        sd = a.get("seendate", "")
        pub = f"{sd[:4]}-{sd[4:6]}-{sd[6:8]} {sd[9:11]}:{sd[11:13]}" if len(sd) >= 13 else ""
        out.append({"title": a.get("title", ""), "url": a.get("url", ""), "source": a.get("domain", ""),
                    "lang": a.get("language", ""), "country": a.get("sourcecountry", ""),
                    "published": pub, "summary": "", "engine": "GDELT"})
    return out

# ---------------------------------------------------------------- body verification
BODY = "ذُكر في نص الخبر"
SAMA_AR_RX = r"[«\"'(“]\s*ساما\s*[»\"')”]|البنك المركزي السعودي\s*[-–(]?\s*ساما|ساما\s*:|(?<![\u0600-\u06FF])(?:ل|ب|و)?ساما(?=\s+(?:يقرر|يعلن|تعلن|يصدر|تصدر|يرفع|ترفع|يخفض|تخفض|يلزم|تلزم|يتيح|تتيح|يمنح|تمنح|يوافق|توافق|يرخص|ترخص|يلغي|تلغي|يطلق|تطلق|يحذر|تحذر))"

def bank_mentions(text):
    low = text.lower(); pos = []
    for t in FULL_NAMES:
        i = low.find(t.lower())
        while i >= 0:
            pos.append((i, len(t))); i = low.find(t.lower(), i + 1)
    for mm in re.finditer(r"saudi(?: arabia's| arabian)? central bank|saudi arabian monetary authority", low):
        pos.append((mm.start(), mm.end() - mm.start()))
    return sorted(pos)

def sentence_around(text, i, n):
    ends = [mm.end() for mm in re.finditer(r"[.!?؟](?=\s|$)|\n", text[:i])]
    a = max(ends[-1] if ends else 0, i - 200)
    mm = re.search(r"[.!?؟](?=\s|$)|\n", text[i + n:])
    b = min(len(text), i + n + (mm.end() if mm else 200), i + n + 220)
    return re.sub(r"\s+", " ", text[a:b]).strip()

def body_match(text):
    """strict: the article text must contain the bank's full name. returns (matched, category, snippet) or None"""
    if not text: return None
    pos = bank_mentions(text)
    if not pos: return None
    low = text.lower()
    # an official counts only when named within ~300 chars of a mention of the bank
    for name, role in OFFICIAL_NAMES:
        j = low.find(name.lower())
        while j >= 0:
            near = [p for p in pos if abs(p[0] - j) < 300]
            if near:
                i, n = near[0]
                lo, hi = min(i, j), max(i + n, j + len(name))
                snip = re.sub(r"\s+", " ", text[max(0, lo - 60):hi + 60]).strip() if hi - lo < 260 else sentence_around(text, i, n)
                return name, ("المحافظ" if role == "المحافظ" else "منسوبو ساما"), snip[:360]
            j = low.find(name.lower(), j + 1)
    i, n = pos[0]
    snip = sentence_around(text, i, n)
    return text[i:i + n], refine_cat(snip, "البنك المركزي السعودي"), snip[:360]

def resolve_url(u):
    if "news.google.com/rss/articles" in u:
        try:
            from googlenewsdecoder import gnewsdecoder
            d = gnewsdecoder(u, interval=0)
            return d.get("decoded_url") if d.get("status", d.get("success")) else None
        except Exception:
            return None
    if "bing.com/news/apiclick" in u:
        q = urllib.parse.parse_qs(urllib.parse.urlparse(u).query)
        return (q.get("url") or [None])[0]
    return u

def fetch_page(url):
    """main text and publication date (YYYY-MM-DD or '') of an article page"""
    raw = fetch(url, tries=2, wait=3)
    if not raw: return "", ""
    try:
        import trafilatura
        doc = trafilatura.bare_extraction(raw.decode("utf-8", "ignore"), include_comments=False,
                                          include_tables=True, favor_precision=True, with_metadata=True)
        if not doc: return "", ""
        d = doc if isinstance(doc, dict) else doc.as_dict()
        return d.get("text") or "", (d.get("date") or "")[:10]
    except Exception:
        return "", ""

def fetch_text(url):
    return fetch_page(url)[0]

def verify_body(conn, items, workers=6):
    """open each candidate article, keep it only if the exact phrase is in its main text"""
    from concurrent.futures import ThreadPoolExecutor
    todo, seen = [], set()
    for it in items:
        k = hashlib.sha1(norm_title(it["title"]).encode()).hexdigest()[:20]
        if k in seen: continue
        seen.add(k)
        if conn.execute("SELECT 1 FROM checked WHERE k=?", (k,)).fetchone(): continue
        if conn.execute("SELECT 1 FROM articles WHERE id=?", (k,)).fetchone(): continue
        todo.append((k, it))
    if not todo: return 0
    def work(arg):
        k, it = arg
        real = resolve_url(it["url"])
        if not real: return k, it, None, None
        txt, pdate = fetch_page(real)
        if not txt: return k, it, None, None      # site blocked / unreadable: retry on a later cycle
        if pdate and pdate < MIN_DATE: return k, it, real, None   # old article re-dated by the search engine
        res = body_match(txt)
        if res: fulltext[k] = txt
        return k, it, real, res
    found, fulltext = [], {}
    with ThreadPoolExecutor(workers) as ex:
        for k, it, real, res in ex.map(work, todo):
            if real is None:
                continue  # could not open: try again next time
            conn.execute("INSERT OR REPLACE INTO checked VALUES(?,?,?,?)", (k, 1 if res else 0, real,
                         dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")))
            if res:
                cat = res[1]
                it.update(url=real, matched=res[0], category=cat, confidence=BODY, snippet=res[2])
                found.append(it)
    conn.commit()
    return len(save(conn, found))

MIN_DATE = CFG.get("min_date", f"{dt.date.today().year}-01-01")

VERIFY_BODY = os.environ.get("SAMA_BODY", "1") == "1"

def process(conn, raw_items, alert=True):
    kept, rest = [], []
    for it in raw_items:
        if not it.get("title"): continue
        if it.get("published") and it["published"][:10] < MIN_DATE: continue
        keep, m, cat, conf = classify(it["title"], it.get("summary", ""))
        if not keep:
            if not any(e in it["title"].lower() for e in EXCLUDE): rest.append(it)
            continue
        it.update(matched=m, category=cat, confidence=conf)
        kept.append(it)
    new = save(conn, kept)
    if alert and new: send_alerts(new)
    nb = verify_body(conn, rest) if VERIFY_BODY and rest else 0
    return len(new) + nb

# ---------------------------------------------------------------- runs
def run_once(conn, alert=True, window="when:1d"):
    total = 0; _gdelt_off[0] = False
    for L in CFG["languages"]:
        for hl, gl, ceid in L["editions"]:
            total += process(conn, google_news(q_or(L["terms"]), hl, gl, ceid, L["code"], window), alert)
            time.sleep(1)
    for lang, (hl, gl, ceid) in (("ar", ("ar", "SA", "SA:ar")), ("en", ("en-US", "US", "US:en"))):
        for q in officials_queries(lang):
            total += process(conn, google_news(q, hl, gl, ceid, lang, window), alert)
    for q, lang, mkt in (("البنك المركزي السعودي", "ar", "ar-SA"), ("ساما البنك", "ar", "ar-SA"),
                         ("Saudi Central Bank", "en", "en-US"), ("SAMA Saudi", "en", "en-GB"),
                         ("Ayman Alsayari", "en", "en-US"), ("أيمن السياري", "ar", "ar-SA")):
        total += process(conn, bing_news(q, lang, mkt), alert)
    for q in CFG["gdelt_queries"]:
        total += process(conn, gdelt(q, timespan="1d"), alert)
    log(f"دورة رصد انتهت — جديد: {total}")
    return total

def deep_backfill(conn, since, until=None, days=1):
    """broader per-term queries in daily windows: Google's archive returns more per small window"""
    d = dt.date.fromisoformat(since)
    end = dt.date.fromisoformat(until) if until else dt.date.today() + dt.timedelta(days=1)
    total = 0
    while d < end:
        e = min(d + dt.timedelta(days=days), end)
        for hl, gl, ceid, lang, q in CFG.get("deep_queries", []):
            total += process(conn, google_news(q, hl, gl, ceid, lang, f"after:{d} before:{e}"), alert=False)
            time.sleep(1)
        if d.day == 1: log(f"[deep] {d} — جديد حتى الآن: {total}")
        d = e
    log(f"[deep] اكتمل — جديد: {total}")

def officials_backfill(conn, since, days=7):
    end = dt.date.today() + dt.timedelta(days=1); total = 0
    for lang, (hl, gl, ceid) in (("ar", ("ar", "SA", "SA:ar")), ("en", ("en-US", "US", "US:en"))):
        for q in officials_queries(lang):
            d = dt.date.fromisoformat(since)
            while d < end:
                e = min(d + dt.timedelta(days=days), end)
                total += process(conn, google_news(q, hl, gl, ceid, lang, f"after:{d} before:{e}"), alert=False)
                time.sleep(1); d = e
            log(f"[officials] {q[:40]} — جديد حتى الآن: {total}")
    log(f"[officials] اكتمل — جديد: {total}")

def backfill(conn, since, until=None):
    start = dt.date.fromisoformat(since)
    end = dt.date.fromisoformat(until) if until else dt.date.today() + dt.timedelta(days=1)
    grand = 0
    def chunks(days):
        d = start
        while d < end:
            e = min(d + dt.timedelta(days=days), end)
            yield d, e; d = e
    for L in CFG["languages"]:
        hl, gl, ceid = L["editions"][0]
        for a, b in chunks(L["backfill_chunk_days"]):
            n = process(conn, google_news(q_or(L["terms"]), hl, gl, ceid, L["code"], f"after:{a} before:{b}"), alert=False)
            grand += n; time.sleep(1.2)
        log(f"[{L['code']}] أرشيف حتى الآن: {grand}")
    for lang, (hl, gl, ceid) in (("ar", ("ar", "SA", "SA:ar")), ("en", ("en-US", "US", "US:en"))):
        for q in officials_queries(lang):
            for a, b in chunks(14):
                grand += process(conn, google_news(q, hl, gl, ceid, lang, f"after:{a} before:{b}"), alert=False)
                time.sleep(1)
    log(f"[officials] أرشيف حتى الآن: {grand}")
    # GDELT searches machine-translated text of 65+ languages (recent ~3 months reliably)
    for q in CFG["gdelt_queries"]:
        for a, b in chunks(7):
            grand += process(conn, gdelt(q, a.strftime("%Y%m%d000000"), b.strftime("%Y%m%d000000")), alert=False)
    log(f"اكتمل جمع الأرشيف — إجمالي جديد: {grand}")

# ---------------------------------------------------------------- alerts
def send_alerts(items):
    tok, chat = os.environ.get("TELEGRAM_BOT_TOKEN"), os.environ.get("TELEGRAM_CHAT_ID")
    smtp = os.environ.get("SMTP_HOST")
    if not (tok and chat) and not smtp: return
    important = [i for i in items if i["confidence"] == "مؤكد"] or items
    if tok and chat:
        for it in important[:20]:
            msg = f"🔔 رصد جديد — {it['category']}\n{it['title']}\n{it.get('source','')} | {it.get('lang','')} | {it.get('published','')}\n{it['url']}"
            data = urllib.parse.urlencode({"chat_id": chat, "text": msg, "disable_web_page_preview": "true"}).encode()
            try: urllib.request.urlopen(f"https://api.telegram.org/bot{tok}/sendMessage", data, timeout=20)
            except Exception as e: log("telegram error", e)
    if smtp:
        body = "\n\n".join(f"[{i['category']}] {i['title']}\n{i.get('source','')} — {i.get('published','')}\n{i['url']}" for i in important)
        m = MIMEText(body, "plain", "utf-8")
        m["Subject"] = f"راصد ساما: {len(important)} خبر جديد"
        m["From"] = os.environ.get("SMTP_USER", ""); m["To"] = os.environ["ALERT_EMAIL_TO"]
        try:
            with smtplib.SMTP(smtp, int(os.environ.get("SMTP_PORT", 587)), timeout=30) as s:
                s.starttls(); s.login(os.environ["SMTP_USER"], os.environ["SMTP_PASS"]); s.send_message(m)
        except Exception as e: log("email error", e)

# ---------------------------------------------------------------- export
def export(conn, outdir):
    os.makedirs(outdir, exist_ok=True)
    rows = conn.execute("SELECT published,title,source,lang,country,category,confidence,matched,engine,url,snippet FROM articles "
                        "ORDER BY published DESC").fetchall()
    cols = ["التاريخ (UTC)", "العنوان", "المصدر", "اللغة", "الدولة", "التصنيف", "مكان الذكر", "الكلمة المرصودة", "محرك الرصد", "الرابط", "المقتطف من نص الخبر"]
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook(); ws = wb.active; ws.title = "كل الأخبار"; ws.sheet_view.rightToLeft = True
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="0B5D4B")
    for r in rows: ws.append(list(r))
    for i, w in enumerate([17, 80, 22, 8, 8, 18, 14, 22, 13, 50, 80], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    ws.auto_filter.ref = ws.dimensions; ws.freeze_panes = "A2"
    s = wb.create_sheet("ملخص"); s.sheet_view.rightToLeft = True
    s.append(["الشهر", "عدد الأخبار"])
    for m, n in conn.execute("SELECT substr(published,1,7) m, count(*) FROM articles WHERE published!='' GROUP BY m ORDER BY m"):
        s.append([m, n])
    s.append([]); s.append(["اللغة", "عدد الأخبار"])
    for l, n in conn.execute("SELECT lang, count(*) n FROM articles GROUP BY lang ORDER BY n DESC"):
        s.append([l, n])
    s.append([]); s.append(["التصنيف", "عدد الأخبار"])
    for l, n in conn.execute("SELECT category, count(*) n FROM articles GROUP BY category ORDER BY n DESC"):
        s.append([l, n])
    x = os.path.join(outdir, "sama_news.xlsx"); wb.save(x)
    j = os.path.join(outdir, "sama_news.json")
    json.dump([dict(zip(["d", "t", "s", "l", "c", "cat", "conf", "m", "e", "u"], r)) for r in rows],
              open(j, "w", encoding="utf-8"), ensure_ascii=False)
    tpl = open(os.path.join(BASE, "dashboard_template.html"), encoding="utf-8").read()
    data = json.dumps([dict(zip(["d", "t", "s", "l", "c", "cat", "conf", "m", "e", "u"], r)) for r in rows], ensure_ascii=False)
    tpl = tpl.replace("/*DATA*/[]", data.replace("</", "<\\/")).replace("/*UPDATED*/", dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    open(os.path.join(outdir, "dashboard.html"), "w", encoding="utf-8").write(tpl)
    log(f"تم التصدير: {len(rows)} خبر → {x}")
    return x, j

# ---------------------------------------------------------------- main
def verify_dates(conn, workers=6):
    """headline matches: open the article once, drop it if the page says it was published before MIN_DATE"""
    from concurrent.futures import ThreadPoolExecutor
    rows = conn.execute("SELECT id,url FROM articles WHERE confidence='مؤكد' AND id NOT IN (SELECT k FROM checked WHERE final_url LIKE 'date:%')").fetchall()
    def work(r):
        real = resolve_url(r[1])
        if not real: return r[0], None, ""
        return r[0], real, fetch_page(real)[1]
    old = 0
    with ThreadPoolExecutor(workers) as ex:
        for aid, real, pdate in ex.map(work, rows):
            if real is None: continue
            if pdate and pdate < MIN_DATE:
                conn.execute("DELETE FROM articles WHERE id=?", (aid,)); old += 1
            else:
                conn.execute("UPDATE articles SET url=? WHERE id=?", (real, aid))
            conn.execute("INSERT OR REPLACE INTO checked VALUES(?,?,?,?)", (aid, 1, "date:" + (pdate or "?"), dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")))
    conn.commit(); log(f"فحص التواريخ: {len(rows)} خبر، حُذف القديم منها: {old}")

def reclassify(conn):
    """re-run the relevance rules on stored headlines (after editing config.json)"""
    drop = upd = 0; recheck = []
    for aid, title, conf0, snip in conn.execute("SELECT id,title,confidence,snippet FROM articles").fetchall():
        if conf0 == BODY:
            r = body_match(snip or "")
            if not r or any(e in title.lower() for e in EXCLUDE):
                conn.execute("DELETE FROM articles WHERE id=?", (aid,)); drop += 1
            else:
                cat = r[1] if r[1] != "البنك المركزي السعودي" else refine_cat(title, r[1])
                conn.execute("UPDATE articles SET category=? WHERE id=?", (cat, aid)); upd += 1
            continue
        keep, m, cat, conf = classify(title)
        if not keep:
            r = conn.execute("SELECT title,url,source,lang,country,published,engine FROM articles WHERE id=?", (aid,)).fetchone()
            recheck.append(dict(zip(["title", "url", "source", "lang", "country", "published", "engine"], r)))
            conn.execute("DELETE FROM articles WHERE id=?", (aid,)); drop += 1
        else:
            conn.execute("UPDATE articles SET matched=?,category=?,confidence=? WHERE id=?", (m, cat, conf, aid)); upd += 1
    conn.commit(); log(f"إعادة التصنيف: حذف {drop}، تحديث {upd}")
    keep_ex = [it for it in recheck if not any(e in it["title"].lower() for e in EXCLUDE)]
    if keep_ex and VERIFY_BODY:
        conn.executemany("DELETE FROM checked WHERE k=?", [(hashlib.sha1(norm_title(it["title"]).encode()).hexdigest()[:20],) for it in keep_ex])
        log(f"فحص نص {len(keep_ex)} خبر عنوانه يذكر «ساما» فقط… أُكّد منها: {verify_body(conn, keep_ex)}")

REC = lambda r: {"d": r[0], "t": r[1], "s": r[2], "l": r[3], "cat": r[5], "conf": r[6], "u": r[9], "x": r[10] or ""}
SEL = "SELECT published,title,source,lang,country,category,confidence,matched,engine,url,snippet FROM articles "

def build_site(conn, outdir):
    """archive.json (everything up to yesterday) + days/<today>.json + meta.json"""
    os.makedirs(os.path.join(outdir, "days"), exist_ok=True)
    today = dt.datetime.now(dt.timezone.utc).date().isoformat()
    arch = [REC(r) for r in conn.execute(SEL + "WHERE substr(published,1,10) < ? ORDER BY published DESC", (today,))]
    json.dump(arch, open(os.path.join(outdir, "archive.json"), "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    write_days(conn, outdir, [today])
    json.dump({"archive_end": today, "updated": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")},
              open(os.path.join(outdir, "meta.json"), "w"))
    log(f"site: archive {len(arch)} → {outdir}")

def write_days(conn, outdir, days):
    os.makedirs(os.path.join(outdir, "days"), exist_ok=True)
    for d in days:
        rows = [REC(r) for r in conn.execute(SEL + "WHERE substr(published,1,10)=? ORDER BY published DESC", (d,))]
        json.dump(rows, open(os.path.join(outdir, "days", f"{d}.json"), "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
        log(f"day {d}: {len(rows)}")

def live(conn, outdir, archive_end, seed_dir=None, cache=None):
    """scheduled job: seed from existing day files, fetch the last 2 days, rewrite the last 3 day files"""
    today = dt.datetime.now(dt.timezone.utc).date()
    days = [(today - dt.timedelta(days=i)).isoformat() for i in (2, 1, 0)]
    seed_dir = seed_dir or os.path.join(outdir, "days")
    for d in days:
        f = os.path.join(seed_dir, f"{d}.json")
        if not os.path.exists(f): continue
        for r in json.load(open(f, encoding="utf-8")):
            if r.get("conf") != BODY and not classify(r["t"])[0]: continue
            save(conn, [{"title": r["t"], "url": r["u"], "source": r["s"], "lang": r["l"], "published": r["d"], "engine": "",
                         "matched": "", "category": r["cat"], "confidence": r["conf"], "snippet": r.get("x", "")}])
    if cache and os.path.exists(cache):          # articles already checked recently (skip re-opening them)
        conn.executemany("INSERT OR IGNORE INTO checked VALUES(?,?,?,?)", json.load(open(cache)))
        conn.commit()
    run_once(conn, window="when:2d")
    write_days(conn, outdir, days)
    json.dump({"archive_end": archive_end, "updated": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")},
              open(os.path.join(outdir, "meta.json"), "w"))
    if cache:
        cut = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=7)).strftime("%Y-%m-%d")
        rows = conn.execute("SELECT k,ok,final_url,checked_at FROM checked WHERE checked_at >= ?", (cut,)).fetchall()
        os.makedirs(os.path.dirname(cache), exist_ok=True)
        json.dump(rows, open(cache, "w"), separators=(",", ":"))
    print("CHANGED_FILES", " ".join(["meta.json"] + [f"days/{d}.json" for d in days]))

def main():
    ap = argparse.ArgumentParser()
    sp = ap.add_subparsers(dest="cmd", required=True)
    b = sp.add_parser("backfill"); b.add_argument("--since", default=f"{dt.date.today().year}-01-01"); b.add_argument("--until")
    dp = sp.add_parser("deep"); dp.add_argument("--since", default=f"{dt.date.today().year}-01-01"); dp.add_argument("--until")
    sp.add_parser("run"); sp.add_parser("reclassify")
    of = sp.add_parser("officials"); of.add_argument("--since", default=f"{dt.date.today().year}-01-01")
    st = sp.add_parser("site"); st.add_argument("--out", default=os.path.join(BASE, "site"))
    lv = sp.add_parser("live"); lv.add_argument("--out", default=os.path.join(BASE, "site"))
    lv.add_argument("--archive-end"); lv.add_argument("--seed"); lv.add_argument("--cache")
    l = sp.add_parser("loop"); l.add_argument("--every", type=int, default=15, help="minutes")
    e = sp.add_parser("export"); e.add_argument("--out", default=os.path.join(BASE, "output"))
    a = ap.parse_args()
    conn = db()
    if a.cmd == "backfill": backfill(conn, a.since, a.until); export(conn, os.path.join(BASE, "output"))
    elif a.cmd == "deep": deep_backfill(conn, a.since, a.until); export(conn, os.path.join(BASE, "output"))
    elif a.cmd == "run": run_once(conn)
    elif a.cmd == "officials": officials_backfill(conn, a.since)
    elif a.cmd == "site": build_site(conn, a.out)
    elif a.cmd == "live":
        ae = a.archive_end or json.load(open(os.path.join(a.out, "meta.json")))["archive_end"]
        live(conn, a.out, ae, a.seed, a.cache)
    elif a.cmd == "reclassify": reclassify(conn); verify_dates(conn); export(conn, os.path.join(BASE, "output"))
    elif a.cmd == "export": export(conn, a.out)
    elif a.cmd == "loop":
        while True:
            try:
                run_once(conn); export(conn, os.path.join(BASE, "output"))
            except Exception as ex:
                log("cycle error:", ex)
            time.sleep(a.every * 60)

if __name__ == "__main__":
    main()
