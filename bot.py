"""بوت تيليجرام للاستعلام عن الأسعار.
كل الإعدادات والأسعار في ملف prices.xlsx، يعني ما تحتاج تعدّل الكود:
  - ورقة Prices   : الأصناف والأسعار
  - ورقة Settings : العملة والرسائل
  - ورقة Aliases  : أسماء عربية للأصناف (فيفادول -> fevadol)
"""
import difflib
import os
import re
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PRICES_FILE = os.path.join(HERE, "prices.xlsx")
TOKEN_FILE = os.path.join(HERE, "token.txt")

DEFAULTS = {
    "currency": "جنيه",
    "welcome_message": "أهلاً بيك 👋\nاكتب اسم الدواء أو الصنف وأنا برد عليك بالسعر،\nأو اضغط على زر «قائمة الأصناف» تحت عشان تتصفح الأصناف.",
    "missing_price_message": "السعر غير متوفر حالياً",
    "not_found_message": "ما لقيت الصنف ده. جرّب تكتب اسمو بالإنجليزي أو جزء منو.",
    "max_valid_price": "1000000000000",
    "max_results": "8",
}
_cache = {"mtime": None, "items": [], "settings": dict(DEFAULTS), "aliases": [],
          "index": {}, "vocab": []}


def norm(text):
    text = str(text).lower()
    text = re.sub(r"[\u064b-\u065f\u0640]", "", text)          # التشكيل
    text = re.sub(r"[أإآ]", "ا", text).replace("ة", "ه").replace("ى", "ي")
    text = re.sub(r"[^a-z0-9\u0600-\u06ff]+", " ", text).strip()
    return re.sub(r"(\d)\s+(mg|ml|gm|g|mcg|iu)\b", r"\1\2", text)


def to_price(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def load_data():
    """يقرأ الملف، ويعيد قراءتو تلقائياً لو اتغيّر. لو الملف فيهو مشكلة يفضل على القديم."""
    try:
        mtime = os.path.getmtime(PRICES_FILE)
        if _cache["mtime"] == mtime:
            return _cache
        wb = load_workbook(PRICES_FILE, read_only=True, data_only=True)
        ws = wb["Prices"] if "Prices" in wb.sheetnames else wb.worksheets[0]
        seen, items = set(), []
        for row in list(ws.iter_rows(values_only=True))[1:]:
            name, price = row[0], row[1] if len(row) > 1 else None
            if not name:
                continue
            key = (str(name).strip(), price)
            if key in seen:  # نفس الصنف بنفس السعر عند أكتر من مورد
                continue
            seen.add(key)
            items.append((str(name).strip(), to_price(price), norm(name)))
        settings = dict(DEFAULTS)
        if "Settings" in wb.sheetnames:
            for row in wb["Settings"].iter_rows(min_row=2, values_only=True):
                if row[0] and row[1] not in (None, ""):
                    settings[str(row[0]).strip()] = str(row[1])
        aliases = []
        if "Aliases" in wb.sheetnames:
            for row in wb["Aliases"].iter_rows(min_row=2, values_only=True):
                if row[0] and row[1]:
                    aliases.append((norm(row[0]), norm(row[1])))
            aliases.sort(key=lambda a: -len(a[0]))
        index = {}
        for i, it in enumerate(items):
            for w in set(it[2].split()):
                index.setdefault(w, set()).add(i)
        _cache.update(mtime=mtime, items=items, settings=settings, aliases=aliases,
                      index=index, vocab=list(index))
    except Exception as err:
        print("تحذير: ما قدرت أقرأ prices.xlsx، بستخدم النسخة القديمة:", err)
    return _cache


# كلمات الشكل الصيدلاني (حبوب، حقن...): بتفيد في الترتيب بس، ما بنشترطها
SOFT_GROUPS = [
    ("tab", "tabs", "tablet", "tablets"),
    ("inj", "injection", "injections", "amp", "ampoule", "ampoules", "vial", "vials"),
    ("syp", "syrup", "syr", "susp", "suspension"),
    ("cap", "caps", "capsule", "capsules"),
    ("cream", "crm"), ("drop", "drops"), ("gel",), ("oint", "ointment"),
    ("supp", "suppository", "suppositories"), ("sachet", "sachets"),
    ("spray",), ("sol", "solution"),
]
SOFT = {w: grp for grp in SOFT_GROUPS for w in grp}
FILLER = {"mg", "ml", "gm", "g", "mcg", "iu", "pcs", "of", "for", "the", "and", "with"}


def name_matches(token, data):
    """أرقام الأصناف اللي فيها الكلمة، بالتطابق الجزئي ثم التقريبي (لو الزبون غلط)."""
    index = data["index"]
    words = [w for w in index if token in w]
    if not words and not any(c.isdigit() for c in token):
        close = difflib.get_close_matches(token, data["vocab"], n=6, cutoff=0.72)
        if close:  # نخلّي الأقرب بس، عشان ما تدخل كلمات بعيدة
            ratio = lambda w: difflib.SequenceMatcher(None, token, w).ratio()
            best = ratio(close[0])
            words = [w for w in close if ratio(w) >= best - 0.05]
    ids = set()
    for w in words:
        ids |= index[w]
    return ids


def search(query, data=None):
    """يرجع (أول النتائج، العدد الكلي، أرقام ما لقيناها).
    اسم الدواء هو الأساس، وكلمات زي injection أو tab بس بتحسّن الترتيب."""
    data = data or load_data()
    q = norm(query)
    for alias, keyword in data["aliases"]:
        if alias in q:
            q = q.replace(alias, keyword)
    tokens = q.split()
    if not tokens:
        return [], 0, []
    names = [t for t in tokens if t not in SOFT and t not in FILLER]
    soft = [t for t in tokens if t in SOFT]
    if not names:           # الزبون كتب كلمة عامة بس (مثلاً: injection)
        names, soft = tokens, []
    has_digit = lambda t: any(c.isdigit() for c in t)
    found, missing = [], []
    for t in names:
        ids = name_matches(t, data)
        if ids:
            found.append((t, ids))
        else:
            missing.append(t)
    if not found or any(not has_digit(t) for t in missing):
        return [], 0, missing   # اسم الدواء نفسو ما اتلقى
    sets = [ids for _, ids in found]
    hits = set.intersection(*sets)
    if not hits:  # ما في صنف فيهو كل الكلمات: نعتمد على الأسماء، والأرقام (التركيز) نتجاهلها
        words_only = [ids for t, ids in found if not has_digit(t)] or sets
        hits = set.intersection(*words_only) or set.union(*words_only)
        missing += [t for t, ids in found if has_digit(t) and not (hits & ids)]
    items = data["items"]
    first = names[0]

    def rank(i):
        nn = items[i][2]
        matched = sum(i in s for s in sets)
        starts = any(w.startswith(first) for w in nn.split()[:1])
        soft_hits = sum(any(w in nn for w in SOFT[t]) for t in soft)
        return (-matched, not starts, -soft_hits, len(nn), nn)

    ranked = sorted(hits, key=rank)
    n = int(data["settings"]["max_results"])
    return [items[i] for i in ranked[:n]], len(ranked), missing


def fmt_price(price, settings):
    if price is None or price <= 0 or price > float(settings["max_valid_price"]):
        return settings["missing_price_message"]
    return f"{price:,.0f} {settings['currency']}"


def answer(query):
    data = load_data()
    s = data["settings"]
    hits, total, missing = search(query, data)
    if not hits:
        print("NOT FOUND:", query)  # بتظهر في اللوغ عشان تعرف الزبائن بيسألو عن شنو
        return s["not_found_message"]
    text = "\n\n".join(f"{n}\n💰 {fmt_price(p, s)}" for n, p, _ in hits)
    if missing:
        text = f"ما لقيت «{' '.join(missing)}» بالضبط، دي أقرب الأصناف:\n\n" + text
    if total > len(hits):
        text += f"\n\nفي {total - len(hits)} نتيجة زيادة، اكتب اسم الصنف بالتفصيل أكتر."
    return text


def start_health_server():
    """Render (خدمة Web) بتطلب إن البرنامج يفتح بورت، فبنشغّل سيرفر صغير يرد OK."""
    import threading
    from http.server import BaseHTTPRequestHandler, HTTPServer

    class Health(BaseHTTPRequestHandler):
        def do_GET(self):
            self.send_response(200)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"OK")

        def do_HEAD(self):
            self.send_response(200)
            self.end_headers()

        def log_message(self, *args):
            pass

    port = int(os.environ["PORT"])
    server = HTTPServer(("0.0.0.0", port), Health)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server


BTN_LIST = "📋 قائمة الأصناف"
BTN_HELP = "ℹ️ مساعدة"
PAGE_SIZE = 30
GROUP_LABELS = {"ar": "عربي", "sym": "#"}


def main_keyboard():
    """الأزرار الثابتة اللي بتظهر تحت في المحادثة."""
    from telegram import ReplyKeyboardMarkup
    return ReplyKeyboardMarkup([[BTN_LIST, BTN_HELP]], resize_keyboard=True)


def group_key(name):
    ch = name[:1]
    if "\u0600" <= ch <= "\u06ff":
        return "ar"
    return ch.upper() if ch.isascii() and ch.isalpha() else "sym"


def group_items(items):
    """يقسّم الأصناف حسب أول حرف، ومرتبة أبجدياً."""
    groups = {}
    for it in items:
        groups.setdefault(group_key(it[0]), []).append(it)
    for v in groups.values():
        v.sort(key=lambda it: it[0].lower())
    return groups


def browse_page(key, page, data=None):
    data = data or load_data()
    items = group_items(data["items"]).get(key, [])
    pages = max(1, -(-len(items) // PAGE_SIZE))
    page = min(max(page, 0), pages - 1)
    chunk = items[page * PAGE_SIZE:(page + 1) * PAGE_SIZE]
    lines = [f"• {n} — {fmt_price(p, data['settings'])}" for n, p, _ in chunk]
    label = GROUP_LABELS.get(key, key)
    text = f"📋 {label}  (صفحة {page + 1} من {pages})\n\n" + "\n".join(lines)
    return text, page, pages


def letters_markup():
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup
    keys = sorted(group_items(load_data()["items"]),
                  key=lambda k: (k in GROUP_LABELS, k))
    buttons = [InlineKeyboardButton(GROUP_LABELS.get(k, k), callback_data=f"L:{k}:0")
               for k in keys]
    return InlineKeyboardMarkup([buttons[i:i + 6] for i in range(0, len(buttons), 6)])


def nav_markup(key, page, pages):
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("◀️ السابق", callback_data=f"L:{key}:{page - 1}"))
    if page < pages - 1:
        nav.append(InlineKeyboardButton("التالي ▶️", callback_data=f"L:{key}:{page + 1}"))
    rows = [nav] if nav else []
    rows.append([InlineKeyboardButton("🔤 الحروف", callback_data="ABC")])
    return InlineKeyboardMarkup(rows)


LETTERS_TEXT = "اختار الحرف اللي يبدأ بيهو اسم الصنف 👇"


async def start(update, ctx):
    await update.message.reply_text(
        load_data()["settings"]["welcome_message"], reply_markup=main_keyboard())


async def reply(update, ctx):
    text = update.message.text.strip()
    if text == BTN_LIST:
        await update.message.reply_text(LETTERS_TEXT, reply_markup=letters_markup())
        return
    if text == BTN_HELP:
        msg = load_data()["settings"]["welcome_message"]
    else:
        msg = answer(text)
    await update.message.reply_text(msg, reply_markup=main_keyboard())


async def on_button(update, ctx):
    q = update.callback_query
    await q.answer()
    try:
        parts = q.data.split(":")
        if parts[0] == "L":
            text, page, pages = browse_page(parts[1], int(parts[2]))
            markup = nav_markup(parts[1], page, pages)
        else:
            text, markup = LETTERS_TEXT, letters_markup()
        await q.edit_message_text(text, reply_markup=markup)
    except Exception as err:
        print("خطأ في الأزرار:", err)


def main():
    from telegram.ext import (ApplicationBuilder, CallbackQueryHandler,
                              CommandHandler, MessageHandler, filters)

    # على السيرفر التوكن بيجي من متغير BOT_TOKEN، وعلى التلفون من token.txt
    token = os.environ.get("BOT_TOKEN") or open(
        TOKEN_FILE, encoding="utf-8").read().strip()
    if os.environ.get("PORT"):  # بنكون على Render
        start_health_server()
    app = ApplicationBuilder().token(token).build()
    app.add_handler(CommandHandler(["start", "help"], start))
    app.add_handler(CallbackQueryHandler(on_button))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, reply))
    app.run_polling()


if __name__ == "__main__":
    main()
