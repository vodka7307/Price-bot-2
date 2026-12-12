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
    "welcome_message": "أهلاً بيك 👋\nاكتب اسم الدواء أو الصنف وأنا برد عليك بالسعر.",
    "missing_price_message": "السعر غير متوفر حالياً",
    "not_found_message": "ما لقيت الصنف ده. جرّب تكتب اسمو بالإنجليزي أو جزء منو.",
    "max_valid_price": "1000000000000",
    "max_results": "8",
}
_cache = {"mtime": None, "items": [], "settings": dict(DEFAULTS), "aliases": []}


def norm(text):
    text = str(text).lower()
    text = re.sub(r"[\u064b-\u065f\u0640]", "", text)          # التشكيل
    text = re.sub(r"[أإآ]", "ا", text).replace("ة", "ه").replace("ى", "ي")
    return re.sub(r"[^a-z0-9\u0600-\u06ff]+", " ", text).strip()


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
        _cache.update(mtime=mtime, items=items, settings=settings, aliases=aliases)
    except Exception as err:
        print("تحذير: ما قدرت أقرأ prices.xlsx، بستخدم النسخة القديمة:", err)
    return _cache


def search(query, data=None):
    """يرجع (أول النتائج، العدد الكلي)."""
    data = data or load_data()
    q = norm(query)
    for alias, keyword in data["aliases"]:
        if alias in q:
            q = q.replace(alias, keyword)
    tokens = q.split()
    if not tokens:
        return [], 0
    items = data["items"]
    hits = [it for it in items if all(t in it[2] for t in tokens)]
    if not hits:  # بحث تقريبي لو الزبون غلط في الكتابة
        words = {w: it for it in items for w in it[2].split()}
        close = []
        for t in tokens:
            close += difflib.get_close_matches(t, words, n=3, cutoff=0.75)
        hits = [it for it in items if any(c in it[2].split() for c in close)]
    hits.sort(key=lambda it: (len(it[2]), it[2]))
    return hits[: int(data["settings"]["max_results"])], len(hits)


def fmt_price(price, settings):
    if price is None or price <= 0 or price > float(settings["max_valid_price"]):
        return settings["missing_price_message"]
    return f"{price:,.0f} {settings['currency']}"


def answer(query):
    data = load_data()
    s = data["settings"]
    hits, total = search(query, data)
    if not hits:
        print("NOT FOUND:", query)  # بتظهر في اللوغ عشان تعرف الزبائن بيسألو عن شنو
        return s["not_found_message"]
    text = "\n\n".join(f"{n}\n💰 {fmt_price(p, s)}" for n, p, _ in hits)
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


BTN_SEARCH = "🔍 ابحث عن سعر"
BTN_HELP = "ℹ️ مساعدة"


def main_keyboard():
    """الأزرار الثابتة اللي بتظهر تحت في المحادثة."""
    from telegram import ReplyKeyboardMarkup
    return ReplyKeyboardMarkup(
        [[BTN_SEARCH, BTN_HELP]], resize_keyboard=True)


async def start(update, ctx):
    await update.message.reply_text(
        load_data()["settings"]["welcome_message"], reply_markup=main_keyboard())


async def reply(update, ctx):
    text = update.message.text.strip()
    s = load_data()["settings"]
    if text == BTN_SEARCH:
        msg = "اكتب اسم الصنف وأنا برد عليك بالسعر 👇"
    elif text == BTN_HELP:
        msg = s["welcome_message"]
    else:
        msg = answer(text)
    await update.message.reply_text(msg, reply_markup=main_keyboard())


def main():
    from telegram.ext import (ApplicationBuilder, CommandHandler,
                              MessageHandler, filters)

    # على السيرفر التوكن بيجي من متغير BOT_TOKEN، وعلى التلفون من token.txt
    token = os.environ.get("BOT_TOKEN") or open(
        TOKEN_FILE, encoding="utf-8").read().strip()
    if os.environ.get("PORT"):  # بنكون على Render
        start_health_server()
    app = ApplicationBuilder().token(token).build()
    app.add_handler(CommandHandler(["start", "help"], start))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, reply))
    app.run_polling()


if __name__ == "__main__":
    main()
