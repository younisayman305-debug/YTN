# -*- coding: utf-8 -*-
"""
نظام مكتب عزام - نسخة أندرويد (تعمل مستقلة بدون الكمبيوتر).
نفس منطق الحسابات والكشوف في azzam_core.py (نسخة من برنامج المكتب)،
ويعمل خادم ويب محلي داخل التطبيق تعرضه واجهة WebView (python-for-android: bootstrap=webview).
"""
import os, sys, types, re, json, time, secrets, threading, sqlite3, shutil, tempfile, hmac
import urllib.parse, webbrowser, datetime, http.server

PORT = 8765


# ---- tkinter غير موجود على أندرويد: نستبدله بوحدة فارغة لأن الواجهة الرسومية لا تُستعمل هنا ----
def _stub_tkinter():
    class _D:
        def __init__(self, *a, **k): pass
        def __getattr__(self, n): return _D()
        def __call__(self, *a, **k): return _D()

    def mod(name):
        m = types.ModuleType(name)
        m.__getattr__ = lambda n: _D if n[:1].isupper() else _D()
        return m
    tk = mod("tkinter")
    tk.TclError = type("TclError", (Exception,), {})
    subs = {n: mod("tkinter." + n) for n in ("ttk", "messagebox", "filedialog", "simpledialog")}
    for n, m in subs.items():
        setattr(tk, n, m)
        sys.modules["tkinter." + n] = m
    sys.modules["tkinter"] = tk


try:
    import tkinter  # noqa
except ImportError:
    _stub_tkinter()

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import azzam_core as core                                    # noqa: E402
import pages                                                 # noqa: E402

DATA = os.environ.get("ANDROID_PRIVATE") or os.environ.get("AZZAM_DATA") or HERE
core.APP_DIR = DATA
core.DB_FILE = os.path.join(DATA, "office.db")

LOCK = threading.RLock()
TOK = {}                                                       # رموز مؤقتة لفتح كشف/نسخة في Chrome
esc = core.esc
CSS = """<style>
.nav{display:flex;gap:6px;margin:0 0 12px;overflow-x:auto;white-space:nowrap;padding-bottom:4px}
.nav a,.mbar a,.mbar button,.btn,.btn2{background:#1e3a5f;color:#fff;text-decoration:none;padding:9px 14px;border-radius:8px;
 border:0;font-size:15px;font-family:inherit;display:inline-block}
.btn2{background:#e2e8f0;color:#0f172a;margin:4px 0 0 6px}.btn2.red{background:#fee2e2;color:#b91c1c}
.mbar{background:#fff;border:1px solid #cbd5e1;border-radius:10px;padding:10px;margin:8px;display:flex;
 flex-direction:column;gap:8px;font-family:Tahoma,Arial,sans-serif;direction:rtl}
.mbar form{display:flex;gap:6px;align-items:center;flex-wrap:wrap}.mbar input{padding:8px;font-size:15px;width:9.5em}
.lst td,.lst th{padding:9px 6px;border-bottom:1px solid #e2e8f0;text-align:right}.lst a{color:#1d4ed8}
.neg{color:#dc2626}.box{background:#fff;border-radius:10px;padding:12px;margin-bottom:10px}
.item{display:block;position:relative;background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:10px 12px;margin:8px 0;
 color:#0f172a;text-decoration:none;line-height:1.7}.item .go{position:absolute;left:10px;top:10px}
.flt{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0}.flt input,.flt select{flex:1;min-width:7em}
.acts{margin-top:10px}.sum{color:#475569;font-size:13px}.sumtxt{background:#f1f5f9;border-radius:8px;padding:10px;line-height:1.9}
button.gray{background:#e2e8f0;color:#0f172a}button.redb{background:#dc2626}button.okb{background:#15803d}
</style>"""
NAV = (CSS + "<div class='nav'><a href='/'>الرئيسية</a><a href='/tbl?t=trips'>الرحلات</a><a href='/tbl?t=payments'>الدفعات</a>"
       "<a href='/drivers'>السائقون</a><a href='/clients'>المكاتب</a><a href='/certs'>الشهادات</a>"
       "<a href='/prices'>الأسعار</a><a href='/undo'>↩ تراجع</a><a href='/tools'>أدوات</a></div>")

_orig_wpage = core.wpage


def _wpage(body):
    if "name='pw'" in body or "<!--NONAV-->" in body:
        return _orig_wpage(CSS + body)
    return _orig_wpage(NAV + body)


core.wpage = _wpage


def open_db():
    c = sqlite3.connect(core.DB_FILE, check_same_thread=False, timeout=15)
    c.row_factory = sqlite3.Row
    return c


def boot_db():
    core.init_db().close()
    core.db = open_db()
    pages.ensure_schema(core.db)
    core.sync_all_parties()


def has_pw():
    r = core.db.execute("SELECT v FROM settings WHERE k='pw_hash'").fetchone()
    return bool(r and r[0])


def ext_open(url):
    """يفتح الرابط خارج التطبيق (Chrome / واتساب)."""
    try:
        from jnius import autoclass
        Intent, Uri = autoclass("android.content.Intent"), autoclass("android.net.Uri")
        act = autoclass("org.kivy.android.PythonActivity").mActivity
        it = Intent(Intent.ACTION_VIEW, Uri.parse(url))
        it.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
        act.startActivity(it)
    except Exception:
        webbrowser.open(url)


def new_token(kind, **kw):
    now = time.time()
    for k in [k for k, v in TOK.items() if v["exp"] < now]:
        TOK.pop(k, None)
    t = secrets.token_urlsafe(18)
    TOK[t] = dict(kind=kind, exp=now + 600, **kw)
    return t


def inject(page, toolbar):
    page = re.sub(r"<body[^>]*>", lambda m: m.group(0) + toolbar, page, count=1)
    return page.replace("</head>", "<meta name='viewport' content='width=820'><style>.bar{display:none!important}"
                        "body{background:#e9eef5}</style></head>", 1)


class H(pages.Pages, core.WebHandler):
    POSTS = ("setup", "wa", "save", "delete", "undo", "settle", "batch", "pw")

    def q(self):
        u = urllib.parse.urlparse(self.path)
        return u.path, {k: v[0] for k, v in urllib.parse.parse_qs(u.query).items()}

    def html(self, s, code=200):
        self.out(s.encode("utf-8") if isinstance(s, str) else s, code)

    def ext(self, url):
        ext_open(url)

    def share_html(self, page):
        t = new_token("html", html=page)
        ext_open(f"http://127.0.0.1:{PORT}/t/{t}")

    def inject(self, page, toolbar):
        return inject(page, toolbar)

    def read_form(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(min(n, 300000)).decode("utf-8", "replace")
        multi = urllib.parse.parse_qs(raw, keep_blank_values=True)
        return {k: v[0] for k, v in multi.items()}, multi

    def do_GET(self):
        path, q = self.q()
        try:
            with LOCK:
                if path.startswith("/t/"):
                    return self.token_page(path[3:])
                if not has_pw():
                    return self.setup_page()
                if not self.authed():
                    return self.login_page()
                name = path.strip("/")
                fn = getattr(self, "g_" + name, None) if re.fullmatch(r"[a-z]+", name) else None
                if fn:
                    return fn(q)
                return core.WebHandler.do_GET(self)
        except Exception as e:
            self.html(core.wpage(f"<div class='err'>حدث خطأ: {esc(e)}</div>"), 500)

    def do_POST(self):
        path = self.path.split("?")[0]
        name = path.strip("/")
        try:
            if path == "/import":
                return self.do_import()
            if path == "/logo":
                return self.do_logo()
            if name in self.POSTS:
                d, multi = self.read_form()
                with LOCK:
                    if name == "setup":
                        return self.p_setup(d, multi)
                    if not self.authed():
                        return self.go("/")
                    return getattr(self, "p_" + name)(d, multi)
            with LOCK:
                return core.WebHandler.do_POST(self)
        except Exception as e:
            self.html(core.wpage(f"<div class='err'>حدث خطأ: {esc(e)}</div>"), 500)

    # ---------- أول تشغيل ----------
    def setup_page(self, err=""):
        e = f"<div class='err'>{esc(err)}</div>" if err else ""
        self.html(core.wpage(
            "<!--NONAV--><div class='card'>" + e + "<b>أول تشغيل: اختر كلمة مرور</b>"
            "<form method='post' action='/setup'><label>كلمة المرور (4 أحرف على الأقل)</label>"
            "<input type='password' name='p1'><label>أعد كتابتها</label><input type='password' name='p2'>"
            "<button>حفظ ودخول</button></form></div>"
            "<div class='card'><b>أو استورد بيانات المكتب (ملف office.db من الكمبيوتر)</b>" + self.import_form() + "</div>"))

    def p_setup(self, d, multi):
        if has_pw():
            return self.go("/")
        p1, p2 = d.get("p1", ""), d.get("p2", "")
        if len(p1) < 4 or p1 != p2:
            return self.setup_page("كلمتا المرور غير متطابقتين أو أقل من 4 أحرف")
        salt = secrets.token_hex(16)
        core.set_setting("pw_salt", salt)
        core.set_setting("pw_hash", core.hash_pw(p1, salt))
        sid = secrets.token_hex(24)
        core.web["sessions"].add(sid)
        self.go("/", f"sid={sid}; HttpOnly; SameSite=Strict; Path=/")

    # ---------- السائقون ومكاتب النقل ----------
    def lst(self, party):
        tbl = "drivers" if party == "driver" else "clients"
        rows = ""
        for r in core.db.execute(f"SELECT * FROM {tbl} WHERE name<>'' ORDER BY name").fetchall():
            r = dict(r)
            b = core.driver_stats(r)["net"] if party == "driver" else core.party_stats("client", r)["bal"]
            sub = esc(r.get("car_no") or "") if party == "driver" else ""
            nm = urllib.parse.quote(r["name"])
            rows += (f"<tr><td><a href='/statement?party={party}&name={nm}'>{esc(r['name'])}</a><br><small>{sub}</small></td>"
                     f"<td class='{'neg' if b < -0.005 else ''}'>{core.money(b)}</td>"
                     f"<td><a href='/settle?party={party}&name={nm}'>⚖️</a> <a href='/edit?t={tbl}&id={r['id']}'>✏️</a></td></tr>")
        title = "السائقون / السيارات" if party == "driver" else "مكاتب النقل"
        extra = " <a class='btn2' href='/batch'>🖨 كشوف الجميع</a>" if party == "driver" else ""
        self.html(core.wpage(self.msg_html(self.q()[1]) + f"<div class='box'><b>{title}</b> <a class='btn' href='/edit?t={tbl}'>➕ إضافة</a>{extra}"
                             f"<table class='lst' style='width:100%'><tr><th>الاسم (كشف الحساب)</th><th>الرصيد</th><th></th></tr>{rows}</table></div>"))

    def g_drivers(self, q):
        self.lst("driver")

    def g_clients(self, q):
        self.lst("client")

    # ---------- كشف الحساب ----------
    def g_statement(self, q):
        party, name = q.get("party", "driver"), q.get("name", "")
        d1, d2 = q.get("d1", ""), q.get("d2", "")
        if party not in ("driver", "client") or not (core._okdate(d1) and core._okdate(d2)):
            return self.go("/")
        tbl = "drivers" if party == "driver" else "clients"
        r = core.db.execute(f"SELECT * FROM {tbl} WHERE name=?", (name,)).fetchone()
        if not r:
            return self.go("/")
        page = core.statement_page(party, name, d1, d2, auto_print=False)
        hid = f"<input type='hidden' name='party' value='{party}'><input type='hidden' name='name' value='{esc(name)}'>"
        qs = urllib.parse.urlencode({"party": party, "name": name, "d1": d1, "d2": d2})
        inv = f"<a href='/invoice?{esc(qs)}'>🧾 فاتورة الفترة</a>" if party == "client" else ""
        err = f"<div style='color:#b91c1c'>⚠ {esc(q['err'])}</div>" if q.get("err") else ""
        bar = (f"<div class='mbar'><a href='/{party}s'>⬅ رجوع</a>{err}"
               f"<form method='get' action='/statement'>{hid}من <input name='d1' value='{esc(d1)}' placeholder='2026-01'>"
               f"إلى <input name='d2' value='{esc(d2)}' placeholder='فارغ=اليوم'><button>عرض</button></form>"
               f"<form method='post' action='/wa'>{hid}<input type='hidden' name='back' value='/statement?{esc(qs)}'>"
               f"رقم واتساب <input name='phone' value='{esc(r['phone'] or '')}' inputmode='tel'>"
               f"<button>💬 رسالة واتساب</button></form>"
               f"<a href='/pdf?{esc(qs)}'>📄 حفظ كـ PDF (يفتح في Chrome)</a>{inv}"
               f"<a href='/settle?party={party}&name={urllib.parse.quote(name)}'>⚖️ تصفية الحساب</a>"
               f"<a href='/settlements?party={party}'>📜 سجل التصفيات</a></div>")
        self.html(inject(page, bar))

    def g_pdf(self, q):
        t = new_token("stmt", party=q.get("party", "driver"), name=q.get("name", ""), d1=q.get("d1", ""), d2=q.get("d2", ""))
        ext_open(f"http://127.0.0.1:{PORT}/t/{t}")
        self.go("/statement?" + urllib.parse.urlencode({k: q.get(k, "") for k in ("party", "name", "d1", "d2")}))

    def p_wa(self, d, multi):
        party, name = d.get("party", "driver"), d.get("name", "")
        tbl = "drivers" if party == "driver" else "clients"
        r = core.db.execute(f"SELECT * FROM {tbl} WHERE name=?", (name,)).fetchone()
        n = core.wa_number(d.get("phone", ""))
        if r and 8 <= len(n) <= 15:
            ext_open(f"https://wa.me/{n}?text=" + urllib.parse.quote(core.party_message_text(party, dict(r))))
        self.go(d.get("back") if (d.get("back") or "").startswith("/statement") else "/")

    def token_page(self, t):
        v = TOK.get(t)
        if not v or v["exp"] < time.time():
            return self.html("<meta charset='utf-8'><p dir='rtl'>انتهت صلاحية الرابط، ارجع للتطبيق وأعد المحاولة.</p>", 410)
        if v["kind"] == "html":
            return self.html(v["html"])
        if v["kind"] == "stmt":
            return self.html(core.statement_page(v["party"], v["name"], v["d1"], v["d2"], auto_print=True))
        if v["kind"] == "db":
            tmp = os.path.join(tempfile.mkdtemp(), "office.db")
            dst = sqlite3.connect(tmp)
            core.db.backup(dst)
            dst.close()
            body = open(tmp, "rb").read()
            shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
            self.send_response(200)
            self.send_header("Content-Type", "application/octet-stream")
            self.send_header("Content-Disposition", f"attachment; filename=office_{datetime.date.today()}.db")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

    # ---------- أدوات ----------
    def import_form(self):
        return ("<input type='file' id='f'><button type='button' onclick=\"var f=document.getElementById('f').files[0];"
                "if(!f)return;var o=document.getElementById('o');o.textContent='جاري الرفع...';"
                "fetch('/import',{method:'POST',body:f}).then(function(r){return r.text()}).then(function(t){"
                "o.textContent=t;if(t.indexOf('✅')==0)setTimeout(function(){location='/'},1200)})"
                ".catch(function(){o.textContent='فشل الرفع'})\">استيراد</button><p id='o'></p>")

    def g_dbfile(self, q):
        t = new_token("db")
        ext_open(f"http://127.0.0.1:{PORT}/t/{t}")
        self.go("/tools?ok=1")

    def g_tools(self, q):
        links = "".join(f"<a class='item' href='{h}'>{t}</a>" for h, t in (
            ("/batch", "🖨 كشوف حساب جميع السائقين دفعة واحدة"), ("/settlements", "⚖️ سجل التصفيات"),
            ("/audit", "📜 سجل النشاط"), ("/pw", "🔑 تغيير كلمة المرور"), ("/undo", "↩ التراجع عن آخر أمر")))
        logo = ("<input type='file' id='lg' accept='image/*'><button type='button' onclick=\"var f=document.getElementById('lg').files[0];"
                "if(!f)return;var o=document.getElementById('lo');o.textContent='جاري الرفع...';"
                "fetch('/logo',{method:'POST',body:f}).then(function(r){return r.text()}).then(function(t){o.textContent=t})"
                ".catch(function(){o.textContent='فشل الرفع'})\">رفع الشعار</button><p id='lo'></p>")
        self.html(core.wpage(
            f"<div class='box'><b>🧰 أدوات</b>{links}</div>"
            "<div class='box'><b>🖼 شعار المكتب</b>" + logo + "</div>"
            "<div class='box'><b>نسخة احتياطية</b><p>احفظ نسخة من كل بياناتك (تنزَّل من Chrome إلى مجلد التنزيلات). "
            "احتفظ بها خارج الهاتف.</p><a class='btn' href='/dbfile'>⬇ تنزيل نسخة office.db</a></div>"
            "<div class='box'><b>استيراد / استرجاع</b><p>اختر ملف office.db (نسخة عادية غير مشفّرة). "
            "تُحفظ بياناتك الحالية قبل الاستبدال.</p>" + self.import_form() + "</div>"))

    def do_logo(self):
        if not self.authed():
            return self.html("⛔ غير مسموح", 403)
        n = int(self.headers.get("Content-Length") or 0)
        if not 0 < n < 3_000_000:
            return self.html("❌ الصورة كبيرة (الحد 3 ميجابايت)")
        self.html(self.save_logo(self.rfile.read(n)))

    def do_import(self):
        fresh = not has_pw()
        if not fresh and not self.authed():
            return self.html("⛔ غير مسموح", 403)
        n = int(self.headers.get("Content-Length") or 0)
        if not 0 < n < 300_000_000:
            return self.html("❌ الملف غير صالح")
        tmp = os.path.join(DATA, "import.tmp")
        with open(tmp, "wb") as f:
            left = n
            while left > 0:
                chunk = self.rfile.read(min(65536, left))
                if not chunk:
                    break
                f.write(chunk)
                left -= len(chunk)
        try:
            c = sqlite3.connect(tmp)
            tabs = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            ok = c.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
            c.close()
            if not ok or not {"trips", "clients", "drivers", "settings"} <= tabs:
                raise ValueError("ليس ملف بيانات المكتب")
        except Exception as e:
            os.remove(tmp)
            return self.html(f"❌ ملف غير صالح: {esc(e)}")
        with LOCK:
            core.db.close()
            if os.path.exists(core.DB_FILE):
                shutil.copyfile(core.DB_FILE, os.path.join(DATA, "office_before_import.db"))
            os.replace(tmp, core.DB_FILE)
            boot_db()
        self.html("✅ تم استيراد البيانات")


def main():
    boot_db()
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", PORT), H)
    core.web["server"] = srv
    srv.serve_forever()


if __name__ == "__main__":
    main()
