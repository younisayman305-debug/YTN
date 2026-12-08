# -*- coding: utf-8 -*-
"""صفحات نسخة الهاتف: نفس قواعد برنامج المكتب (التصفية، القفل، التراجع، الأسعار، الشهادات، الفواتير ...)."""
import os, re, glob, hmac, secrets, datetime, urllib.parse
import azzam_core as core

esc, money = core.esc, core.money


def today():
    return datetime.date.today().isoformat()


def q_(s):
    return urllib.parse.quote(str(s or ""))


# ------------------------------------------------------------------ تعريف الجداول (مطابق لتبويبات البرنامج)
def _routes():
    return core.routes()


SPECS = {
    "trips": {
        "title": "🚛 سجل الرحلات", "prefix": "T-", "month": "trip_date", "status": "status",
        "fields": [("trip_date", "التاريخ", "date"), ("agency", "اسم التوكيل", "text"), ("client", "مكتب النقل", "combo"),
                   ("importer", "الشركة المستوردة", "text"), ("cert", "رقم الشهادة", "combo"),
                   ("container", "رقم الحاوية", "text"), ("route", "خط السير", "combo"), ("size", "المقاس", "combo"),
                   ("bol", "رقم البوليصة", "text"), ("driver", "اسم السائق", "combo"), ("phone", "هاتف السائق", "text"),
                   ("trip_expenses", "مصاريف الرحلة", "num"), ("advances", "سُلف / إضافات", "num"),
                   ("status", "الحالة", "combo")],
        "required": ("trip_date", "client", "route", "size"),
        "combos": {"client": lambda: core.col("clients", "name"), "cert": core.all_certs, "route": _routes,
                   "size": lambda: core.SIZES, "driver": lambda: core.col("drivers", "name"),
                   "status": lambda: core.STATUSES}},
    "payments": {
        "title": "💰 الواصل لمكاتب النقل", "prefix": "", "month": "pay_date", "status": "",
        "fields": [("client", "مكتب النقل", "combo"), ("pay_type", "النوع", "combo"), ("pay_date", "تاريخ الواصل", "date"),
                   ("amount", "المبلغ", "num"), ("note", "ملاحظات", "text")],
        "required": ("client", "pay_date", "amount"),
        "combos": {"client": lambda: core.col("clients", "name"), "pay_type": lambda: ["مبلغ", "عهدة"]}},
    "clients": {
        "title": "🏢 مكاتب النقل", "prefix": "K-", "month": "", "status": "",
        "fields": [("name", "اسم مكتب النقل", "text"), ("phone", "رقم الهاتف", "text"),
                   ("old_transport", "حساب قديم للنقل", "num"), ("old_broker", "حساب قديم للمستخلص", "num"),
                   ("notes", "ملاحظات", "text")],
        "required": ("name",), "combos": {}},
    "drivers": {
        "title": "👷 السائقون", "prefix": "D-", "month": "", "status": "",
        "fields": [("name", "اسم السائق", "text"), ("phone", "رقم الهاتف", "text"), ("car_no", "رقم السيارة", "text"),
                   ("notes", "ملاحظات", "text")],
        "required": ("name",), "combos": {}},
    "fees": {
        "title": "🧾 مصاريف الشهادات", "prefix": "", "month": "", "status": "",
        "fields": [("cert", "رقم الشهادة", "text")] + [(k, l, "num") for k, l in core.FEES] +
                  [("other_note", "ملاحظة المصاريف الأخرى", "text")],
        "required": ("cert",), "combos": {}},
    "client_tariff": {
        "title": "💵 أسعار مكاتب النقل", "prefix": "", "month": "", "status": "",
        "fields": [("client", "مكتب النقل", "combo"), ("route", "خط السير", "text"), ("size", "المقاس", "combo"),
                   ("price", "سعر النولون", "num")],
        "required": ("client", "route", "size", "price"),
        "combos": {"client": lambda: core.col("clients", "name"), "size": lambda: core.SIZES}},
    "fleet_tariff": {
        "title": "🚚 أسعار السيارات", "prefix": "", "month": "", "status": "",
        "fields": [("route", "خط السير", "text"), ("size", "المقاس", "combo"), ("wage", "أجرة السائق", "num"),
                   ("custody", "العهدة", "num")],
        "required": ("route", "size"), "combos": {"size": lambda: core.SIZES}},
}
SELECTS = ("size", "status", "pay_type")


def ensure_schema(db):
    """يضيف أي جدول أو عمود ناقص (لقاعدة بيانات قديمة) كما يفعل برنامج المكتب عند التشغيل."""
    for table, sp in SPECS.items():
        flds = list(sp["fields"]) + ([("code", "", "text")] if sp["prefix"] else [])
        cols = ", ".join(f"{k} " + ("REAL DEFAULT 0" if kd == "num" else "TEXT DEFAULT ''") for k, _, kd in flds)
        db.execute(f"CREATE TABLE IF NOT EXISTS {table} (id INTEGER PRIMARY KEY AUTOINCREMENT, {cols})")
        have = {r[1] for r in db.execute(f"PRAGMA table_info({table})")}
        for k, _, kd in flds:
            if k not in have:
                db.execute(f"ALTER TABLE {table} ADD COLUMN {k} " + ("REAL DEFAULT 0" if kd == "num" else "TEXT DEFAULT ''"))
    db.commit()


def lock_reason(t, old, new):
    """سبب القفل: رحلة مغلقة، أو سجل يقع في فترة تمت تصفية حسابها."""
    out = []
    if t == "trips" and old is not None and old["status"] == core.CLOSED:
        out.append("هذه الرحلة مغلقة")
    if t in ("trips", "payments"):
        for row in (old, new):
            if row is not None:
                m = core.settled_msg(t, row)
                if m and m not in out:
                    out.append(m)
    return "، ".join(out)


def pw_ok(pw):
    salt, h = core.get_setting("pw_salt"), core.get_setting("pw_hash")
    return bool(h and pw and hmac.compare_digest(core.hash_pw(pw, salt), h))


def num_or(s):
    s = (s or "").replace(",", "").strip()
    return float(s) if s else 0.0


class Pages:
    # ---------- أدوات عامة ----------
    def msg_html(self, q):
        if "ok" in q:
            return "<div class='ok'>✅ تم الحفظ</div>"
        if q.get("err"):
            return f"<div class='err'>⚠ {esc(q['err'])}</div>"
        return ""

    def row(self, t, rid):
        r = core.db.execute(f"SELECT * FROM {t} WHERE id=?", (rid,)).fetchone()
        return r

    def pw_box(self, need, why=""):
        if not need:
            return ""
        return (f"<div class='err'>🔒 {esc(why)}<br>لا يمكن المتابعة إلا بكلمة مرور البرنامج.</div>"
                "<label>كلمة المرور</label><input type='password' name='unlock_pw' autocomplete='off'>")

    def field(self, sp, k, label, kind, val):
        v = "" if val in (None, "") else str(val)
        if kind == "num":
            v = "" if v in ("0", "0.0") else (v[:-2] if v.endswith(".0") else v)
            return f"<label>{label}</label><input type='number' step='any' inputmode='decimal' name='{k}' value='{esc(v)}'>"
        if kind == "date":
            return f"<label>{label}</label><input type='date' name='{k}' value='{esc(v)}'>"
        if kind == "combo":
            opts = list(sp["combos"].get(k, lambda: [])())
            if k in SELECTS:
                if v and v not in opts:
                    opts.append(v)
                return (f"<label>{label}</label><select name='{k}'>" + "".join(
                    f"<option{' selected' if o == v else ''}>{esc(o)}</option>" for o in opts) + "</select>")
            return (f"<label>{label}</label><input name='{k}' value='{esc(v)}' list='dl_{k}' autocomplete='off'>"
                    f"<datalist id='dl_{k}'>" + "".join(f"<option value='{esc(o)}'>" for o in opts) + "</datalist>")
        return f"<label>{label}</label><input name='{k}' value='{esc(v)}'>"

    # ---------- القوائم ----------
    def trip_card(self, r):
        c = core._trip_calc_cols(r)
        tag = c.get("settled_tag") or ""
        closed = " 🔒" if r["status"] == core.CLOSED else ""
        return (f"<b>{esc(r['trip_date'])} · {esc(r['client'])}</b>{closed}<br>"
                f"<small>{esc(r['container'])} · {esc(r['route'])} · {esc(r['size'])}</small><br>"
                f"<small>سائق: {esc(r['driver'])} · {esc(r['status'])} · شهادة: {esc(r['cert'])}</small><br>"
                f"<small>نولون {money(c['freight'])} + مصاريف {money(c['fees'])} = <b>{money(c['total'])}</b>"
                f" | صافي السائق {money(c['net'])}</small>" + (f"<br><small class='neg'>{esc(tag)}</small>" if tag else ""))

    def card_html(self, t, r):
        if t == "trips":
            return self.trip_card(r)
        if t == "payments":
            tag = core.settled_label(r, "payments")
            return (f"<b>{esc(r['pay_date'])} · {esc(r['client'])}</b><br><small>{esc(r['pay_type'])}: "
                    f"<b>{money(r['amount'])}</b> {esc(r['note'])}</small>" +
                    (f"<br><small class='neg'>{esc(tag)}</small>" if tag else ""))
        if t == "fees":
            tot = sum(core.num(r[k]) for k, _ in core.FEES)
            return f"<b>شهادة {esc(r['cert'])}</b><br><small>إجمالي المصاريف: <b>{money(tot)}</b> {esc(r['other_note'])}</small>"
        if t == "client_tariff":
            return (f"<b>{esc(r['client'])}</b><br><small>{esc(r['route'])} · {esc(r['size'])} ← "
                    f"<b>{money(r['price'])}</b></small>")
        if t == "fleet_tariff":
            return (f"<b>{esc(r['route'])} · {esc(r['size'])}</b><br><small>أجرة السائق <b>{money(r['wage'])}</b>"
                    f" · العهدة {money(r['custody'])}</small>")
        return f"<b>{esc(r['name'])}</b>"

    def g_tbl(self, q):
        t = q.get("t", "trips")
        sp = SPECS.get(t)
        if t in ("clients", "drivers"):
            return self.go("/" + t)
        if not sp:
            return self.go("/")
        text, month, stf = q.get("q", "").strip(), q.get("m", today()[:7]), q.get("s", "")
        limit = max(30, min(int(q.get("n", "60") or 60), 2000)) if str(q.get("n", "60")).isdigit() else 60
        mf = sp["month"]
        rows = [dict(r) for r in core.db.execute(
            f"SELECT * FROM {t} ORDER BY " + (f"{mf} DESC, id DESC" if mf else "id DESC"))]
        months = sorted({str(r[mf] or "")[:7] for r in rows if str(r[mf] or "")[:7]}, reverse=True) if mf else []
        if mf and month != "all":
            rows = [r for r in rows if str(r[mf] or "")[:7] == month]
        if sp["status"] and stf:
            kind, _, st = stf.partition(":")
            rows = [r for r in rows if (r[sp["status"]] != st if kind == "hide" else r[sp["status"]] == st)]
        if text:
            tl = text.lower()
            rows = [r for r in rows if any(tl in str(r.get(k) or "").lower() for k, _, _ in sp["fields"])]
        total = len(rows)
        cards = ""
        for r in rows[:limit]:
            cards += (f"<a class='item' href='/edit?t={t}&id={r['id']}'>{self.card_html(t, r)}"
                      f"<span class='go'>✏️</span></a>")
        sums = ""
        if t == "trips":
            cs = [core._trip_calc_cols(r) for r in rows]
            sums = (f"الرحلات: {total} · النولون {money(sum(c['freight'] for c in cs))} · الإجمالي "
                    f"{money(sum(c['total'] for c in cs))} · صافي السائقين {money(sum(c['net'] for c in cs))}")
        elif t == "payments":
            sums = f"العدد: {total} · الإجمالي {money(sum(core.num(r['amount']) for r in rows))}"
        else:
            sums = f"العدد: {total}"
        mopts = ""
        if mf:
            mopts = ("<select name='m'><option value='all'" + (" selected" if month == "all" else "") + ">كل الأشهر</option>" +
                     "".join(f"<option{' selected' if m == month else ''}>{m}</option>" for m in sorted(set(months + [today()[:7]]), reverse=True)) +
                     "</select>")
        sopts = ""
        if sp["status"]:
            vals = [""] + [f"hide:{x}" for x in core.STATUSES] + [f"only:{x}" for x in core.STATUSES]
            names = {"": "كل الحالات"}
            sopts = "<select name='s'>" + "".join(
                f"<option value='{esc(v)}'{' selected' if v == stf else ''}>" +
                esc(names.get(v) or (("إخفاء " if v.startswith("hide") else "") + v.split(':')[1] + ("" if v.startswith("hide") else " فقط"))) +
                "</option>" for v in vals) + "</select>"
        more = (f"<a class='btn2' href='/tbl?t={t}&q={q_(text)}&m={q_(month)}&s={q_(stf)}&n={limit + 60}'>عرض المزيد</a>"
                if total > limit else "")
        self.html(core.wpage(
            self.msg_html(q) +
            f"<div class='box'><b>{sp['title']}</b> <a class='btn' href='/edit?t={t}'>➕ إضافة</a>"
            f"<form method='get' action='/tbl' class='flt'><input type='hidden' name='t' value='{t}'>"
            f"<input name='q' value='{esc(text)}' placeholder='🔍 بحث'>{mopts}{sopts}<button>تطبيق</button></form>"
            f"<p class='sum'>{sums}</p>{cards or '<p>لا توجد سجلات</p>'}{more}</div>"))

    # ---------- نموذج الإضافة / التعديل ----------
    def render_form(self, t, rid, vals, errs=(), need_pw=False, why=""):
        sp = SPECS[t]
        old = self.row(t, rid) if rid else None
        lock = lock_reason(t, old, None) if old is not None else ""
        need_pw = need_pw or bool(lock)
        body = "".join(f"<div class='err'>⚠ {esc(e)}</div>" for e in errs)
        form = (f"<form method='post' action='/save'><input type='hidden' name='t' value='{t}'>"
                f"<input type='hidden' name='id' value='{rid or ''}'>")
        for k, label, kind in sp["fields"]:
            form += self.field(sp, k, label + (" *" if k in sp["required"] else ""), kind, vals.get(k))
        form += self.pw_box(need_pw, why or lock)
        form += "<button>💾 حفظ</button></form>"
        extra = ""
        back = f"/tbl?t={t}" if t not in ("clients", "drivers") else f"/{t}"
        if rid:
            extra += f"<a class='btn2 red' href='/delete?t={t}&id={rid}'>🗑 حذف</a>"
        if t == "trips" and rid:
            extra += f"<a class='btn2' href='/tripinv?id={rid}'>🧾 فاتورة الرحلة</a>"
            cert = (vals.get("cert") or "").strip()
            if cert:
                extra += f"<a class='btn2' href='/cert?c={q_(cert)}'>📄 ملف الشهادة</a>"
        if t in ("clients", "drivers") and rid and vals.get("name"):
            p = "client" if t == "clients" else "driver"
            nm = q_(vals["name"])
            extra += (f"<a class='btn2' href='/statement?party={p}&name={nm}'>📊 كشف حساب</a>"
                      f"<a class='btn2' href='/settle?party={p}&name={nm}'>⚖️ تصفية حساب</a>")
        script = ""
        if t == "trips":
            phones = {r[0]: r[1] for r in core.db.execute("SELECT name, phone FROM drivers WHERE name<>''")}
            script = ("<script>var P=" + core.json.dumps(phones).replace("<", "\\u003c") +
                      ";var d=document.querySelector('[name=driver]');d.addEventListener('input',function(){"
                      "var p=P[d.value],f=document.querySelector('[name=phone]');if(p&&!f.value)f.value=p;});</script>")
        title = ("✏️ تعديل" if rid else "➕ إضافة") + " — " + sp["title"]
        self.html(core.wpage(f"<div class='box'><b>{title}</b>{body}{form}<div class='acts'>{extra}"
                             f"<a class='btn2' href='{back}'>↩ رجوع</a></div></div>{script}"))

    def g_edit(self, q):
        t = q.get("t", "")
        if t not in SPECS:
            return self.go("/")
        rid = int(q["id"]) if q.get("id", "").isdigit() else None
        if rid:
            r = self.row(t, rid)
            if r is None:
                return self.go(f"/tbl?t={t}&err=" + q_("السجل غير موجود"))
            vals = dict(r)
        else:
            vals = {k: q.get(k, "") for k, _, _ in SPECS[t]["fields"]}
            for k, label, kind in SPECS[t]["fields"]:
                if kind == "date" and not vals.get(k):
                    vals[k] = today()
                if k == "status" and not vals.get(k):
                    vals[k] = core.STATUSES[0]
                if k == "size" and not vals.get(k):
                    vals[k] = core.SIZES[0]
                if k == "pay_type" and not vals.get(k):
                    vals[k] = "مبلغ"
        self.render_form(t, rid, vals)

    def parse_values(self, sp, d):
        out, errs = {}, []
        for k, label, kind in sp["fields"]:
            s = (d.get(k) or "").strip()
            if kind == "num":
                try:
                    out[k] = num_or(s)
                except ValueError:
                    errs.append(f"القيمة في «{label}» ليست رقماً")
            else:
                out[k] = s
        for k in sp["required"]:
            if k in out and out[k] in ("", None):
                errs.append("من فضلك أدخل «" + next(l for kk, l, _ in sp["fields"] if kk == k) + "»")
        return out, errs

    def p_save(self, d, multi):
        t = d.get("t", "")
        sp = SPECS.get(t)
        if not sp:
            return self.go("/")
        rid = int(d["id"]) if d.get("id", "").isdigit() else None
        vals, errs = self.parse_values(sp, d)
        if errs:
            return self.render_form(t, rid, d, errs)
        old = self.row(t, rid) if rid else None
        if rid and old is None:
            return self.go(f"/tbl?t={t}&err=" + q_("السجل لم يعد موجوداً"))
        if t == "trips" and vals.get("status") == core.CLOSED:
            probs = core.close_problems(vals)
            if probs:
                return self.render_form(t, rid, d, ["لا يمكن إغلاق الرحلة قبل استكمال الآتي:"] + probs)
        why = lock_reason(t, old, vals)
        if why and not pw_ok(d.get("unlock_pw", "")):
            errs = ["كلمة المرور غير صحيحة"] if d.get("unlock_pw") else []
            return self.render_form(t, rid, d, errs, True, why)
        db = core.db
        if rid is None:
            ks = list(vals)
            cur = db.execute(f"INSERT INTO {t} ({','.join(ks)}) VALUES ({','.join('?' * len(ks))})", [vals[k] for k in ks])
            if sp["prefix"]:
                db.execute(f"UPDATE {t} SET code=? WHERE id=?", (f"{sp['prefix']}{cur.lastrowid:04d}", cur.lastrowid))
            db.commit()
            core.audit("إضافة", t, core.summ(vals), "الهاتف")
            made = core.sync_parties(db, vals, "الهاتف") if t == "trips" else []
            core.push_undo("add", t, cur.lastrowid, None, core.summ(vals), made)
        else:
            db.execute(f"UPDATE {t} SET {','.join(k + '=?' for k in vals)} WHERE id=?", [vals[k] for k in vals] + [rid])
            db.commit()
            core.audit("تعديل", t, core.summ(vals), "الهاتف")
            made = core.sync_parties(db, vals, "الهاتف") if t == "trips" else []
            core.push_undo("update", t, rid, dict(old), core.summ(vals), made)
        self.go((f"/tbl?t={t}&ok=1" if t not in ("clients", "drivers") else f"/{t}?ok=1"))

    # ---------- الحذف ----------
    def g_delete(self, q):
        t, rid = q.get("t", ""), q.get("id", "")
        if t not in SPECS or not rid.isdigit():
            return self.go("/")
        old = self.row(t, int(rid))
        if old is None:
            return self.go(f"/tbl?t={t}")
        why = lock_reason(t, old, None)
        self.html(core.wpage(
            f"<div class='box'><b>🗑 تأكيد الحذف</b><p>هل تريد حذف هذا السجل نهائياً؟</p>"
            f"<p><small>{esc(core.summ(dict(old))[:300])}</small></p>"
            f"<form method='post' action='/delete'><input type='hidden' name='t' value='{t}'>"
            f"<input type='hidden' name='id' value='{rid}'>{self.pw_box(bool(why), why)}"
            f"<button class='redb'>نعم، احذف</button></form>"
            f"<div class='acts'><a class='btn2' href='/edit?t={t}&id={rid}'>↩ لا، رجوع</a></div></div>"))

    def p_delete(self, d, multi):
        t, rid = d.get("t", ""), d.get("id", "")
        if t not in SPECS or not rid.isdigit():
            return self.go("/")
        old = self.row(t, int(rid))
        if old is None:
            return self.go(f"/tbl?t={t}")
        why = lock_reason(t, old, None)
        if why and not pw_ok(d.get("unlock_pw", "")):
            return self.go(f"/delete?t={t}&id={rid}")
        core.db.execute(f"DELETE FROM {t} WHERE id=?", (int(rid),))
        core.db.commit()
        core.audit("حذف", t, core.summ(dict(old)), "الهاتف")
        core.push_undo("delete", t, int(rid), dict(old), core.summ(dict(old)))
        self.go((f"/tbl?t={t}&ok=1" if t not in ("clients", "drivers") else f"/{t}?ok=1"))

    # ---------- التراجع ----------
    def g_undo(self, q):
        if not core.UNDO:
            return self.html(core.wpage("<div class='box'><b>↩ تراجع</b><p>لا يوجد أمر للتراجع عنه.</p></div>"))
        op = core.UNDO[-1]
        act = {"add": "إضافة", "update": "تعديل", "delete": "حذف"}[op["action"]]
        tname = core.TABLE_AR.get(op["table"], op["table"])
        cur = self.row(op["table"], op["id"])
        need = op["table"] == "trips" and cur is not None and cur["status"] == core.CLOSED and op["action"] != "delete"
        err = f"<div class='err'>{esc(q['err'])}</div>" if q.get("err") else ""
        self.html(core.wpage(
            f"<div class='box'><b>↩ التراجع عن آخر أمر</b>{err}<p>{act} في «{esc(tname)}»</p>"
            f"<p><small>{esc(op['desc'][:200])}</small></p><form method='post' action='/undo'>"
            f"{self.pw_box(need, 'الرحلة مغلقة')}<button>نعم، تراجع</button></form>"
            f"<small>يمكن تكراره للرجوع خطوة بعد خطوة (يُحفظ آخر 100 أمر ما دام التطبيق مفتوحاً).</small></div>"))

    def p_undo(self, d, multi):
        if not core.UNDO:
            return self.go("/undo")
        op, db = core.UNDO[-1], core.db
        cur = self.row(op["table"], op["id"])
        if op["action"] != "delete" and cur is None:
            core.UNDO.pop()
            return self.go("/undo?err=" + q_("تعذر التراجع: السجل لم يعد موجوداً"))
        if op["table"] == "trips" and cur is not None and cur["status"] == core.CLOSED and op["action"] != "delete" \
                and not pw_ok(d.get("unlock_pw", "")):
            return self.go("/undo?err=" + q_("كلمة المرور مطلوبة أو غير صحيحة"))
        if op["action"] == "add":
            db.execute(f"DELETE FROM {op['table']} WHERE id=?", (op["id"],))
        elif op["action"] == "update":
            ks = [k for k in op["old"] if k != "id"]
            db.execute(f"UPDATE {op['table']} SET {','.join(k + '=?' for k in ks)} WHERE id=?",
                       [op["old"][k] for k in ks] + [op["id"]])
        else:
            ks = list(op["old"])
            db.execute(f"INSERT INTO {op['table']} ({','.join(ks)}) VALUES ({','.join('?' * len(ks))})",
                       [op["old"][k] for k in ks])
        for table, pid in op["made"]:
            r = db.execute(f"SELECT name FROM {table} WHERE id=?", (pid,)).fetchone()
            if r:
                fld = {"clients": "client"}.get(table, "driver")
                if not db.execute(f"SELECT 1 FROM trips WHERE TRIM({fld})=? LIMIT 1", (r[0],)).fetchone():
                    db.execute(f"DELETE FROM {table} WHERE id=?", (pid,))
        db.commit()
        core.UNDO.pop()
        core.audit("تراجع", op["table"], op["desc"][:200], "الهاتف")
        self.go("/undo" if core.UNDO else "/?ok=1")

    # ---------- تصفية الحساب ----------
    def settle_ctx(self, party, name, d):
        """يتحقق من التاريخ ويحسب الرصيد؛ يرجع (خطأ، due، paid، bal)."""
        last = core.last_settle_date(party, name)
        try:
            datetime.date.fromisoformat(d)
            assert len(d) == 10
        except (ValueError, AssertionError):
            return "اكتب التاريخ بصيغة YYYY-MM-DD مثل 2026-11-30", 0, 0, 0
        if d > today():
            return "لا يمكن التصفية بتاريخ مستقبلي", 0, 0, 0
        if last and d < last:
            return f"توجد تصفية أحدث بتاريخ {last}، اختر تاريخاً بعده أو مثله", 0, 0, 0
        due, paid, bal = core.balance_at(party, name, d)
        return "", due, paid, bal

    def g_settle(self, q):
        party, name = q.get("party", ""), q.get("name", "")
        if party not in core.KIND_AR or not name:
            return self.go("/")
        d = q.get("d") or today()
        last = core.last_settle_date(party, name)
        who = core.KIND_AR[party]
        err, due, paid, bal = self.settle_ctx(party, name, d)
        top = (f"<b>⚖️ تصفية حساب {who}: {esc(name)}</b>" + (f"<p><small>آخر تصفية بتاريخ {last}</small></p>" if last else "") +
               f"<form method='get' action='/settle'><input type='hidden' name='party' value='{party}'>"
               f"<input type='hidden' name='name' value='{esc(name)}'><label>تاريخ التصفية (كل ما سُجّل حتى هذا التاريخ يصبح «تمت التصفية»)</label>"
               f"<input type='date' name='d' value='{esc(d)}'><button class='gray'>عرض الرصيد</button></form>")
        if err:
            return self.html(core.wpage(f"<div class='box'>{top}<div class='err'>⚠ {esc(err)}</div></div>"))
        head, ask = core.settle_prompt(party, d, due, paid, bal)
        form = (f"<form method='post' action='/settle'><input type='hidden' name='step' value='preview'>"
                f"<input type='hidden' name='party' value='{party}'><input type='hidden' name='name' value='{esc(name)}'>"
                f"<input type='hidden' name='d' value='{esc(d)}'><label>المبلغ</label>"
                f"<input type='number' step='any' inputmode='decimal' name='amt' value='{abs(bal):.2f}'>"
                "<button>متابعة</button></form>")
        self.html(core.wpage(f"<div class='box'>{top}<p class='sumtxt'>{esc(head + ask).replace(chr(10), '<br>')}</p>{form}</div>"))

    def p_settle(self, d, multi):
        party, name, dd = d.get("party", ""), d.get("name", ""), d.get("d", "")
        if party not in core.KIND_AR or not name:
            return self.go("/")
        back = f"/settle?party={party}&name={q_(name)}&d={q_(dd)}"
        err, due, paid, bal = self.settle_ctx(party, name, dd)
        try:
            amt = num_or(d.get("amt"))
            if amt < 0:
                err = err or "لا يمكن أن يكون المبلغ سالباً"
        except ValueError:
            err = err or "القيمة المدخلة ليست رقماً"
        if err:
            return self.go(back + "&err=" + q_(err))
        who = core.KIND_AR[party]
        paid_now = -amt if bal < -0.005 else amt
        rem = bal - paid_now
        if d.get("step") != "do":
            hid = "".join(f"<input type='hidden' name='{k}' value='{esc(v)}'>" for k, v in
                          (("step", "do"), ("party", party), ("name", name), ("d", dd), ("amt", f"{amt}")))
            return self.html(core.wpage(
                f"<div class='box'><b>تأكيد تصفية الحساب</b><p class='sumtxt'>تصفية حساب {who}: {esc(name)} بتاريخ {dd}<br>"
                f"الرصيد قبل التصفية ({core.bal_dir(party, bal)}): {money(abs(bal))}<br>"
                f"{core.settle_labels(party)[3]}: {money(amt)}<br>{esc(core.remain_text(party, rem))}</p>"
                f"<form method='post' action='/settle'>{hid}<button class='okb'>✔ اعتماد التصفية</button></form>"
                f"<div class='acts'><a class='btn2' href='{back}'>↩ تعديل المبلغ</a></div></div>"))
        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = core.db.execute("INSERT INTO settlements (kind, name, settle_date, due, paid, balance, paid_now, remaining, created)"
                              " VALUES (?,?,?,?,?,?,?,?,?)", (party, name, dd, due, paid, bal, paid_now, rem, now))
        core.db.commit()
        core.audit("تصفية حساب", "settlements", f"{who}={name}، تاريخ={dd}، رصيد={money(bal)}، مسوّى={money(paid_now)}، "
                   f"متبقي={money(rem)}", "الهاتف")
        self.go(f"/settlement?id={cur.lastrowid}")

    def g_settlement(self, q):
        r = core.db.execute("SELECT * FROM settlements WHERE id=?", (q.get("id", "0"),)).fetchone()
        if not r:
            return self.go("/")
        r = dict(r)
        page = core.settlement_page(r, auto_print=False)
        bar = (f"<div class='mbar'><a href='/settlements?party={r['kind']}'>⬅ سجل التصفيات</a>"
               f"<a href='/doc?kind=settlement&id={r['id']}'>📄 حفظ كـ PDF (يفتح في Chrome)</a></div>")
        self.html(self.inject(page, bar))

    def g_settlements(self, q):
        party = q.get("party", "")
        where, args = ("WHERE kind=?", (party,)) if party in core.KIND_AR else ("", ())
        rows = ""
        for r in core.db.execute(f"SELECT * FROM settlements {where} ORDER BY settle_date DESC, id DESC LIMIT 300", args):
            rows += (f"<tr><td>{esc(r['settle_date'])}</td><td>{esc(core.KIND_AR.get(r['kind'], ''))}: {esc(r['name'])}</td>"
                     f"<td>{money(r['balance'])}</td><td>{money(r['paid_now'])}</td>"
                     f"<td><a href='/settlement?id={r['id']}'>محضر</a></td></tr>")
        self.html(core.wpage("<div class='box'><b>⚖️ سجل التصفيات</b><table class='lst' style='width:100%'><tr><th>التاريخ</th>"
                             f"<th>الطرف</th><th>الرصيد</th><th>المسدد</th><th></th></tr>{rows}</table></div>"))

    # ---------- الشهادات والفواتير ----------
    def g_certs(self, q):
        text = q.get("q", "").strip().lower()
        summ = core.cert_summaries()
        rows = ""
        for c in sorted(core.all_certs(), reverse=True):
            s = summ.get(c, {"n": 0, "clients": [], "total": 0.0, "missing": 0})
            if text and text not in c.lower() and not any(text in x.lower() for x in s["clients"]):
                continue
            warn = f" <small class='neg'>({s['missing']} بلا سعر)</small>" if s["missing"] else ""
            rows += (f"<a class='item' href='/cert?c={q_(c)}'><b>{esc(c)}</b><br><small>{s['n']} رحلة · "
                     f"{esc('، '.join(s['clients']))} · إجمالي <b>{money(s['total'])}</b>{warn}</small></a>")
        self.html(core.wpage(
            "<div class='box'><b>📑 الشهادات</b> <a class='btn' href='/edit?t=fees'>➕ مصاريف شهادة</a>"
            f"<form method='get' action='/certs' class='flt'><input name='q' value='{esc(q.get('q', ''))}' placeholder='🔍 رقم الشهادة أو المكتب'>"
            f"<button>بحث</button></form>{rows or '<p>لا توجد شهادات</p>'}</div>"))

    def g_cert(self, q):
        cert = q.get("c", "").strip()
        d = core.cert_data(cert)
        if not d["trips"] and not d["items"]:
            return self.go("/certs")
        trs = "".join(f"<tr><td>{esc(t['trip_date'])}</td><td>{esc(t['container'])}</td><td>{esc(t['size'])}</td>"
                      f"<td>{esc(t['route'])}</td><td>{money(fr) if ok else '—'}</td></tr>" for t, fr, ok in d["trips"])
        its = "".join(f"<tr><td>{esc(l)}</td><td>{money(a)}</td></tr>" for l, a in d["items"])
        fee_row = core.db.execute("SELECT id FROM fees WHERE TRIM(cert)=? ORDER BY id LIMIT 1", (cert,)).fetchone()
        fee_link = (f"/edit?t=fees&id={fee_row[0]}" if fee_row else f"/edit?t=fees&cert={q_(cert)}")
        warn = (f"<div class='err'>⚠ {d['missing']} رحلة بدون سعر نولون (أضفه في الأسعار)</div>" if d["missing"] else "")
        self.html(core.wpage(
            f"<div class='box'><b>📑 شهادة {esc(cert)}</b>{warn}<p><small>{esc('، '.join(d['clients']))} · "
            f"{esc('، '.join(d['importers']))}</small></p><table class='lst' style='width:100%'><tr><th>التاريخ</th><th>الحاوية</th>"
            f"<th>المقاس</th><th>الوجهة</th><th>النولون</th></tr>{trs}</table>"
            + (f"<b>مصاريف الشهادة</b><table class='lst' style='width:100%'>{its}</table>" if its else "") +
            f"<p class='sumtxt'>النولون {money(d['freight'])} + المصاريف {money(d['fees'])} = <b>{money(d['total'])}</b> ج.م</p>"
            f"<div class='acts'><a class='btn' href='/certinv?c={q_(cert)}'>🧾 فاتورة الشهادة (PDF)</a>"
            f"<a class='btn2' href='{fee_link}'>✏️ مصاريف الشهادة</a><a class='btn2' href='/certs'>↩ رجوع</a></div></div>"))

    def g_certinv(self, q):
        cert = q.get("c", "").strip()
        d = core.cert_data(cert)
        if not d["trips"] and not d["items"]:
            return self.go("/certs")
        n = int(core.get_setting("inv_no", "0")) + 1
        core.set_setting("inv_no", str(n))
        self.share_html(core.cert_invoice_page(d, n, True))
        self.go("/cert?c=" + q_(cert))

    def g_invoice(self, q):
        name = q.get("name", "")
        a, b = q.get("d1", ""), q.get("d2", "")
        if not (core._okdate(a) and core._okdate(b)):
            return self.go("/clients")
        d1, d2 = core.resolve_period("client", name, a, b)
        if not core.party_rows("client", name, d1, d2):
            return self.go("/statement?" + urllib.parse.urlencode(
                {"party": "client", "name": name, "d1": a, "d2": b, "err": "لا توجد رحلات في الفترة المحددة"}))
        self.share_html(core.report_page("invoice", name, d1, d2, party="client", auto_print=True))
        self.go("/statement?" + urllib.parse.urlencode({"party": "client", "name": name, "d1": a, "d2": b}))

    def g_tripinv(self, q):
        r = self.row("trips", q.get("id", "0"))
        if r is None or not r["client"]:
            return self.go("/tbl?t=trips&err=" + q_("هذه الرحلة بدون مكتب نقل"))
        t = dict(r)
        mine = next((x for x in core.client_calcs(t["client"]) if x[0]["id"] == t["id"]), (t, core.trip_calc(t)))
        self.share_html(core.report_page("invoice", t["client"], trips=[mine], auto_print=True))
        self.go(f"/edit?t=trips&id={t['id']}")

    # ---------- كشوف جميع السائقين ----------
    def g_batch(self, q):
        a, b, hide = q.get("d1", ""), q.get("d2", ""), q.get("hide", "1") == "1"
        if not (core._okdate(a) and core._okdate(b)):
            a = b = ""
        rows = ""
        n = 0
        for r in core.db.execute("SELECT * FROM drivers ORDER BY name").fetchall():
            r = dict(r)
            name = (r["name"] or "").strip()
            if not name:
                continue
            D = core.driver_statement_data(name, a, b)
            idle = not D["rows"] and not D["sets"] and abs(D["opening"]) < 0.005 and abs(D["close"]) < 0.005
            if hide and idle:
                continue
            n += 1
            rows += (f"<tr><td><input type='checkbox' name='ids' value='{r['id']}' checked></td><td>{esc(name)}<br>"
                     f"<small>{esc(r['car_no'])}</small></td><td>{len(D['rows'])}</td>"
                     f"<td class='{'neg' if D['close'] < -0.005 else ''}'>{money(D['close'])}</td>"
                     f"<td><a href='/waq?name={q_(name)}&d1={q_(a)}&d2={q_(b)}'>💬</a></td></tr>")
        self.html(core.wpage(
            "<div class='box'><b>🖨 كشوف حساب السائقين دفعة واحدة</b>"
            f"<form method='get' action='/batch' class='flt'><input name='d1' value='{esc(a)}' placeholder='من (2026-11)'>"
            f"<input name='d2' value='{esc(b)}' placeholder='إلى'><select name='hide'><option value='1'"
            f"{' selected' if hide else ''}>إخفاء من لا حركة له</option><option value='0'{'' if hide else ' selected'}>إظهار الكل</option>"
            "</select><button class='gray'>تحديث</button></form><p><small>الفترة فارغة = لكل سائق من آخر تصفية له حتى اليوم.</small></p>"
            f"<form method='post' action='/batch'><input type='hidden' name='d1' value='{esc(a)}'>"
            f"<input type='hidden' name='d2' value='{esc(b)}'><table class='lst' style='width:100%'><tr><th></th><th>السائق</th>"
            f"<th>رحلات</th><th>الرصيد</th><th>واتساب</th></tr>{rows}</table>"
            f"<button>🖨 كشوف المحددين (PDF) — {n}</button></form></div>"))

    def p_batch(self, d, multi):
        ids = [i for i in multi.get("ids", []) if i.isdigit()]
        a, b = d.get("d1", ""), d.get("d2", "")
        if not ids:
            return self.go("/batch")
        logo, sign = core.logo_html(), core.signature_html()
        sheets = ""
        for i in ids:
            r = self.row("drivers", int(i))
            if r is not None:
                sheets += core.driver_sheet(core.driver_statement_data(r["name"], a, b), False, logo, sign)
        bar = ("<div class='bar topbar'><button class='btn' onclick='window.print()'>🖨 طباعة / حفظ PDF (A4)"
               f" — {len(ids)} كشف في ملف واحد</button></div>")
        self.share_html(core.doc_page("كشوف حسابات السائقين", bar + sheets, True))
        self.go("/batch?" + urllib.parse.urlencode({"d1": a, "d2": b}))

    def g_waq(self, q):
        r = core.db.execute("SELECT * FROM drivers WHERE name=?", (q.get("name", ""),)).fetchone()
        n = core.wa_number(r["phone"]) if r else ""
        if r and 8 <= len(n) <= 15:
            self.ext("https://wa.me/" + n + "?text=" + urllib.parse.quote(core.driver_message_text(dict(r))))
        self.go("/batch?" + urllib.parse.urlencode({"d1": q.get("d1", ""), "d2": q.get("d2", "")}))

    # ---------- سجل النشاط وكلمة المرور والشعار ----------
    def g_audit(self, q):
        rows = "".join(f"<tr><td>{esc(r['ts'])}</td><td>{esc(r['source'])}</td><td>{esc(r['action'])}</td><td>{esc(r['tbl'])}</td>"
                       f"<td><small>{esc(r['detail'])}</small></td></tr>"
                       for r in core.db.execute("SELECT * FROM audit ORDER BY id DESC LIMIT 200"))
        self.html(core.wpage("<div class='box'><b>📜 سجل النشاط (آخر 200 عملية)</b><div style='overflow-x:auto'>"
                             "<table class='lst'><tr><th>الوقت</th><th>المصدر</th><th>العملية</th><th>الجدول</th><th>التفاصيل</th></tr>"
                             f"{rows}</table></div></div>"))

    def g_pw(self, q):
        e = f"<div class='err'>⚠ {esc(q['err'])}</div>" if q.get("err") else ""
        ok = "<div class='ok'>✅ تم تغيير كلمة المرور</div>" if "ok" in q else ""
        self.html(core.wpage(f"<div class='box'><b>🔑 تغيير كلمة المرور</b>{e}{ok}<form method='post' action='/pw'>"
                             "<label>كلمة المرور الحالية</label><input type='password' name='old'>"
                             "<label>كلمة المرور الجديدة (4 أحرف على الأقل)</label><input type='password' name='p1'>"
                             "<label>أعد كتابتها</label><input type='password' name='p2'><button>حفظ</button></form></div>"))

    def p_pw(self, d, multi):
        if not pw_ok(d.get("old", "")):
            return self.go("/pw?err=" + q_("كلمة المرور الحالية غير صحيحة"))
        if len(d.get("p1", "")) < 4 or d.get("p1") != d.get("p2"):
            return self.go("/pw?err=" + q_("كلمتا المرور غير متطابقتين أو أقل من 4 أحرف"))
        salt = secrets.token_hex(16)
        core.set_setting("pw_salt", salt)
        core.set_setting("pw_hash", core.hash_pw(d["p1"], salt))
        core.audit("تغيير كلمة المرور", "settings", "", "الهاتف")
        self.go("/pw?ok=1")

    def save_logo(self, body):
        magic = {b"\x89PNG": ".png", b"\xff\xd8\xff": ".jpg", b"GIF8": ".gif"}
        ext = next((e for m, e in magic.items() if body.startswith(m)), ".webp" if body[8:12] == b"WEBP" else "")
        if not ext:
            return "❌ الصورة غير مدعومة (PNG / JPG / GIF / WEBP)"
        for old in glob.glob(os.path.join(core.APP_DIR, "logo.*")):
            os.remove(old)
        with open(os.path.join(core.APP_DIR, "logo" + ext), "wb") as f:
            f.write(body)
        return "✅ تم حفظ الشعار وسيظهر في الكشوف والفواتير"

    def g_doc(self, q):
        if q.get("kind") == "settlement":
            r = core.db.execute("SELECT * FROM settlements WHERE id=?", (q.get("id", "0"),)).fetchone()
            if r:
                self.share_html(core.settlement_page(dict(r), True))
                return self.go(f"/settlement?id={r['id']}")
        self.go("/")

    def g_prices(self, q):
        self.html(core.wpage(
            "<div class='box'><b>💵 الأسعار والمصاريف</b>"
            "<a class='item' href='/tbl?t=client_tariff'><b>💵 أسعار مكاتب النقل</b><br><small>سعر النولون لكل مكتب / خط / مقاس</small></a>"
            "<a class='item' href='/tbl?t=fleet_tariff'><b>🚚 أسعار السيارات</b><br><small>أجرة السائق والعهدة لكل خط / مقاس</small></a>"
            "<a class='item' href='/tbl?t=fees'><b>🧾 مصاريف الشهادات</b><br><small>كارتات، شرائح، موازين ...</small></a></div>"))
