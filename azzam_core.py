# -*- coding: utf-8 -*-
"""
نظام مكتب عزام للتخليص الجمركي
تشغيل:  python azzam_system.py (أو بالنقر المزدوج)     (لا يحتاج أي مكتبات خارجية - Python + tkinter فقط)
لتشغيله بدون الشاشة السوداء على ويندوز: pythonw azzam_system.py
البيانات تُحفظ تلقائياً في ملف office.db بجوار هذا الملف (انسخه للنسخ الاحتياطي).
"""
import sqlite3, csv, os, sys, datetime, traceback, hashlib, hmac, secrets, html, re, pathlib
import webbrowser, urllib.parse, base64, mimetypes, shutil, glob
import http.server, http.cookies, json, socket, threading, time, tempfile, subprocess
try:
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog, simpledialog
except ImportError:
    print("tkinter غير مثبت مع بايثون. أعد تثبيت بايثون واختر Modify ثم tcl/tk and IDLE.")
    print("Python was installed without tkinter. Re-run the installer > Modify > tick 'tcl/tk and IDLE'.")
    if sys.stdin is None:                       # تشغيل بلا شاشة سوداء (pythonw)
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, "tkinter غير مثبت مع بايثون. أعد تثبيت بايثون واختر Modify ثم tcl/tk and IDLE.",
                                             "خطأ", 0x10)
        except Exception:
            pass
    else:
        input("Press Enter to close...")
    sys.exit(1)

APP_TITLE = "مكتب عزام للتخليص الجمركي"
DB_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "office.db")
COUNTRY_CODE = "20"                                   # مفتاح الدولة لواتساب (مصر = 20)
SIZES = ["20", "40"]                                  # المقاسات (يمكن الكتابة بغيرها)
STATUSES = ["قيد التنفيذ", "تم التسليم", "مغلقة"]      # حالات الرحلة - عدّلها كما تشاء
CLOSED = "مغلقة"                                       # الحالة التي تُقفل بها الرحلة (لا تُعدَّل ولا تُحذف إلا بكلمة المرور)
ACCOUNTANT = "أيمن يونس"                               # اسم المحاسب الذي يظهر في توقيع كل المطبوعات
ALLOPS = "كل العمليات"
DONE_TRIP = ("تم التسليم", CLOSED)                       # حالات الرحلة المنتهية
KIND_AR = {"client": "مكتب النقل", "driver": "السائق"}


def lam(w):
    """ل + الاسم: لمكتب النقل / للسائق."""
    return "لل" + w[2:] if w.startswith("ال") else "ل" + w
FEES = [("cartat", "كارتات"), ("sharayeh", "شرائح"), ("mawazin", "موازين"),
        ("estmara", "استمارة"), ("efraj", "إفراج"), ("xray_car", "X-Ray سيارة"),
        ("xray_inv", "فاتورة X-Ray"), ("bayata", "بياتة سيارة"), ("mofrqat", "مفرقعات"),
        ("takhsis", "تخصيص"), ("ta3tiq", "تعتيق"), ("molhaq", "ملحق أرضية"),
        ("other", "مصاريف أخرى")]
FEE_SUM = "+".join(f"COALESCE({k},0)" for k, _ in FEES)
db = None


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def fmt(v):
    return f"{v:,.2f}" if isinstance(v, float) else str(v if v is not None else "")


def col(table, key):
    rows = db.execute(f"SELECT DISTINCT {key} FROM {table} WHERE {key}<>'' ORDER BY {key}")
    return [r[0] for r in rows]


def routes():
    return sorted(set(col("client_tariff", "route")) | set(col("fleet_tariff", "route")))


# ---------------- الحسابات (تعادل معادلات الإكسل) ----------------
def trip_calc(t):
    c = db.execute("SELECT price FROM client_tariff WHERE client=? AND route=? AND size=? LIMIT 1",
                   (t["client"], t["route"], t["size"])).fetchone() if t["client"] else None
    f = db.execute(f"SELECT {FEE_SUM} FROM fees WHERE cert=? ORDER BY id LIMIT 1",
                   (t["cert"],)).fetchone() if t["cert"] else None
    w = db.execute("SELECT wage, custody FROM fleet_tariff WHERE route=? AND size=? LIMIT 1",
                   (t["route"], t["size"])).fetchone() if t["route"] else None
    freight, fees = (c[0] if c else 0.0), (f[0] if f else 0.0)
    wage, custody = (w[0] if w else 0.0), (w[1] if w else 0.0)
    ded = custody + num(t["advances"])
    exp = num(t["trip_expenses"]) if "trip_expenses" in t.keys() else 0.0     # مصاريف الرحلة تُضاف للسائق
    return {"freight": freight, "fees": fees, "total": freight + fees, "wage": wage, "expenses": exp,
            "gross": wage + exp, "custody": custody, "ded": ded, "net": wage + exp - ded}


def client_calcs(name):
    """رحلات العميل مع حساباتها؛ مصاريف كل شهادة تُحتسب مرة واحدة فقط (على أول رحلة بها)."""
    out, seen = [], set()
    for t in db.execute("SELECT * FROM trips WHERE client=? ORDER BY trip_date, id", (name,)):
        t = dict(t)
        c, cert = trip_calc(t), (t["cert"] or "").strip()
        if cert and cert in seen:
            c = dict(c, fees=0.0, total=c["freight"], dup=True)
        elif cert:
            seen.add(cert)
        out.append((t, c))
    return out


PARTY = {"client": {"field": "client", "pay": "payments", "calcs": client_calcs}}


def trip_view(t):
    """حساب الرحلة كما في الفواتير: مصاريف الشهادة على أول رحلة بها فقط (لنفس العميل)."""
    c = trip_calc(t)
    cert = (t["cert"] or "").strip()
    if cert and t["client"]:
        first = db.execute("SELECT id FROM trips WHERE client=? AND TRIM(cert)=? ORDER BY trip_date, id LIMIT 1",
                           (t["client"], cert)).fetchone()
        if first and first[0] != t["id"]:
            c = dict(c, fees=0.0, total=c["freight"], dup=True)
    return c


# ---------------- تصفية الحسابات (مكتب نقل / سائق) ----------------
def last_settle_date(kind, name):
    r = db.execute("SELECT MAX(settle_date) FROM settlements WHERE kind=? AND name=?", (kind, name)).fetchone()
    return (r[0] or "") if r else ""


def settle_sum(kind, name, upto=None, before=None):
    """مجموع المبالغ التي سُدّدت عند التصفيات."""
    q, a = "SELECT SUM(paid_now) FROM settlements WHERE kind=? AND name=?", [kind, name]
    if upto:
        q += " AND settle_date<=?"
        a.append(upto)
    if before:
        q += " AND settle_date<?"
        a.append(before)
    return db.execute(q, a).fetchone()[0] or 0.0


def _d(t):
    return str(t["trip_date"] or "")


def client_old_balances(name):
    """يرجع (حساب قديم للنقل، حساب قديم للمستخلص، الصافي = للنقل - للمستخلص)."""
    r = db.execute("SELECT COALESCE(old_transport,0), COALESCE(old_broker,0) FROM clients WHERE name=? LIMIT 1",
                   (name,)).fetchone()
    if not r:
        return 0.0, 0.0, 0.0
    ot, ob = num(r[0]), num(r[1])
    return ot, ob, ot - ob


def balance_at(kind, name, upto):
    """(إجمالي المستحق، إجمالي المسدد، الرصيد) لكل ما سُجّل حتى تاريخ upto شامل.
    مكتب النقل والسائق: الرصيد الموجب = مستحق لهما."""
    if kind in PARTY:
        P = PARTY[kind]
        _ot, _ob, old_net = client_old_balances(name) if kind == "client" else (0.0, 0.0, 0.0)
        due = sum(c["total"] for t, c in P["calcs"](name) if _d(t) <= upto) + old_net
        paid = db.execute(f"SELECT SUM(amount) FROM {P['pay']} WHERE {P['field']}=? AND pay_date<=?",
                          (name, upto)).fetchone()[0] or 0.0
    else:
        due = paid = 0.0
        for t in db.execute("SELECT * FROM trips WHERE driver=?", (name,)):
            if _d(t) <= upto:
                c = trip_calc(t)
                due += c["wage"] + c["expenses"]
                paid += c["ded"]
    paid += settle_sum(kind, name, upto)
    return due, paid, due - paid


def driver_stats(r):
    """حساب السائق للفترة الحالية (بعد آخر تصفية) + الرصيد المرحّل منها."""
    name = r["name"]
    sd = last_settle_date("driver", name)
    calcs = [(t, trip_calc(t)) for t in db.execute("SELECT * FROM trips WHERE driver=?", (name,)).fetchall()]
    act = [c for t, c in calcs if not sd or _d(t) > sd]
    wages, exp = sum(c["wage"] for c in act), sum(c["expenses"] for c in act)
    ded = sum(c["ded"] for c in act)
    opening = (sum(c["wage"] + c["expenses"] - c["ded"] for t, c in calcs if _d(t) <= sd)
               - settle_sum("driver", name, sd)) if sd else 0.0
    return {"n": len(act), "wages": wages, "expenses": exp, "ded": ded, "opening": opening,
            "net": opening + wages + exp - ded, "sd": sd}


def party_stats(party, r):
    """حساب مكتب النقل للفترة الحالية (بعد آخر تصفية) + الرصيد المرحّل والحساب القديم."""
    P, name = PARTY[party], r["name"]
    sd = last_settle_date(party, name)
    calcs = P["calcs"](name)
    act = [c for t, c in calcs if not sd or _d(t) > sd]
    fr, fe = sum(c["freight"] for c in act), sum(c["fees"] for c in act)
    ot, ob, old_net = client_old_balances(name) if party == "client" else (0.0, 0.0, 0.0)
    sel = f"SELECT SUM(amount) FROM {P['pay']} WHERE {P['field']}=?"
    if sd:
        paid = db.execute(sel + " AND pay_date>?", (name, sd)).fetchone()[0] or 0.0
        opening = (sum(c["total"] for t, c in calcs if _d(t) <= sd) + old_net
                   - (db.execute(sel + " AND pay_date<=?", (name, sd)).fetchone()[0] or 0.0)
                   - settle_sum(party, name, sd))
    else:
        paid = db.execute(sel, (name,)).fetchone()[0] or 0.0
        opening = 0.0
    eff_opening = opening if sd else old_net
    return {"fr": fr, "fe": fe, "due": fr + fe, "paid": paid, "opening": opening,
            "old_transport": ot, "old_broker": ob, "old_net": old_net,
            "bal": eff_opening + fr + fe - paid, "sd": sd, "n": len(act)}


def client_stats(r):
    return party_stats("client", r)


def settled_parts(table, r):
    """الأطراف التي تمت تصفية حسابها بتاريخ يغطي هذا السجل: [(الطرف، تاريخ التصفية)]."""
    out, keys = [], r.keys()
    if table == "trips":
        d = str(r["trip_date"] or "")
        pairs = (("client", "client", "مكتب النقل"), ("driver", "driver", "السائق"))
    else:
        d = str(r["pay_date"] or "")
        pairs = (("client", "client", "مكتب النقل"),)
    for kind, key, ar in pairs:
        name = str(r[key] or "").strip() if key in keys else ""
        sd = last_settle_date(kind, name) if name else ""
        if sd and d <= sd:
            out.append((ar, sd))
    return out


def settled_label(r, table):
    parts = settled_parts(table, r)
    if not parts:
        return ""
    return "تمت التصفية" + (f" ({' + '.join(a for a, _ in parts)})" if table == "trips" else "")


def settled_msg(table, r):
    return "، ".join(f"تمت تصفية حساب {a} بتاريخ {d}" for a, d in settled_parts(table, r))


# ---------------- نسخ أي نص داخل البرنامج ----------------
def _toast(w, msg):
    """رسالة صغيرة تظهر لحظة عند النسخ."""
    top = w.winfo_toplevel()
    lb = tk.Label(top, text=msg, bg="#333333", fg="white", font=("Tahoma", 10), padx=12, pady=4)
    lb.place(relx=0.5, rely=0.96, anchor="s")
    top.after(1300, lb.destroy)


def _to_clip(w, text, msg="تم النسخ ✓"):
    top = w.winfo_toplevel()
    top.clipboard_clear()
    top.clipboard_append(text)
    top.update_idletasks()
    _toast(w, msg)


def _tree_cols(tree):
    return list(tree["columns"])


def _tree_heading(tree, c):
    return tree.heading(c, "text")


def _tree_row_text(tree, iid):
    return "\t".join(str(v) for v in tree.item(iid, "values"))


def _tree_all_text(tree):
    lines = ["\t".join(_tree_heading(tree, c) for c in _tree_cols(tree))]
    lines += [_tree_row_text(tree, i) for i in tree.get_children()]
    return "\n".join(lines)


def _tree_click_col(tree, x):
    """اسم العمود الذي تحت المؤشر (يراعي ترتيب العرض المعكوس)."""
    cid = tree.identify_column(x)                     # مثل '#3' بترتيب العرض
    disp = tree["displaycolumns"]
    if isinstance(disp, str):
        disp = (disp,)
    disp = list(disp)
    if not disp or disp == ["#all"]:
        disp = _tree_cols(tree)
    try:
        return disp[int(cid.replace("#", "")) - 1]
    except (ValueError, IndexError):
        return None


def _tree_menu(e):
    tree = e.widget
    iid = tree.identify_row(e.y)
    c = _tree_click_col(tree, e.x)
    if iid:
        tree.selection_set(iid)
        tree.focus(iid)
    m = tk.Menu(tree, tearoff=0)
    if iid and c:
        cell = str(tree.set(iid, c))
        m.add_command(label="📋 نسخ الخلية", command=lambda: _to_clip(tree, cell))
    if iid:
        m.add_command(label="📋 نسخ الصف كاملاً", command=lambda: _to_clip(tree, _tree_row_text(tree, iid)))
    if c:
        col_txt = "\n".join(str(tree.set(i, c)) for i in tree.get_children())
        m.add_command(label="📋 نسخ العمود كاملاً", command=lambda: _to_clip(tree, col_txt))
    m.add_command(label="📋 نسخ الجدول كاملاً (مع العناوين)",
                  command=lambda: _to_clip(tree, _tree_all_text(tree), "تم نسخ الجدول ✓"))
    m.tk_popup(e.x_root, e.y_root)
    m.grab_release()
    return "break"


def _tree_ctrl_c(e):
    tree = e.widget
    sel = tree.selection()
    if sel:
        _to_clip(tree, "\n".join(_tree_row_text(tree, i) for i in sel))
    return "break"


def _tree_ctrl_a(e):
    tree = e.widget
    _to_clip(tree, _tree_all_text(tree), "تم نسخ الجدول كاملاً ✓")
    return "break"


def _is_secret(w):
    try:
        return bool(str(w.cget("show")))
    except tk.TclError:
        return False


def _entry_menu(e):
    w = e.widget
    try:
        if str(w.cget("state")) == "disabled":
            return
    except tk.TclError:
        pass
    w.focus_set()
    ro = False
    try:
        ro = str(w.cget("state")) in ("readonly", "disabled")
    except tk.TclError:
        pass
    m = tk.Menu(w, tearoff=0)
    if not _is_secret(w):
        if not ro:
            m.add_command(label="✂ قص", command=lambda: w.event_generate("<<Cut>>"))
        m.add_command(label="📋 نسخ", command=lambda: w.event_generate("<<Copy>>"))
    if not ro:
        m.add_command(label="📥 لصق", command=lambda: w.event_generate("<<Paste>>"))
    m.add_command(label="تحديد الكل", command=lambda: _select_all(w))
    m.tk_popup(e.x_root, e.y_root)
    m.grab_release()
    return "break"


def _select_all(w):
    if isinstance(w, tk.Text):
        w.tag_add("sel", "1.0", "end-1c")
        w.mark_set("insert", "end-1c")
    else:
        w.selection_range(0, "end")
        w.icursor("end")


def _entry_ctrl(e):
    """اختصارات Ctrl+C/V/X/A تعمل حتى مع لوحة المفاتيح العربية (ويندوز)."""
    if sys.platform != "win32":
        return
    w = e.widget
    latin = e.keysym.lower() in ("c", "v", "x", "a")
    if e.keycode == 65:                                # Ctrl+A: تحديد الكل
        _select_all(w)
        return "break"
    if latin:
        return                                         # الاختصار الافتراضي يعمل
    ev = {67: "<<Copy>>", 86: "<<Paste>>", 88: "<<Cut>>"}.get(e.keycode)
    if ev:
        if ev != "<<Paste>>" and _is_secret(w):
            return "break"
        w.event_generate(ev)
        return "break"


def _label_menu(e):
    w = e.widget
    try:
        txt = str(w.cget("text"))
    except tk.TclError:
        return
    if not txt.strip():
        return
    m = tk.Menu(w, tearoff=0)
    m.add_command(label="📋 نسخ النص", command=lambda: _to_clip(w, txt))
    m.tk_popup(e.x_root, e.y_root)
    m.grab_release()
    return "break"


def _label_dbl(e):
    txt = str(e.widget.cget("text"))
    if txt.strip():
        _to_clip(e.widget, txt)


def enable_copy(root):
    """يفعّل نسخ أي نص في كل نوافذ البرنامج:
    - الجداول: كليك يمين (خلية / صف / عمود / الجدول كله) أو Ctrl+C للصف المحدد، Ctrl+A لنسخ الجدول
    - الحقول: كليك يمين (قص / نسخ / لصق / تحديد الكل) + اختصارات تعمل بالعربي
    - النصوص والعناوين: كليك يمين أو دبل كليك لنسخ النص."""
    right = ["<Button-3>"] + (["<Button-2>"] if sys.platform == "darwin" else [])
    for b in right:
        root.bind_class("Treeview", b, _tree_menu)
        for cls in ("TEntry", "Entry", "TCombobox", "Text", "TSpinbox", "Spinbox"):
            root.bind_class(cls, b, _entry_menu)
        for cls in ("TLabel", "Label"):
            root.bind_class(cls, b, _label_menu)
    root.bind_class("Treeview", "<Control-KeyPress-c>", _tree_ctrl_c)
    root.bind_class("Treeview", "<Control-KeyPress-C>", _tree_ctrl_c)
    root.bind_class("Treeview", "<Control-KeyPress-a>", _tree_ctrl_a)
    root.bind_class("Treeview", "<Control-KeyPress-A>", _tree_ctrl_a)
    if sys.platform == "win32":                       # Ctrl+C بلوحة عربية
        root.bind_class("Treeview", "<Control-KeyPress>",
                        lambda e: _tree_ctrl_c(e) if e.keycode == 67 else None)
        for cls in ("TEntry", "Entry", "TCombobox", "Text", "TSpinbox", "Spinbox"):
            root.bind_class(cls, "<Control-KeyPress>", _entry_ctrl)
    for cls in ("TLabel", "Label"):
        root.bind_class(cls, "<Double-Button-1>", _label_dbl)


def sync_parties(conn, d, source="الجهاز الرئيسي", commit=True):
    """أي مكتب نقل أو سائق يُكتب في الرحلة يُضاف تلقائياً إلى حساباته
    إن لم يكن موجوداً (ويُنقل رقم هاتف السائق إن كان ناقصاً)."""
    made = []
    for table, key, prefix in (("clients", "client", "K-"), ("drivers", "driver", "D-")):
        name = str(d.get(key) or "").strip()
        if not name:
            continue
        phone = str(d.get("phone") or "").strip() if key == "driver" else ""
        r = conn.execute(f"SELECT id, phone FROM {table} WHERE TRIM(name)=? LIMIT 1", (name,)).fetchone()
        if r is None:
            cur = conn.execute(f"INSERT INTO {table} (name, phone) VALUES (?, ?)", (name, phone))
            conn.execute(f"UPDATE {table} SET code=? WHERE id=?", (f"{prefix}{cur.lastrowid:04d}", cur.lastrowid))
            audit("إضافة تلقائية", table, f"name={name}", source, conn)
            made.append((table, cur.lastrowid))
        elif phone and not str(r[1] or "").strip():
            conn.execute(f"UPDATE {table} SET phone=? WHERE id=?", (phone, r[0]))
    if commit:
        conn.commit()
    return made


def sync_all_parties():
    """مزامنة لمرة واحدة عند التشغيل: أي مكتب نقل/سائق موجود في الرحلات ولا يوجد في الحسابات."""
    for t in db.execute("SELECT DISTINCT client, driver, phone FROM trips").fetchall():
        sync_parties(db, dict(t), commit=False)
    db.commit()


# ---------------- قفل الرحلات المغلقة / شروط الإغلاق / التراجع ----------------
UNDO, TABS = [], []          # آخر العمليات (للتراجع) + كل التبويبات لتحديثها بعد التراجع


def ask_unlock(w, what, why="هذه الرحلة مغلقة"):
    """الرحلة المغلقة أو السجل الذي تمت تصفيته لا يُسمح بتعديله أو حذفه إلا بكلمة مرور البرنامج."""
    root = w.winfo_toplevel()
    ok = check_password(root, f"🔒 {why}، ولا يمكن {what} إلا بكلمة مرور البرنامج.\nأدخل كلمة المرور:")
    if ok is None:
        return False
    if not ok:
        messagebox.showerror("خطأ", "كلمة المرور غير صحيحة", parent=root)
        return False
    return True


def close_problems(t):
    """شروط إغلاق الرحلة: لها سعر نولون للعميل، ولشهادتها مصاريف مسجلة."""
    c = trip_calc(t)
    out = []
    if not c["freight"]:
        out.append("لا يوجد سعر نولون لمكتب النقل على هذا الخط والمقاس (أضفه في «أسعار مكاتب النقل»)")
    cert = str(t.get("cert") or "").strip()
    if not cert:
        out.append("لا توجد مصاريف: اكتب رقم الشهادة وسجّل مصاريفها في «مصاريف الشهادات»")
    elif not c["fees"]:
        out.append(f"لا توجد مصاريف مسجلة للشهادة {cert} في «مصاريف الشهادات»")
    return out


def push_undo(action, table, rid, old, desc, made=()):
    UNDO.append({"action": action, "table": table, "id": rid, "old": old, "desc": desc, "made": list(made)})
    del UNDO[:-100]


def undo_last(parent):
    """التراجع عن آخر إضافة أو تعديل أو حذف (يمكن تكراره للرجوع خطوة بعد خطوة)."""
    if not UNDO:
        return messagebox.showinfo("تراجع", "لا يوجد أمر للتراجع عنه", parent=parent)
    op = UNDO[-1]
    act = {"add": "إضافة", "update": "تعديل", "delete": "حذف"}[op["action"]]
    tname = TABLE_AR.get(op["table"], op["table"])
    if not messagebox.askyesno("تراجع عن آخر أمر",
                               f"هل تريد التراجع عن آخر أمر؟\n\n{act} في «{tname}»\n{op['desc'][:150]}",
                               parent=parent):
        return
    cur = db.execute(f"SELECT * FROM {op['table']} WHERE id=?", (op["id"],)).fetchone()
    if op["action"] != "delete" and cur is None:
        UNDO.pop()
        return messagebox.showinfo("تراجع", "تعذر التراجع: السجل لم يعد موجوداً", parent=parent)
    if op["table"] == "trips" and cur is not None and cur["status"] == CLOSED and \
            op["action"] != "delete" and not ask_unlock(parent, "التراجع عن أمر في رحلة مغلقة"):
        return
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
    for table, pid in op["made"]:                     # عميل/سائق أُضيف تلقائياً بسبب هذه الرحلة ولم يعد مستخدماً
        r = db.execute(f"SELECT name FROM {table} WHERE id=?", (pid,)).fetchone()
        if r:
            fld = {"clients": "client"}.get(table, "driver")
            if not db.execute(f"SELECT 1 FROM trips WHERE TRIM({fld})=? LIMIT 1", (r[0],)).fetchone():
                db.execute(f"DELETE FROM {table} WHERE id=?", (pid,))
    db.commit()
    audit("تراجع", op["table"], f"تراجع عن {act}: {op['desc']}")
    UNDO.pop()
    for t in TABS:
        t.refresh()
    if CERT.get("tab"):
        CERT["tab"].refresh()
    messagebox.showinfo("تراجع", f"تم التراجع عن ({act}) بنجاح", parent=parent)


# ---------------- تبويب عام (إضافة / تعديل / حذف / بحث / تصدير) ----------------
# ---------------- المظهر العام (واجهة أنظف وأسلس) ----------------
PAL = {"bg": "#f1f5f9", "surface": "#ffffff", "primary": "#1e3a5f", "primary_dk": "#152a45",
       "accent": "#2563eb", "accent_dk": "#1d4ed8", "ok": "#15803d", "danger": "#dc2626",
       "text": "#0f172a", "muted": "#64748b", "line": "#cbd5e1", "zebra": "#f6f9fc", "sel": "#dbeafe"}
FONT = ("Tahoma", 10)
FONT_B = ("Tahoma", 10, "bold")
FONT_H = ("Tahoma", 13, "bold")


def apply_theme(root):
    """ألوان وخطوط موحّدة لكل عناصر البرنامج (تعمل على أي إصدار tkinter بدون مكتبات إضافية)."""
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    P = PAL
    root.configure(bg=P["bg"])
    root.option_add("*Font", "Tahoma 10")
    root.option_add("*Toplevel.background", P["bg"])
    root.option_add("*TCombobox*Listbox.font", "Tahoma 10")
    root.option_add("*TCombobox*Listbox.selectBackground", P["accent"])
    root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
    st.configure(".", font=FONT, background=P["bg"], foreground=P["text"], fieldbackground=P["surface"],
                 bordercolor=P["line"], lightcolor=P["bg"], darkcolor=P["bg"], troughcolor="#e2e8f0",
                 focuscolor=P["bg"])

    def button(name, bg, fg, hover, press):
        st.configure(name, background=bg, foreground=fg, bordercolor=bg, lightcolor=bg, darkcolor=bg,
                     padding=(12, 6), relief="flat", borderwidth=1, font=FONT)
        st.map(name, background=[("pressed", press), ("active", hover), ("disabled", "#e2e8f0")],
               bordercolor=[("pressed", press), ("active", hover)],
               lightcolor=[("pressed", press), ("active", hover)],
               darkcolor=[("pressed", press), ("active", hover)],
               foreground=[("disabled", "#94a3b8")])
    button("TButton", "#e2e8f0", P["text"], "#d3dbe6", "#c3cddb")
    button("Accent.TButton", P["accent"], "#ffffff", P["accent_dk"], "#1e40af")
    button("Ok.TButton", P["ok"], "#ffffff", "#166534", "#14532d")
    button("Danger.TButton", P["danger"], "#ffffff", "#b91c1c", "#991b1b")
    button("Top.TButton", "#2f5382", "#ffffff", "#3d6aa3", "#274a75")

    st.configure("TFrame", background=P["bg"])
    st.configure("Card.TFrame", background=P["surface"])
    st.configure("Top.TFrame", background=P["primary"])
    st.configure("TLabel", background=P["bg"], foreground=P["text"])
    st.configure("Card.TLabel", background=P["surface"], foreground=P["text"])
    st.configure("Top.TLabel", background=P["primary"], foreground="#cbd5e1", font=("Tahoma", 9))
    st.configure("TopTitle.TLabel", background=P["primary"], foreground="#ffffff", font=("Tahoma", 14, "bold"))
    st.configure("Muted.TLabel", foreground=P["muted"], font=("Tahoma", 9))
    st.configure("Info.TLabel", background=P["surface"], foreground=P["primary"], font=FONT_B, padding=(12, 7))
    st.configure("TCheckbutton", background=P["bg"])
    st.configure("TRadiobutton", background=P["bg"])

    for name in ("TEntry", "TCombobox"):
        st.configure(name, padding=5, fieldbackground=P["surface"], bordercolor=P["line"],
                     lightcolor=P["line"], darkcolor=P["line"])
        st.map(name, bordercolor=[("focus", P["accent"])], lightcolor=[("focus", P["accent"])],
               darkcolor=[("focus", P["accent"])])
    st.configure("TCombobox", arrowsize=15, arrowcolor=P["muted"])
    st.map("TCombobox", fieldbackground=[("readonly", P["surface"])], foreground=[("readonly", P["text"])])

    st.configure("Treeview", background=P["surface"], fieldbackground=P["surface"], foreground=P["text"],
                 rowheight=28, borderwidth=0, font=FONT)
    st.map("Treeview", background=[("selected", P["accent"])], foreground=[("selected", "#ffffff")])
    st.configure("Treeview.Heading", background=P["primary"], foreground="#ffffff", font=FONT_B,
                 padding=(6, 8), relief="flat", borderwidth=0)
    st.map("Treeview.Heading", background=[("active", P["primary_dk"])])

    st.configure("TNotebook", background=P["bg"], borderwidth=0, tabmargins=(2, 4, 2, 0))
    st.configure("TNotebook.Tab", padding=(16, 8), background="#dbe3ee", foreground=P["muted"], borderwidth=0)
    st.map("TNotebook.Tab", background=[("selected", P["surface"]), ("active", "#e8eef6")],
           foreground=[("selected", P["primary"])])

    st.configure("TScrollbar", background="#cbd5e1", troughcolor="#eef2f7", bordercolor="#eef2f7",
                 arrowcolor=P["muted"], relief="flat", gripcount=0)
    st.map("TScrollbar", background=[("active", "#94a3b8")])


def btn_style(txt):
    """لون الزر حسب وظيفته: الإضافة أزرق، الحفظ أخضر، الحذف أحمر، والباقي رمادي هادئ."""
    if "إضافة" in txt:
        return "Accent.TButton"
    if "حفظ التعديل" in txt:
        return "Ok.TButton"
    if "حذف" in txt:
        return "Danger.TButton"
    return "TButton"


def center_on(win, parent):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    try:
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
    except tk.TclError:
        x, y = 200, 150
    win.geometry(f"+{max(0, x)}+{max(0, y)}")


def modal(win):
    """يجعل النافذة مودال بأمان (على ويندوز قد يفشل grab قبل ظهور النافذة)."""
    try:
        win.wait_visibility()
        win.grab_set()
    except tk.TclError:
        pass


class Tab(ttk.Frame):
    def __init__(self, nb, table, fields, computed=(), prefix="", required=(),
                 combos=None, order=None, sums=(), on_pick=None, extra=(), month_field=None, status_field=None, sort_field=None, status_values=None, status_default=None,
                 row_tag=None):
        super().__init__(nb)
        TABS.append(self)
        self.month_field, self.status_field = month_field, status_field
        self.sort_field, self.row_tag = sort_field, row_tag
        self.table, self.fields, self.computed = table, fields, computed
        self.prefix, self.required, self.combos = prefix, required, combos or {}
        self.sums, self.on_pick, self.sel = sums, on_pick, None
        self.kind = {k: kd for k, _, kd in fields}
        self.label = {k: l for k, l, _ in fields}
        self.label.update({k: l for k, l, _ in computed})
        self.order = order or [k for k, _, _ in fields] + [k for k, _, _ in computed]
        cols = ", ".join(f"{k} " + ("REAL DEFAULT 0" if kd == "num" else "TEXT DEFAULT ''")
                         for k, _, kd in fields)
        db.execute(f"CREATE TABLE IF NOT EXISTS {table} (id INTEGER PRIMARY KEY AUTOINCREMENT, {cols})")
        have = {r[1] for r in db.execute(f"PRAGMA table_info({table})")}
        for k, _, kd in fields:                       # إضافة أي عمود جديد لقاعدة بيانات قديمة
            if k not in have:
                db.execute(f"ALTER TABLE {table} ADD COLUMN {k} " +
                           ("REAL DEFAULT 0" if kd == "num" else "TEXT DEFAULT ''"))
        db.commit()
        self.vars, self.cw = {}, {}

        form = ttk.Frame(self, style="Card.TFrame", padding=(10, 8))
        form.pack(fill="x", padx=10, pady=(10, 4))
        editable = [f for f in fields if f[2] != "auto"]
        per_row = 4
        for j, (k, lbl, kd) in enumerate(editable):
            r, pair = j // per_row, per_row - 1 - (j % per_row)      # من اليمين لليسار
            ttk.Label(form, text=lbl, style="Card.TLabel").grid(row=r, column=2 * pair + 1, sticky="e", padx=(8, 2), pady=4)
            self.vars[k] = tk.StringVar()
            if kd == "combo":
                w = ttk.Combobox(form, textvariable=self.vars[k], width=22, justify="right")
                self.cw[k] = w
                w.bind("<<ComboboxSelected>>", lambda e, k=k: self.on_pick and self.on_pick(self, k))
            else:
                w = ttk.Entry(form, textvariable=self.vars[k], width=24, justify="right")
            w.grid(row=r, column=2 * pair, pady=3)

        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10)
        for txt, fn in (("➕ إضافة", self.add), ("✏️ حفظ التعديل", self.update),
                        ("🗑 حذف", self.delete), ("🧹 مسح الحقول", self.clear),
                        ("📤 تصدير CSV", self.export)) + tuple((t, lambda f=f: f(self)) for t, f in extra):
            ttk.Button(bar, text=txt, command=fn, style=btn_style(txt)).pack(side="right", padx=3, pady=6)
        self.search = tk.StringVar()
        self.search.trace_add("write", lambda *a: self.refresh())
        ttk.Entry(bar, textvariable=self.search, width=24, justify="right").pack(side="left", padx=3)
        ttk.Label(bar, text="🔍 بحث:").pack(side="left")
        self.month = tk.StringVar(value=self.CUR)
        if month_field:
            self.month_box = ttk.Combobox(bar, textvariable=self.month, width=22, justify="right",
                                          state="readonly")
            self.month_box.pack(side="left", padx=(3, 14))
            self.month_box.bind("<<ComboboxSelected>>", lambda e: self.refresh())
            ttk.Label(bar, text="📅 الشهر / الأرشيف:").pack(side="left")
        self.status_filter = tk.StringVar(value=status_default or ALLOPS)
        if status_field:
            self.status_box = ttk.Combobox(bar, textvariable=self.status_filter, width=20, justify="right",
                                           state="readonly",
                                           values=[ALLOPS] + [f"إخفاء {x}" for x in (status_values or STATUSES)]
                                           + [f"{x} فقط" for x in (status_values or STATUSES)])
            self.status_box.pack(side="left", padx=(3, 14))
            self.status_box.bind("<<ComboboxSelected>>", lambda e: self.refresh())
            ttk.Label(bar, text="🔎 الحالة:").pack(side="left")

        box = ttk.Frame(self)
        box.pack(fill="both", expand=True, padx=10, pady=4)
        self.tree = ttk.Treeview(box, columns=self.order, show="headings", selectmode="browse",
                                 displaycolumns=list(reversed(self.order)))
        for k in self.order:
            self.tree.heading(k, text=self.label[k])
            self.tree.column(k, width=110, anchor="center", stretch=False)
        ys = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(box, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="left", fill="y")
        xs.pack(side="bottom", fill="x")
        self.tree.pack(side="right", fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.pick)
        self.tree.tag_configure("odd", background=PAL["zebra"])
        self.tree.tag_configure("closed", foreground="#6b7280")
        self.tree.tag_configure("done", foreground="#6b7280")
        self.tree.tag_configure("soon", background="#fff3cd")
        self.tree.tag_configure("today", background="#ffe0b2")
        self.tree.tag_configure("late", background="#f8d7da")
        self.info = ttk.Label(self, text="", style="Info.TLabel")
        self.info.pack(fill="x", padx=10, pady=(2, 10))
        self.clear()

    # -- أدوات --
    def clear(self):
        self.sel = None
        for k, v in self.vars.items():
            v.set(datetime.date.today().isoformat() if self.kind[k] == "date" else "")
        if self.tree.selection():
            self.tree.selection_remove(self.tree.selection())

    def values(self):
        out = {}
        for k, v in self.vars.items():
            s = v.get().strip()
            if self.kind[k] == "num":
                try:
                    out[k] = float(s.replace(",", "")) if s else 0.0
                except ValueError:
                    messagebox.showerror("خطأ", f"القيمة في «{self.label[k]}» ليست رقماً")
                    return None
            else:
                out[k] = s
        for k in self.required:
            if not out[k]:
                messagebox.showwarning("بيانات ناقصة", f"من فضلك أدخل «{self.label[k]}»")
                return None
        return out

    def lock_reason(self, old, new):
        """سبب القفل: رحلة مغلقة، أو سجل يقع في فترة تمت تصفية حسابها."""
        out = []
        if self.table == "trips" and old is not None and old["status"] == CLOSED:
            out.append("هذه الرحلة مغلقة")
        if self.table in ("trips", "payments"):
            for row in (old, new):
                if row is not None:
                    m = settled_msg(self.table, row)
                    if m and m not in out:
                        out.append(m)
        return "، ".join(out)

    def can_close(self, d):
        """منع إغلاق رحلة بلا سعر نولون أو بلا مصاريف شهادة."""
        if self.table != "trips" or d.get("status") != CLOSED:
            return True
        probs = close_problems(d)
        if probs:
            messagebox.showwarning("لا يمكن إغلاق الرحلة",
                                   "لا يمكن إغلاق الرحلة قبل استكمال الآتي:\n\n• " + "\n• ".join(probs))
            return False
        return True

    def status_ok(self, st):
        f = self.status_filter.get()
        if f.startswith("إخفاء "):
            return st != f[len("إخفاء "):]
        if f.endswith(" فقط"):
            return st == f[:-len(" فقط")]
        return True

    def reveal(self, d):
        """بعد الحفظ: لو الفلتر سيخفي الرحلة المحفوظة ارجع إلى «كل العمليات» حتى لا تختفي."""
        if self.status_field and not self.status_ok(d.get(self.status_field)):
            self.status_filter.set(ALLOPS)

    def add(self):
        d = self.values()
        if d is None or not self.can_close(d):
            return
        why = self.lock_reason(None, d)
        if why and not ask_unlock(self, "إضافة سجل بهذا التاريخ", why):
            return
        ks = list(d)
        cur = db.execute(f"INSERT INTO {self.table} ({','.join(ks)}) VALUES ({','.join('?' * len(ks))})",
                         [d[k] for k in ks])
        if self.kind.get("code") == "auto":
            db.execute(f"UPDATE {self.table} SET code=? WHERE id=?",
                       (f"{self.prefix}{cur.lastrowid:04d}", cur.lastrowid))
        db.commit()
        audit("إضافة", self.table, summ(d))
        made = sync_parties(db, d) if self.table == "trips" else []
        push_undo("add", self.table, cur.lastrowid, None, summ(d), made)
        self.reveal(d)
        if self.month_field:
            self.goto_month(d.get(self.month_field))
        self.clear()
        self.refresh()

    def update(self):
        if self.sel is None:
            return messagebox.showinfo("تنبيه", "اختر سجلاً من الجدول أولاً")
        d = self.values()
        if d is None:
            return
        old = db.execute(f"SELECT * FROM {self.table} WHERE id=?", (self.sel,)).fetchone()
        why = self.lock_reason(old, d)
        if why and not ask_unlock(self, "تعديلها", why):
            return
        if not self.can_close(d):
            return
        db.execute(f"UPDATE {self.table} SET {','.join(k + '=?' for k in d)} WHERE id=?",
                   [d[k] for k in d] + [self.sel])
        db.commit()
        audit("تعديل", self.table, summ(d))
        made = sync_parties(db, d) if self.table == "trips" else []
        if old is not None:
            push_undo("update", self.table, self.sel, dict(old), summ(d), made)
        self.reveal(d)
        if self.month_field:
            self.goto_month(d.get(self.month_field))
        self.clear()
        self.refresh()

    def delete(self):
        if self.sel is None:
            return messagebox.showinfo("تنبيه", "اختر سجلاً من الجدول أولاً")
        if not messagebox.askyesno("تأكيد الحذف", "هل تريد حذف هذا السجل نهائياً؟"):
            return
        old = db.execute(f"SELECT * FROM {self.table} WHERE id=?", (self.sel,)).fetchone()
        why = self.lock_reason(old, None)
        if why and not ask_unlock(self, "حذفها", why):
            return
        db.execute(f"DELETE FROM {self.table} WHERE id=?", (self.sel,))
        db.commit()
        audit("حذف", self.table, summ(dict(old)) if old else "")
        if old is not None:
            push_undo("delete", self.table, self.sel, dict(old), summ(dict(old)))
        self.clear()
        self.refresh()

    def pick(self, _e=None):
        s = self.tree.selection()
        if not s:
            return
        self.sel = int(s[0])
        row = db.execute(f"SELECT * FROM {self.table} WHERE id=?", (self.sel,)).fetchone()
        for k, v in self.vars.items():
            val = row[k]
            v.set(("" if val in (None, "") else str(val)) if self.kind[k] != "num"
                  else ("" if not val else str(val)))

    CUR, ALL = "الشهر الحالي", "كل الأشهر"

    def month_of(self, v):
        v = str(v or "")[:7]
        return v if len(v) == 7 and v[:4].isdigit() and v[4] == "-" and v[5:].isdigit() else ""

    def goto_month(self, date_value):
        """بعد الإضافة/التعديل: اعرض الشهر الذي حُفظت فيه الرحلة حتى لا تختفي من الشاشة."""
        if not self.month_field or self.month.get() == self.ALL:
            return
        m = self.month_of(date_value)
        if m:
            self.month.set(self.CUR if m == datetime.date.today().strftime("%Y-%m") else m)

    def month_values(self):
        cur = datetime.date.today().strftime("%Y-%m")
        old = {self.month_of(r[0]) for r in db.execute(f"SELECT {self.month_field} FROM {self.table}")}
        return [f"{self.CUR} ({cur})", self.ALL] + sorted((m for m in old if m and m != cur), reverse=True)

    def rows(self):
        _CACHE.clear()
        _CACHE["on"] = True
        try:
            return self._rows()
        finally:
            _CACHE.clear()

    def _rows(self):
        q = self.search.get().strip()
        out, tot = [], {k: 0.0 for k in self.sums}
        mf, sel = self.month_field, self.month.get()
        want = (datetime.date.today().strftime("%Y-%m") if sel.startswith(self.CUR)
                else None if sel == self.ALL else sel)
        sf = self.sort_field or mf
        order = f"{sf}, id" if sf else "id"                  # الأقدم أولاً
        for r in db.execute(f"SELECT * FROM {self.table} ORDER BY {order}"):
            r = dict(r)
            if mf and want and self.month_of(r[mf]) != want:
                continue
            if self.status_field and not self.status_ok(r.get(self.status_field)):
                continue
            for k, _, fn in self.computed:
                r[k] = fn(r)
            if q and not any(q in str(v) for v in r.values()):
                continue
            for k in self.sums:
                tot[k] += r[k]
            out.append(r)
        return out, tot

    def refresh(self):
        for k, w in self.cw.items():
            src = self.combos.get(k)
            if src:
                w["values"] = src() if callable(src) else src
        if self.month_field:
            vals = self.month_values()
            self.month_box["values"] = vals
            if self.month.get().startswith(self.CUR):
                self.month.set(vals[0])
        self.tree.delete(*self.tree.get_children())
        rows, tot = self.rows()
        for i, r in enumerate(rows):
            closed = bool(self.status_field) and r.get(self.status_field) == CLOSED and self.table == "trips"
            tg = ("closed",) if closed else ()
            x = self.row_tag(r) if self.row_tag else None
            if x:
                tg += (x,)
            elif i % 2:
                tg += ("odd",)
            self.tree.insert("", "end", iid=str(r["id"]), tags=tg,
                             values=[("🔒 " if closed and k == self.status_field else "")
                                     + fmt(float(r[k]) if self.kind.get(k) == "num" else r[k])
                                     for k in self.order])
        txt = f"عدد السجلات: {len(rows)}"
        if self.month_field:
            txt = f"{self.month.get()}     |     " + txt
        if self.status_field and self.status_filter.get() != ALLOPS:
            txt = f"الحالة: {self.status_filter.get()}     |     " + txt
        for k, v in tot.items():
            txt += f"     |     {self.label[k]}: {v:,.2f}"
        self.info.config(text=txt)

    def export(self):
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                            initialfile=f"{self.table}.csv")
        if not path:
            return
        rows, _ = self.rows()
        with open(path, "w", newline="", encoding="utf-8-sig") as f:   # يفتح في إكسل بالعربي
            w = csv.writer(f)
            w.writerow([self.label[k] for k in self.order])
            for r in rows:
                w.writerow([r[k] for k in self.order])
        messagebox.showinfo("تم", "تم تصدير الملف (يفتح بالإكسل)")


# ---------------- كلمة المرور ----------------
def hash_pw(pw, salt):
    return hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), bytes.fromhex(salt), 200000).hex()


def get_setting(k, d=""):
    r = db.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
    return r[0] if r else d


def set_setting(k, v):
    db.execute("INSERT OR REPLACE INTO settings (k, v) VALUES (?, ?)", (k, v))
    db.commit()


def new_password(root, msg):
    while True:
        p1 = simpledialog.askstring(APP_TITLE, msg, show="*", parent=root)
        if p1 is None:
            return False
        if len(p1) < 4:
            messagebox.showwarning("تنبيه", "كلمة المرور يجب ألا تقل عن 4 أحرف", parent=root)
            continue
        p2 = simpledialog.askstring(APP_TITLE, "أعد كتابة كلمة المرور للتأكيد:", show="*", parent=root)
        if p2 is None:
            return False
        if p1 != p2:
            messagebox.showerror("خطأ", "كلمتا المرور غير متطابقتين", parent=root)
            continue
        salt = secrets.token_hex(16)
        set_setting("pw_salt", salt)
        set_setting("pw_hash", hash_pw(p1, salt))
        SESSION["pw"] = p1
        return True


def check_password(root, msg):
    p = simpledialog.askstring(APP_TITLE, msg, show="*", parent=root)
    if p is None:
        return None
    ok = hmac.compare_digest(hash_pw(p, get_setting("pw_salt")), get_setting("pw_hash"))
    if ok:
        SESSION["pw"] = p
    return ok


def login(root):
    if not get_setting("pw_hash"):
        return new_password(root, "أول تشغيل: اختر كلمة مرور للبرنامج (4 أحرف على الأقل):")
    for _ in range(3):
        ok = check_password(root, "أدخل كلمة المرور:")
        if ok is None:
            return False
        if ok:
            return True
        messagebox.showerror("خطأ", "كلمة المرور غير صحيحة", parent=root)
    return False


def change_password(root):
    ok = check_password(root, "أدخل كلمة المرور الحالية:")
    if ok:
        if new_password(root, "أدخل كلمة المرور الجديدة:"):
            messagebox.showinfo("تم", "تم تغيير كلمة المرور", parent=root)
    elif ok is False:
        messagebox.showerror("خطأ", "كلمة المرور الحالية غير صحيحة", parent=root)


# ---------------- كشف الحساب والفواتير (PDF عبر المتصفح) ----------------
CSS = """
*{box-sizing:border-box}
html,body{background:#e9eef5;margin:0;padding:0;font-family:Tahoma,Arial,sans-serif;color:#1e293b;font-size:11.5px;line-height:1.45;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.sheet{width:210mm;min-height:297mm;margin:14px auto;background:#fff;padding:11mm 12mm;border-radius:8px;box-shadow:0 8px 28px rgba(15,23,42,.10);position:relative}
.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:14px;padding:8px 12px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:8px}
.btn{padding:7px 16px;font-size:13px;font-weight:600;cursor:pointer;border:1px solid #1e3a5f;background:#1e3a5f;color:#fff;border-radius:6px;transition:background .15s}
.btn:hover{background:#152a45}
.btn.sec{background:#fff;color:#1e3a5f}
.btn.sec:hover{background:#f1f5f9}
.head{display:flex;align-items:center;justify-content:space-between;gap:16px;padding-bottom:10px;border-bottom:2.5px solid #1e3a5f;margin-bottom:10px;break-inside:avoid;page-break-inside:avoid}
.head .brand{display:flex;align-items:center;gap:14px}
.head img{max-height:74px;max-width:185px;object-fit:contain}
.head h1{margin:0 0 3px;font-size:19px;color:#1e3a5f;text-align:right;letter-spacing:-.2px}
.head h2{margin:0;font-size:13.5px;color:#475569;text-align:right;font-weight:600}
.head .doc-tag{text-align:center;background:#f3f6fb;border:1.5px solid #1e3a5f;border-radius:7px;padding:6px 14px;font-size:11px;color:#334155}
.head .doc-tag b{display:block;font-size:14px;color:#1e3a5f;margin-top:1px}
.meta{display:flex;flex-wrap:wrap;justify-content:space-between;gap:6px 14px;align-items:center;background:#f8fafc;border:1px solid #d6deeb;border-right:4px solid #1e3a5f;border-radius:6px;padding:7px 12px;margin-bottom:10px;font-size:11.5px;break-inside:avoid;page-break-inside:avoid}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(115px,1fr));gap:7px;margin-bottom:11px;break-inside:avoid;page-break-inside:avoid}
.kpi{background:#f8fafc;border:1px solid #dbe2ec;border-top:2.5px solid #1e3a5f;border-radius:6px;padding:6px 9px;text-align:right}
.kpi span{display:block;font-size:10px;color:#64748b;margin-bottom:2px}
.kpi b{font-size:12.5px;color:#0f172a}
h3{margin:11px 0 6px;font-size:12.5px;color:#1e3a5f;border-right:3.5px solid #1e3a5f;padding-right:8px;break-after:avoid;page-break-after:avoid}
table{width:100%;border-collapse:collapse;margin-bottom:11px;font-size:10.8px;table-layout:auto}
thead{display:table-header-group}
tfoot{display:table-row-group}
th{background:#1e3a5f;color:#fff;border:1px solid #1e3a5f;padding:6px 5px;text-align:center;font-weight:bold;white-space:nowrap}
td{border:1px solid #cbd5e1;padding:5px 5px;text-align:center;vertical-align:middle;word-wrap:break-word;overflow-wrap:anywhere}
tbody tr:nth-child(even) td{background:#f8fafc}
tr{break-inside:avoid;page-break-inside:avoid}
.num{font-variant-numeric:tabular-nums;white-space:nowrap}
.tot td{font-weight:bold;background:#e5ecf6!important;color:#1e3a5f;border-top:2px solid #1e3a5f;border-bottom:2px solid #1e3a5f}
.sum-wrap{display:flex;justify-content:flex-start;margin-top:6px;break-inside:avoid;page-break-inside:avoid}
.sum{width:68%;margin:0}
.sum td{padding:6px 9px}
.sum td:first-child{text-align:right;font-weight:600}
.sum td:last-child{text-align:left;font-weight:bold;width:140px;font-variant-numeric:tabular-nums;white-space:nowrap}
.due-box{margin-top:8px;padding:8px 12px;background:#f3f6fb;border:1.5px solid #1e3a5f;border-radius:6px;font-size:12.5px;color:#1e3a5f;text-align:right;break-inside:avoid;page-break-inside:avoid}
.note{font-size:11px;color:#475569;margin:5px 0 9px}
.pl{border-right:3px double #1e3a5f!important}
.doc-foot{margin-top:16px;padding-top:6px;border-top:1px dashed #cbd5e1;text-align:center;font-size:10.5px;color:#64748b;break-inside:avoid;page-break-inside:avoid}
@media print{
  @page{size:A4 portrait;margin:9mm 9mm 10mm 9mm}
  html,body{background:#fff!important;width:210mm;margin:0;padding:0}
  .sheet{width:100%;max-width:192mm;min-height:auto;margin:0 auto;padding:0;border:0;border-radius:0;box-shadow:none}
  .bar{display:none!important}
  .head{margin-bottom:7px;padding-bottom:7px}
  .head img{max-height:62px}
  .meta,.kpis,table,.sum-wrap,.due-box{margin-bottom:7px}
  th{padding:5px 3.5px;font-size:10px}
  td{padding:4px 3.5px;font-size:10px}
  .sum td{padding:5px 7px;font-size:10.5px}
}
"""


APP_DIR = os.path.dirname(os.path.abspath(__file__))


SIGN_CSS = """
.sign{display:flex;justify-content:space-between;margin-top:42px;page-break-inside:avoid}
.sign>div{min-width:200px;text-align:center;font-size:13px}
.sign .nm{border-bottom:1px solid #444;min-height:38px;padding-bottom:3px;margin-bottom:5px}
.sign .nm b{display:block;font-size:15px}
.sign img.sig{max-height:56px;display:block;margin:0 auto 2px}
"""


def signature_html():
    """توقيع المحاسب (الاسم + صورة الإمضاء إن وُجد ملف signature.png بجوار البرنامج) وتوقيع المستلم."""
    img = ""
    for f in glob.glob(os.path.join(APP_DIR, "signature.*")):
        mime = mimetypes.guess_type(f)[0]
        if mime and mime.startswith("image/"):
            with open(f, "rb") as fh:
                img = f"<img class='sig' src='data:{mime};base64,{base64.b64encode(fh.read()).decode()}'>"
            break
    return (f"<div class='sign'><div><div class='nm'>{img}<b>{esc(ACCOUNTANT)}</b></div>توقيع المحاسب</div>"
            "<div><div class='nm'></div>توقيع المستلم</div></div>")


def logo_html():
    """يبحث عن ملف logo.* بجوار البرنامج ويضمّنه داخل التقرير."""
    for f in glob.glob(os.path.join(APP_DIR, "logo.*")):
        mime = mimetypes.guess_type(f)[0]
        if mime and mime.startswith("image/"):
            with open(f, "rb") as fh:
                return f"<img src='data:{mime};base64,{base64.b64encode(fh.read()).decode()}'>"
    return f"<img src='data:image/jpeg;base64,{LOGO_B64}'>"


def choose_logo(root):
    path = filedialog.askopenfilename(parent=root, title="اختر صورة الشعار",
                                      filetypes=[("Images", "*.png *.jpg *.jpeg *.gif *.webp")])
    if not path:
        return
    for old in glob.glob(os.path.join(APP_DIR, "logo.*")):
        os.remove(old)
    shutil.copy(path, os.path.join(APP_DIR, "logo" + os.path.splitext(path)[1].lower()))
    messagebox.showinfo("تم", "تم حفظ الشعار وسيظهر في الفواتير وكشوف الحساب", parent=root)


def esc(x):
    return html.escape("" if x is None else str(x))


def money(v):
    return f"{v:,.2f}"


def in_range(d, d1, d2):
    return not ((d1 and d < d1) or (d2 and d > d2))


def party_rows(party, name, d1, d2):
    return [(t, c) for t, c in PARTY[party]["calcs"](name) if in_range(t["trip_date"], d1, d2)]


def client_rows(name, d1, d2):
    return party_rows("client", name, d1, d2)


def balance_before(name, d1, party="client"):
    """الرصيد المرحّل قبل بداية الفترة: كل المستحقات + صافي الحساب القديم ناقص كل ما وصل وما سُدّد في التصفيات."""
    _ot, _ob, old_net = client_old_balances(name) if party == "client" else (0.0, 0.0, 0.0)
    if not d1:
        return old_net
    P = PARTY[party]
    due = sum(c["total"] for t, c in P["calcs"](name) if t["trip_date"] < d1) + old_net
    paid = db.execute(f"SELECT SUM(amount) FROM {P['pay']} WHERE {P['field']}=? AND pay_date<?",
                      (name, d1)).fetchone()[0] or 0.0
    return due - paid - settle_sum(party, name, before=d1)


def bal_label(b, party="client"):
    who = KIND_AR[party]
    return (f"المتبقي المستحق {lam(who)}" if b > 0 else
            f"رصيد زائد لدى {who} (يُخصم من مستحقاته القادمة)" if b < 0 else "الحساب متزن")


def summary_rows(opening, tt, paid, overall, d2, party="client"):
    who = KIND_AR[party]

    def r(a, b, cls=""):
        return f"<tr class='{cls}'><td>{a}</td><td>{money(b)}</td></tr>"
    if opening < 0:      # زيادة سابقة عند الطرف تُضاف إلى ما وصله في الفترة الجديدة
        s = (r(f"رصيد زائد مرحّل لدى {who} (من الفترات السابقة)", -opening) + r("+ الواصل في الفترة", paid) +
             r(f"= إجمالي ما وصل {lam(who)} (الزائد + الواصل)", -opening + paid, "tot") +
             r("- مستحقات الفترة (نولون + مصاريف)", tt))
    else:
        s = (r(f"رصيد مستحق {lam(who)} مرحّل من الفترات السابقة", opening) +
             r("+ مستحقات الفترة (نولون + مصاريف)", tt) +
             r("الإجمالي (مستحقات الفترة الحالية + الرصيد المستحق المرحّل)", opening + tt, "tot") +
             r("- الواصل في الفترة (مبالغ وعهد)", paid))
    close = opening + tt - paid
    s += r(bal_label(close, party) + " - نهاية الفترة", abs(close), "tot")
    if d2:
        s += r("الرصيد الكلي الحالي: " + bal_label(overall, party), abs(overall))
    return s


def cert_fee_table(rows):
    """جدول مصاريف الشهادات الخاصة بالفاتورة: شهادة في كل صف، ولا تظهر إلا الأعمدة التي بها بيانات."""
    certs, seen = [], set()
    for t, _c in rows:
        cert = (t.get("cert") or "").strip()
        if cert and cert not in seen:
            seen.add(cert)
            certs.append(cert)
    data = []
    for cert in certs:
        r = db.execute("SELECT * FROM fees WHERE cert=? ORDER BY id LIMIT 1", (cert,)).fetchone()
        if r:
            data.append((cert, {k: num(r[k]) for k, _ in FEES}))
    used = [(k, l) for k, l in FEES if any(d[k] for _, d in data)]     # الحقول التي بها بيانات فقط
    if not data or not used:
        return ""
    head = "".join(f"<th>{esc(h)}</th>" for h in ["رقم الشهادة"] + [l for _, l in used] + ["الإجمالي"])
    body, col_tot = "", {k: 0.0 for k, _ in used}
    for cert, d in data:
        tot = sum(d[k] for k, _ in used)
        for k, _ in used:
            col_tot[k] += d[k]
        cells = "".join(f"<td>{money(d[k]) if d[k] else ''}</td>" for k, _ in used)
        body += f"<tr><td>{esc(cert)}</td>{cells}<td>{money(tot)}</td></tr>"
    grand = sum(col_tot.values())
    foot = "".join(f"<td>{money(col_tot[k])}</td>" for k, _ in used)
    return (f"<h3>تفاصيل مصاريف الشهادات</h3><table><tr>{head}</tr>{body}"
            f"<tr class='tot'><td>الإجمالي</td>{foot}<td>{money(grand)}</td></tr></table>")


COPY_JS = """
function copyText(){
  var out=[];
  function rowsOf(t){var r=[];t.querySelectorAll('tr').forEach(function(tr){
    var c=[];tr.querySelectorAll('th,td').forEach(function(x){c.push(x.innerText.trim());});
    r.push(c.join('\\t'));});return r.join('\\n');}
  var root=document.querySelector('.sheet')||document.body;
  Array.prototype.forEach.call(root.children,function(e){
    if(e.tagName==='TABLE')out.push(rowsOf(e));
    else if(e.tagName==='SCRIPT'||e.classList.contains('btn')||e.classList.contains('bar'))return;
    else if(e.classList.contains('sum-wrap'))Array.prototype.forEach.call(e.children,function(x){out.push(x.tagName==='TABLE'?rowsOf(x):x.innerText.trim());});
    else if(e.classList.contains('cols'))Array.prototype.forEach.call(e.children,function(x){out.push(x.tagName==='TABLE'?rowsOf(x):x.innerText.trim());});
    else if(e.classList.contains('meta'))out.push(Array.prototype.map.call(e.children,function(x){return x.innerText.trim();}).join('   |   '));
    else out.push(e.innerText.trim());});
  var text=out.join('\\n\\n');
  function fallback(){var a=document.createElement('textarea');a.value=text;document.body.appendChild(a);
    a.select();try{document.execCommand('copy');alert('تم نسخ النص');}catch(e){alert('تعذّر النسخ');}
    document.body.removeChild(a);}
  if(navigator.clipboard&&window.isSecureContext){
    navigator.clipboard.writeText(text).then(function(){alert('تم نسخ النص');},fallback);
  }else fallback();
}
"""


def statement_table(rows, pays, mode="fees"):
    """كشف الحساب: شهادة في كل صف (اسم الشركة، رقم الشهادة، ح40، ح20، النولون، مصاريف الشهادة، تاريخ الخروج)
    وبجانبها المبالغ الواصلة وتواريخها."""
    groups = {}
    for i, (t, c) in enumerate(rows):
        cert = (t.get("cert") or "").strip()
        g = groups.setdefault(cert or f"#{i}", {"cert": cert, "imp": [], "n40": 0, "n20": 0,
                                                "freight": 0.0, "fees": 0.0, "dates": []})
        name = (t.get("importer") or t.get("agency") or "").strip()
        if name and name not in g["imp"]:
            g["imp"].append(name)
        size = str(t.get("size") or "").strip()
        g["n40"] += size == "40"
        g["n20"] += size == "20"
        g["freight"] += c["freight"]
        g["fees"] += c["fees"]
        if t.get("trip_date") and t["trip_date"] not in g["dates"]:
            g["dates"].append(t["trip_date"])
    gs = list(groups.values())
    head = "".join(f"<th{' class=pl' if h in ('الواصل', 'المسدد') else ''}>{h}</th>" for h in
                   ["اسم الشركة", "رقم الشهادة", "ح40", "ح20", "النولون", "مصاريف الشهادة", "تاريخ الخروج",
                    "الواصل" if mode == "fees" else "المسدد", "تاريخ الواصل" if mode == "fees" else "تاريخ السداد"])
    body = ""
    for i in range(max(len(gs), len(pays))):
        g, p = (gs[i] if i < len(gs) else None), (pays[i] if i < len(pays) else None)
        if g:
            a = [
                f"<td>{esc('، '.join(g['imp']))}</td>",
                f"<td class='num'>{esc(g['cert'])}</td>",
                f"<td class='num'>{g['n40'] or ''}</td>",
                f"<td class='num'>{g['n20'] or ''}</td>",
                f"<td class='num'>{money(g['freight']) if g['freight'] else '—'}</td>",
                f"<td class='num'>{money(g['fees']) if g['fees'] else '—'}</td>",
                f"<td class='num'>{esc('، '.join(g['dates']))}</td>",
            ]
        else:
            a = ["<td></td>"] * 7
        b = [money(p["amount"]), esc(str(p["pay_date"] or "") + (" (تصفية)" if p.get("settle") else ""))] \
            if p else ["", ""]
        body += ("<tr>" + "".join(a) + f"<td class='pl num'>{b[0]}</td><td class='num'>{b[1]}</td></tr>")
    tot = ("<tr class='tot'><td colspan='2'>الإجمالي</td>"
           f"<td class='num'>{sum(g['n40'] for g in gs)}</td><td class='num'>{sum(g['n20'] for g in gs)}</td>"
           f"<td class='num'>{money(sum(g['freight'] for g in gs))}</td>"
           f"<td class='num'>{money(sum(g['fees'] for g in gs))}</td><td></td>"
           f"<td class='pl num'>{money(sum(p['amount'] for p in pays))}</td><td></td></tr>")
    return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody><tfoot>{tot}</tfoot></table>"


def open_report(kind, client, d1="", d2="", trips=None, party="client"):
    """يفتح الفاتورة / كشف الحساب في المتصفح للطباعة أو الحفظ PDF (السائق له كشفه الخاص)."""
    if party == "driver":
        return open_driver_statement(client, d1, d2)
    page = report_page(kind, client, d1, d2, trips, party)
    if page:
        save_open(kind, page)


def report_page(kind, client, d1="", d2="", trips=None, party="client", auto_print=True):
    """يبني صفحة HTML للفاتورة / كشف حساب مكتب النقل (يرجع None إن لم توجد رحلات للفاتورة)."""
    P, who = PARTY[party], KIND_AR[party]
    rows = trips if trips is not None else party_rows(party, client, d1, d2)
    if kind == "invoice" and not rows:
        messagebox.showinfo("تنبيه", f"لا توجد رحلات لهذا {who} في الفترة المحددة")
        return None
    title = "فاتورة" if kind == "invoice" else f"كشف حساب {who}"
    inv_tag = ""
    meta_mid = ""
    if kind == "invoice":
        n = int(get_setting("inv_no", "0")) + 1
        set_setting("inv_no", str(n))
        inv_tag = f"<div class='doc-tag'><span>رقم الفاتورة</span><b>{n:05d}</b></div>"
        meta_mid = f"<span>رقم الفاتورة: <b>{n:05d}</b></span>"
    period = f"الفترة: <b>{esc(d1 or 'البداية')}</b> إلى <b>{esc(d2 or 'اليوم')}</b>" if trips is None else ""
    tf = tfe = tt = 0.0
    trs, repeated = "", False
    for i, (t, c) in enumerate(rows, 1):
        again = bool(c.get("dup"))      # مصاريف الشهادة تُحسب مرة واحدة فقط (على أول رحلة بنفس الشهادة)
        repeated = repeated or again
        tf, tfe, tt = tf + c["freight"], tfe + c["fees"], tt + c["total"]
        fee_txt = "—" if again else money(c["fees"])
        trs += (f"<tr><td>{i}</td><td class='num'>{esc(t['trip_date'])}</td><td>{esc(t['agency'])}</td>"
                f"<td>{esc(t['importer'])}</td><td class='num'>{esc(t['container'])}</td>"
                f"<td>{esc(t['route'])}</td><td class='num'>{esc(t['size'])}</td>"
                f"<td class='num'>{money(c['freight'])}</td><td class='num'>{fee_txt}</td>"
                f"<td class='num'><b>{money(c['total'])}</b></td></tr>")
    heads = ["م", "التاريخ", "اسم التوكيل", "الشركة المستوردة", "رقم الحاوية", "خط السير", "المقاس", "النولون", "مصاريف الشحنة", "الإجمالي"]
    head = "".join(f"<th>{h}</th>" for h in heads)
    if kind == "statement":
        pays = [dict(p) for p in db.execute(f"SELECT * FROM {P['pay']} WHERE {P['field']}=? ORDER BY pay_date, id",
                                            (client,)) if in_range(p["pay_date"], d1, d2)]
        pays += [{"pay_date": x["settle_date"], "amount": x["paid_now"], "settle": True} for x in db.execute(
            "SELECT * FROM settlements WHERE kind=? AND name=? ORDER BY settle_date, id", (party, client))
            if in_range(x["settle_date"], d1, d2)]
        pays.sort(key=lambda p: str(p["pay_date"] or ""))
        paid = sum(p["amount"] for p in pays)
        sd = last_settle_date(party, client)
        note = (f"<p class='note'>* تتضمن هذه الفترة سجلات تمت تصفيتها حتى {esc(sd)}.</p>"
                if sd and d1 and d1 <= sd else "")
        allst = party_stats(party, {"name": client})
        opening = balance_before(client, d1, party)
        close = opening + tt - paid
        kpis = (f"<div class='kpis'>"
                f"<div class='kpi'><span>عدد الرحلات</span><b>{len(rows)}</b></div>"
                f"<div class='kpi'><span>إجمالي النوالين</span><b class='num'>{money(tf)}</b></div>"
                f"<div class='kpi'><span>مصاريف الشهادات</span><b class='num'>{money(tfe)}</b></div>"
                f"<div class='kpi'><span>الواصل في الفترة</span><b class='num'>{money(paid)}</b></div>"
                f"<div class='kpi'><span>{bal_label(close, party)}</span><b class='num'>{money(abs(close))}</b></div>"
                f"</div>")
        out = (kpis + note + statement_table(rows, pays, "fees") + "<div class='sum-wrap'><table class='sum'><tbody>"
               f"<tr><td>إجمالي النوالين</td><td class='num'>{money(tf)}</td></tr>"
               + f"<tr><td>إجمالي مصاريف الشهادات</td><td class='num'>{money(tfe)}</td></tr>"
               + summary_rows(opening, tt, paid, allst["bal"], d2, party) + "</tbody></table></div>")
    else:
        span = len(heads) - 3
        kpis = (f"<div class='kpis'>"
                f"<div class='kpi'><span>عدد الرحلات</span><b>{len(rows)}</b></div>"
                f"<div class='kpi'><span>إجمالي النوالين</span><b class='num'>{money(tf)}</b></div>"
                f"<div class='kpi'><span>مصاريف الشحنة</span><b class='num'>{money(tfe)}</b></div>"
                f"<div class='kpi'><span>المطلوب سداده</span><b class='num'>{money(tt)} ج.م</b></div>"
                f"</div>")
        out = (f"{kpis}<table><thead><tr>{head}</tr></thead><tbody>{trs}</tbody>"
               f"<tfoot><tr class='tot'><td colspan='{span}'>الإجمالي</td>"
               f"<td class='num'>{money(tf)}</td><td class='num'>{money(tfe)}</td>"
               f"<td class='num'>{money(tt)}</td></tr></tfoot></table>")
        if repeated:
            out += "<p class='note'>* مصاريف الشهادة تُحتسب مرة واحدة فقط على أول رحلة بنفس رقم الشهادة (—).</p>"
        out += cert_fee_table(rows)
        out += f"<div class='due-box'><b>المطلوب سداده: {money(tt)} ج.م</b></div>"
    onload = "onload='setTimeout(function(){window.print()},500)'" if auto_print else ""
    page = (f"<!DOCTYPE html><html dir='rtl' lang='ar'><head><meta charset='utf-8'>"
            f"<title>{title}</title><style>{CSS}{SIGN_CSS}</style></head>"
            f"<body {onload}>"
            f"<div class='sheet'>"
            f"<div class='bar'><button class='btn' onclick='window.print()'>🖨 طباعة / حفظ PDF (A4)</button> "
            f"<button class='btn sec' onclick='copyText()'>📋 نسخ النص</button></div>"
            f"<div class='head'><div class='brand'>{logo_html()}<div><h1>{esc(APP_TITLE)}</h1><h2>{title}</h2></div></div>{inv_tag}</div>"
            f"<div class='meta'><span>السادة / <b>{esc(client)}</b></span>"
            f"{meta_mid}{period}"
            f"<span>التاريخ: <b>{datetime.date.today().isoformat()}</b></span></div>{out}"
            f"{signature_html()}<div class='doc-foot'>{esc(APP_TITLE)} — كشف / مستند رسمي مطبوع بنظام A4</div></div><script>{COPY_JS}</script></body></html>")
    return page


def sel_row(tab):
    if tab.sel is None:
        messagebox.showinfo("تنبيه", "اختر سجلاً من الجدول أولاً")
        return None
    return dict(db.execute(f"SELECT * FROM {tab.table} WHERE id=?", (tab.sel,)).fetchone())


# ---------------- أدوات PDF والواتساب ----------------
_NOWIN = {"creationflags": 0x08000000} if os.name == "nt" else {}        # تشغيل الأوامر بدون نافذة سوداء


def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", str(s or "")).strip()
    return re.sub(r"\s+", "_", s)[:60] or "بدون_اسم"


def reports_dir(*sub):
    d = os.path.join(APP_DIR, "reports", *sub)
    os.makedirs(d, exist_ok=True)
    return d


def find_browser():
    """يبحث عن Microsoft Edge أو Google Chrome المثبّت على الجهاز (يُستعمل لتحويل الكشف إلى PDF حقيقي)."""
    cands = []
    for env in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if base:
            cands.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
            cands.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    cands += ["/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
              "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"]
    for c in cands:
        if os.path.isfile(c):
            return c
    for n in ("msedge", "microsoft-edge", "google-chrome", "chrome", "chromium", "chromium-browser"):
        p = shutil.which(n)
        if p:
            return p
    return None


def page_to_pdf(page_html, dest_pdf, timeout=90):
    """يحوّل صفحة HTML إلى ملف PDF حقيقي (A4) بدون أي مكتبات، عبر Edge/Chrome. يرجع True عند النجاح."""
    exe = find_browser()
    if not exe:
        return False
    tmp = tempfile.mkdtemp(prefix="azzam_pdf_")
    try:
        src, out = os.path.join(tmp, "in.html"), os.path.join(tmp, "out.pdf")
        with open(src, "w", encoding="utf-8") as f:
            f.write(page_html)
        cmd = [exe, "--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
               "--disable-extensions", "--user-data-dir=" + os.path.join(tmp, "prof"),
               "--no-pdf-header-footer", "--print-to-pdf-no-header",
               "--print-to-pdf=" + out, pathlib.Path(src).as_uri()]
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=timeout, **_NOWIN)
        except subprocess.TimeoutExpired:
            pass                                    # قد يكون الملف اكتمل قبل انتهاء المهلة
        if os.path.isfile(out) and os.path.getsize(out) > 500:
            os.makedirs(os.path.dirname(dest_pdf), exist_ok=True)
            shutil.copyfile(out, dest_pdf)
            return True
        return False
    except Exception:
        return False
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def copy_file_to_clipboard(path):
    """ينسخ الملف نفسه للحافظة (ويندوز) ليلصقه المستخدم في محادثة واتساب بـ Ctrl+V."""
    if os.name != "nt":
        return False
    try:
        ps = "Set-Clipboard -LiteralPath '" + path.replace("'", "''") + "'"
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, timeout=25, **_NOWIN)
        return r.returncode == 0
    except Exception:
        return False


def reveal_in_folder(path):
    try:
        if os.name == "nt":
            subprocess.Popen(f'explorer /select,"{path}"')
        else:
            webbrowser.open(pathlib.Path(os.path.dirname(path)).as_uri())
    except Exception:
        pass


def open_folder(path):
    try:
        if os.name == "nt":
            os.startfile(path)
        else:
            webbrowser.open(pathlib.Path(path).as_uri())
    except Exception:
        pass


def wa_number(raw):
    """يحوّل أي رقم (محلي أو دولي) لصيغة واتساب: 010... ← 2010...، +966... و 00966... ← 966..."""
    raw = (raw or "").strip()
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return ""
    if raw.startswith("+"):
        return digits
    if digits.startswith("00"):
        return digits[2:]
    if digits.startswith("0"):
        return COUNTRY_CODE + digits[1:]
    if digits.startswith(COUNTRY_CODE) and len(digits) >= 11:
        return digits
    if len(digits) <= 10:
        return COUNTRY_CODE + digits
    return digits


def open_whatsapp(number, text):
    webbrowser.open(f"https://wa.me/{number}?text=" + urllib.parse.quote(text))


# ---------------- نافذة اختيار الفترة ----------------
def month_str(back=0):
    t = datetime.date.today().replace(day=1)
    for _ in range(back):
        t = (t - datetime.timedelta(days=1)).replace(day=1)
    return t.strftime("%Y-%m")


def _okdate(s):
    s = (s or "").strip()
    if not s:
        return True
    if re.fullmatch(r"\d{4}-\d{2}", s):
        return 1 <= int(s[5:]) <= 12
    try:
        datetime.date.fromisoformat(s)
        return len(s) == 10
    except ValueError:
        return False


def resolve_period(party, name, d1, d2):
    """الفترة الفارغة = بعد آخر تصفية؛ وكتابة شهر فقط (2026-01) تعني الشهر كاملاً."""
    d1, d2 = (d1 or "").strip(), (d2 or "").strip()
    if not d1:
        sd = last_settle_date(party, name)
        if sd:
            d1 = (datetime.date.fromisoformat(sd) + datetime.timedelta(days=1)).isoformat()
    if re.fullmatch(r"\d{4}-\d{2}", d1):
        if not d2:
            d2 = d1
        d1 += "-01"
    if re.fullmatch(r"\d{4}-\d{2}", d2):
        d2 += "-31"
    return d1, d2


def ask_period(parent, title, sub=""):
    """نافذة واحدة لاختيار الفترة (بدل نافذتين متتاليتين). ترجع (من، إلى) أو None عند الإلغاء."""
    root = parent.winfo_toplevel()
    win = tk.Toplevel(root)
    win.title(title)
    win.transient(root)
    win.resizable(False, False)
    v1, v2, res = tk.StringVar(), tk.StringVar(), {"v": None}
    body = ttk.Frame(win, padding=18)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text=title, font=FONT_H, foreground=PAL["primary"]).grid(row=0, column=0, columnspan=4, sticky="e")
    if sub:
        ttk.Label(body, text=sub, style="Muted.TLabel").grid(row=1, column=0, columnspan=4, sticky="e", pady=(0, 4))
    ttk.Label(body, text="من تاريخ").grid(row=2, column=3, sticky="e", padx=(10, 4), pady=10)
    e1 = ttk.Entry(body, textvariable=v1, width=14, justify="center")
    e1.grid(row=2, column=2)
    ttk.Label(body, text="إلى تاريخ").grid(row=2, column=1, sticky="e", padx=(16, 4))
    ttk.Entry(body, textvariable=v2, width=14, justify="center").grid(row=2, column=0)
    ttk.Label(body, text="اتركهما فارغين = من آخر تصفية حتى اليوم.  أو اكتب شهراً فقط مثل 2026-01",
              style="Muted.TLabel", wraplength=400, justify="right").grid(row=3, column=0, columnspan=4, sticky="e")
    quick = ttk.Frame(body)
    quick.grid(row=4, column=0, columnspan=4, sticky="e", pady=8)

    def setp(a, b):
        v1.set(a)
        v2.set(b)
    for txt, fn in (("من آخر تصفية", lambda: setp("", "")), ("الشهر الماضي", lambda: setp(month_str(1), "")),
                    ("الشهر الحالي", lambda: setp(month_str(0), ""))):
        ttk.Button(quick, text=txt, command=fn).pack(side="right", padx=3)

    def ok(_e=None):
        a, b = v1.get().strip(), v2.get().strip()
        if not (_okdate(a) and _okdate(b)):
            return messagebox.showerror("خطأ", "اكتب التاريخ بصيغة YYYY-MM-DD أو شهراً فقط YYYY-MM", parent=win)
        res["v"] = (a, b)
        win.destroy()
    bar = ttk.Frame(body)
    bar.grid(row=5, column=0, columnspan=4, sticky="e", pady=(6, 0))
    ttk.Button(bar, text="✔ عرض الكشف", style="Accent.TButton", command=ok).pack(side="right", padx=3)
    ttk.Button(bar, text="إلغاء", command=win.destroy).pack(side="right", padx=3)
    win.bind("<Return>", ok)
    win.bind("<Escape>", lambda e: win.destroy())
    center_on(win, root)
    modal(win)
    e1.focus_set()
    win.wait_window()
    return res["v"]


# ---------------- كشف حساب السائق / السيارة ----------------
BATCH_CSS = """
.sheet+.sheet{margin-top:18px}
.topbar{width:210mm;max-width:100%;margin:14px auto 0}
table.drv th,table.drv td{padding-left:2px;padding-right:2px}
@media print{.sheet+.sheet{break-before:page;page-break-before:always;margin-top:0}.topbar{display:none!important}
  table.drv th,table.drv td{font-size:9.5px;padding-left:2px;padding-right:2px}}
"""


def doc_page(title, inner, auto_print=True):
    onload = " onload='setTimeout(function(){window.print()},500)'" if auto_print else ""
    return (f"<!DOCTYPE html><html dir='rtl' lang='ar'><head><meta charset='utf-8'><title>{esc(title)}</title>"
            f"<style>{CSS}{SIGN_CSS}{BATCH_CSS}</style></head><body{onload}>{inner}"
            f"<script>{COPY_JS}</script></body></html>")


def drv_bal_label(b):
    return ("المتبقي المستحق للسائق" if b > 0.005 else
            "على السائق للمكتب (يُخصم من مستحقاته القادمة)" if b < -0.005 else "الحساب متزن")


def driver_statement_data(name, d1="", d2=""):
    """كل أرقام كشف السائق لفترة (الفترة الفارغة = بعد آخر تصفية). يعتمد على نفس حسابات تصفية السائق."""
    d1, d2 = resolve_period("driver", name, d1, d2)
    allc = []
    for x in db.execute("SELECT * FROM trips WHERE driver=? ORDER BY trip_date, id", (name,)):
        t = dict(x)
        allc.append((t, trip_calc(t)))
    rows = [(t, c) for t, c in allc if in_range(_d(t), d1, d2)]
    sets = [{"date": x["settle_date"], "amount": x["paid_now"]} for x in db.execute(
        "SELECT * FROM settlements WHERE kind='driver' AND name=? ORDER BY settle_date, id", (name,))
        if in_range(str(x["settle_date"] or ""), d1, d2)]
    wages = sum(c["wage"] for _, c in rows)
    exp = sum(c["expenses"] for _, c in rows)
    ded = sum(c["ded"] for _, c in rows)
    settled = sum(s["amount"] for s in sets)
    opening = (sum(c["net"] for t, c in allc if _d(t) < d1) - settle_sum("driver", name, before=d1)) if d1 else 0.0
    overall = sum(c["net"] for _, c in allc) - settle_sum("driver", name)
    info = db.execute("SELECT car_no, phone FROM drivers WHERE name=? LIMIT 1", (name,)).fetchone()
    return {"name": name, "car": (info["car_no"] if info else "") or "", "phone": (info["phone"] if info else "") or "",
            "d1": d1, "d2": d2, "rows": rows, "sets": sets, "wages": wages, "exp": exp, "ded": ded,
            "settled": settled, "opening": opening, "close": opening + wages + exp - ded - settled,
            "overall": overall, "sd": last_settle_date("driver", name)}


def driver_summary_rows(D):
    def r(a, b, cls=""):
        return f"<tr class='{cls}'><td>{a}</td><td>{money(b)}</td></tr>"
    op = D["opening"]
    first = (r("- رصيد مرحّل على السائق للمكتب (من الفترات السابقة)", -op) if op < -0.005 else
             r("رصيد مستحق للسائق مرحّل من الفترات السابقة", op))
    s = (first + r("+ أجور الفترة", D["wages"]) + r("+ مصاريف الرحلات", D["exp"]) +
         r("- العهد والسلف المخصومة", D["ded"]) + r("- المسدد للسائق عند التصفية", D["settled"]) +
         r(drv_bal_label(D["close"]) + " - نهاية الفترة", abs(D["close"]), "tot"))
    if D["d2"]:
        s += r("الرصيد الكلي الحالي: " + drv_bal_label(D["overall"]), abs(D["overall"]))
    return s


def driver_sheet(D, bar=True, logo=None, sign=None):
    """ورقة A4 واحدة لكشف حساب سائق (بنفس تصميم كشف مكتب النقل)."""
    name, car, rows, sets = D["name"], D["car"], D["rows"], D["sets"]
    heads = ["التاريخ", "رقم الحاوية", "خط السير", "المقاس", "مكتب النقل", "الأجرة", "مصاريف الرحلة",
             "العهدة والسلف", "الصافي", "المسدد", "تاريخ السداد"]
    head = "".join(f"<th{' class=pl' if h == 'المسدد' else ''}>{h}</th>" for h in heads)
    body = ""
    for i in range(max(len(rows), len(sets))):
        if i < len(rows):
            t, c = rows[i]
            exp_txt = money(c["expenses"]) if c["expenses"] else "—"
            ded_txt = money(c["ded"]) if c["ded"] else "—"
            a = (f"<td class='num'>{esc(t['trip_date'])}</td><td class='num'>{esc(t['container'])}</td>"
                 f"<td>{esc(t['route'])}</td><td class='num'>{esc(t['size'])}</td><td>{esc(t['client'])}</td>"
                 f"<td class='num'>{money(c['wage'])}</td><td class='num'>{exp_txt}</td>"
                 f"<td class='num'>{ded_txt}</td><td class='num'><b>{money(c['net'])}</b></td>")
        else:
            a = "<td></td>" * 9
        if i < len(sets):
            b = f"<td class='pl num'>{money(sets[i]['amount'])}</td><td class='num'>{esc(sets[i]['date'])}<br>(تصفية)</td>"
        else:
            b = "<td class='pl'></td><td></td>"
        body += "<tr>" + a + b + "</tr>"
    tot = (f"<tr class='tot'><td colspan='5'>الإجمالي</td><td class='num'>{money(D['wages'])}</td>"
           f"<td class='num'>{money(D['exp'])}</td><td class='num'>{money(D['ded'])}</td>"
           f"<td class='num'>{money(D['wages'] + D['exp'] - D['ded'])}</td>"
           f"<td class='pl num'>{money(D['settled'])}</td><td></td></tr>")
    table = f"<table class='drv'><thead><tr>{head}</tr></thead><tbody>{body}</tbody><tfoot>{tot}</tfoot></table>"
    kpis = ("<div class='kpis'>"
            f"<div class='kpi'><span>عدد الرحلات</span><b>{len(rows)}</b></div>"
            f"<div class='kpi'><span>إجمالي الأجور</span><b class='num'>{money(D['wages'])}</b></div>"
            f"<div class='kpi'><span>مصاريف الرحلات</span><b class='num'>{money(D['exp'])}</b></div>"
            f"<div class='kpi'><span>العهد والسلف المخصومة</span><b class='num'>{money(D['ded'])}</b></div>"
            f"<div class='kpi'><span>المسدد في الفترة</span><b class='num'>{money(D['settled'])}</b></div>"
            f"<div class='kpi'><span>{drv_bal_label(D['close'])}</span><b class='num'>{money(abs(D['close']))}</b></div></div>")
    sd, d1 = D["sd"], D["d1"]
    note = (f"<p class='note'>* تتضمن هذه الفترة سجلات تمت تصفيتها حتى {esc(sd)}.</p>" if sd and d1 and d1 <= sd else "")
    summary = ("<div class='sum-wrap'><table class='sum'><tbody>" + driver_summary_rows(D) + "</tbody></table></div>")
    period = f"الفترة: <b>{esc(D['d1'] or 'البداية')}</b> إلى <b>{esc(D['d2'] or 'اليوم')}</b>"
    car_html = f"<span>رقم السيارة: <b>{esc(car)}</b></span>" if car else ""
    meta = (f"<div class='meta'><span>السيد / <b>{esc(name)}</b></span>{car_html}<span>{period}</span>"
            f"<span>التاريخ: <b>{datetime.date.today().isoformat()}</b></span></div>")
    bar_html = ("<div class='bar'><button class='btn' onclick='window.print()'>🖨 طباعة / حفظ PDF (A4)</button> "
                "<button class='btn sec' onclick='copyText()'>📋 نسخ النص</button></div>") if bar else ""
    return (f"<div class='sheet'>{bar_html}"
            f"<div class='head'><div class='brand'>{logo or logo_html()}<div><h1>{esc(APP_TITLE)}</h1>"
            f"<h2>كشف حساب السائق</h2></div></div></div>"
            f"{meta}{kpis}{note}{table}{summary}{sign or signature_html()}"
            f"<div class='doc-foot'>{esc(APP_TITLE)} — كشف / مستند رسمي مطبوع بنظام A4</div></div>")


def open_driver_statement(name, d1="", d2=""):
    D = driver_statement_data(name, d1, d2)
    if not D["rows"] and not D["sets"] and abs(D["opening"]) < 0.005:
        if not messagebox.askyesno("تنبيه", "لا توجد حركة لهذا السائق في الفترة المحددة.\nهل تريد طباعة الكشف رغم ذلك؟"):
            return
    save_open("driver_statement", doc_page("كشف حساب السائق", driver_sheet(D)))


def statement_page(party, name, d1="", d2="", auto_print=False):
    """صفحة كشف الحساب جاهزة للتحويل إلى PDF (سائق أو مكتب نقل)."""
    if party == "driver":
        return doc_page("كشف حساب السائق", driver_sheet(driver_statement_data(name, d1, d2)), auto_print)
    d1, d2 = resolve_period(party, name, d1, d2)
    return report_page("statement", name, d1, d2, party=party, auto_print=auto_print)


# ---------------- نص رسالة الواتساب ----------------
def client_message_text(r):
    party, who = "client", KIND_AR["client"]
    st = party_stats(party, r)
    sd = st["sd"]
    n = db.execute(f"SELECT COUNT(*) FROM trips WHERE {PARTY[party]['field']}=? AND trip_date>?",
                   (r["name"], sd)).fetchone()[0]
    lines = [f"السادة / {r['name']}", "تحية طيبة،",
             f"ملخص حسابكم لدى {APP_TITLE} حتى {datetime.date.today().isoformat()}:",
             f"- عدد الرحلات: {n}", f"- إجمالي النوالين: {money(st['fr'])} ج.م"]
    lines.append(f"- إجمالي المصاريف: {money(st['fe'])} ج.م")
    lines += [f"- إجمالي مستحقاتكم: {money(st['due'])} ج.م", f"- الواصل لكم (مبالغ وعهد): {money(st['paid'])} ج.م"]
    if st.get("old_transport"):
        lines.append(f"- حساب قديم للنقل (مضاف): {money(st['old_transport'])} ج.م")
    if st.get("old_broker"):
        lines.append(f"- حساب قديم للمستخلص (مخصوم): {money(st['old_broker'])} ج.م")
    if abs(st["opening"]) > 0.005:
        lines.append(f"- رصيد مرحّل من تصفية سابقة بتاريخ {sd}: " + (
            f"مستحق لكم {money(st['opening'])}" if st["opening"] > 0 else
            f"زائد لديكم {money(-st['opening'])}") + " ج.م")
    b = st["bal"]
    lines.append(f"- رصيد زائد لديكم يُخصم من مستحقاتكم القادمة: {money(-b)} ج.م\nشكراً لتعاملكم معنا." if b < 0 else
                 f"- المتبقي المستحق لكم: {money(b)} ج.م\nشكراً لتعاملكم معنا.")
    return "\n".join(lines)


def driver_message_text(r):
    st = driver_stats(r)
    car = f" (سيارة {r['car_no']})" if r.get("car_no") else ""
    lines = [f"السيد / {r['name']}{car}", "تحية طيبة،",
             f"ملخص حسابكم لدى {APP_TITLE} حتى {datetime.date.today().isoformat()}:",
             f"- عدد الرحلات: {st['n']}", f"- إجمالي الأجور: {money(st['wages'])} ج.م"]
    if st["expenses"]:
        lines.append(f"- مصاريف الرحلات: {money(st['expenses'])} ج.م")
    lines.append(f"- العهد والسلف المخصومة: {money(st['ded'])} ج.م")
    if abs(st["opening"]) > 0.005:
        lines.append(f"- رصيد مرحّل من تصفية سابقة بتاريخ {st['sd']}: " + (
            f"مستحق لك {money(st['opening'])}" if st["opening"] > 0 else f"عليك {money(-st['opening'])}") + " ج.م")
    b = st["net"]
    lines.append(f"- المتبقي المستحق لك: {money(b)} ج.م" if b > 0.005 else
                 f"- عليك للمكتب (يُخصم من مستحقاتك القادمة): {money(-b)} ج.م" if b < -0.005 else "- الحساب متزن")
    lines.append("شكراً لتعاملكم معنا.")
    return "\n".join(lines)


def party_message_text(party, r):
    return driver_message_text(r) if party == "driver" else client_message_text(r)


def do_report(tab, kind, party="client"):
    r = sel_row(tab)
    if not r:
        return
    p = ask_period(tab, f"{'فاتورة' if kind == 'invoice' else 'كشف حساب'} {KIND_AR[party]}: {r['name']}")
    if p is None:
        return
    d1, d2 = resolve_period(party, r["name"], *p)
    open_report(kind, r["name"], d1, d2, party=party)


def do_trip_invoice(tab):
    t = sel_row(tab)
    if not t:
        return
    if not t["client"]:
        return messagebox.showwarning("تنبيه", "هذه الرحلة بدون مكتب نقل")
    mine = next((x for x in client_calcs(t["client"]) if x[0]["id"] == t["id"]), (t, trip_calc(t)))
    open_report("invoice", t["client"], trips=[mine])


def do_message(tab, party="client"):
    r = sel_row(tab)
    if r:
        message_window(tab, party, r)


def message_window(parent, party, r):
    """إرسال كشف الحساب: رسالة نصية أو كشف PDF، إلى رقم الطرف المسجّل أو أي رقم آخر."""
    who, name = KIND_AR[party], r["name"]
    root = parent.winfo_toplevel()
    win = tk.Toplevel(root)
    win.title(f"إرسال كشف حساب {who} - {name}")
    win.transient(root)
    body = ttk.Frame(win, padding=16)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text=f"💬 إرسال كشف حساب {who}: {name}", font=FONT_H,
              foreground=PAL["primary"]).pack(anchor="e")

    row = ttk.Frame(body)
    row.pack(fill="x", pady=(10, 0))
    phone, d1v, d2v = tk.StringVar(value=r.get("phone") or ""), tk.StringVar(), tk.StringVar()
    ttk.Label(row, text="رقم الواتساب").pack(side="right", padx=(0, 6))
    ttk.Entry(row, textvariable=phone, width=20, justify="left").pack(side="right")
    ttk.Label(row, text="الفترة: من").pack(side="right", padx=(18, 6))
    ttk.Entry(row, textvariable=d1v, width=12, justify="center").pack(side="right")
    ttk.Label(row, text="إلى").pack(side="right", padx=6)
    ttk.Entry(row, textvariable=d2v, width=12, justify="center").pack(side="right")
    ttk.Label(body, text="الرقم يقبل أي صيغة: 01012345678 (مصر) أو دولي مثل +966501234567.   "
              "الفترة فارغة = من آخر تصفية حتى اليوم (للكشف PDF).", style="Muted.TLabel",
              wraplength=640, justify="right").pack(anchor="e", pady=(4, 8))

    box = tk.Text(body, width=64, height=13, font=("Tahoma", 11), wrap="word", relief="solid", bd=1,
                  padx=8, pady=6, highlightthickness=0)
    box.tag_configure("r", justify="right")
    box.insert("1.0", party_message_text(party, r), "r")
    box.pack(fill="both", expand=True)

    def number():
        n = wa_number(phone.get())
        if not 8 <= len(n) <= 15:
            messagebox.showwarning("تنبيه", "اكتب رقم واتساب صحيحاً (يمكنك كتابة أي رقم).", parent=win)
            return ""
        return n

    def period():
        a, b = d1v.get().strip(), d2v.get().strip()
        if not (_okdate(a) and _okdate(b)):
            messagebox.showerror("خطأ", "اكتب التاريخ بصيغة YYYY-MM-DD أو شهراً فقط YYYY-MM", parent=win)
            return None
        return resolve_period(party, name, a, b)

    def text():
        return box.get("1.0", "end").strip()

    def make_pdf():
        p = period()
        if p is None:
            return None
        win.config(cursor="watch")
        win.update_idletasks()
        dest = os.path.join(reports_dir("pdf"), f"كشف_{who}_{safe_name(name)}_{datetime.date.today():%Y%m%d}.pdf")
        try:
            ok = page_to_pdf(statement_page(party, name, *p), dest)
        finally:
            win.config(cursor="")
        return dest if ok else "", p

    def no_browser(p):
        save_open("statement", statement_page(party, name, *p, auto_print=True))
        messagebox.showwarning("تنبيه", "لم أجد Microsoft Edge أو Google Chrome لتحويل الكشف إلى PDF تلقائياً.\n"
                               "فُتح الكشف في المتصفح: اختر «حفظ بصيغة PDF» ثم أرفقه في واتساب.", parent=win)

    def send_text():
        n = number()
        if n:
            open_whatsapp(n, text())

    def send_pdf():
        n = number()
        if not n:
            return
        res = make_pdf()
        if res is None:
            return
        dest, p = res
        if not dest:
            no_browser(p)
            return open_whatsapp(n, text())
        copied = copy_file_to_clipboard(dest)
        open_whatsapp(n, text())
        if copied:
            messagebox.showinfo("جاهز للإرسال", "تم تجهيز كشف الحساب PDF ونسخه.\n\nفي محادثة واتساب التي فُتحت:\n"
                                "اضغط Ctrl+V ثم زر الإرسال.", parent=win)
        else:
            reveal_in_folder(dest)
            messagebox.showinfo("جاهز للإرسال", "تم حفظ كشف الحساب PDF وفتح مكانه.\n\nاسحب الملف إلى محادثة واتساب\n"
                                "(أو من زر المشبك 📎 ← مستند).", parent=win)

    def save_only():
        res = make_pdf()
        if res is None:
            return
        dest, p = res
        if dest:
            reveal_in_folder(dest)
        else:
            no_browser(p)

    def preview():
        p = period()
        if p is not None:
            open_report("statement", name, p[0], p[1], party=party)

    def copy():
        win.clipboard_clear()
        win.clipboard_append(text())
        messagebox.showinfo("تم", "تم نسخ الرسالة - الصقها في واتساب أو أي برنامج", parent=win)

    bar = ttk.Frame(body)
    bar.pack(fill="x", pady=(10, 0))
    for txt, fn, stl in (("📄 إرسال الكشف PDF عبر واتساب", send_pdf, "Accent.TButton"),
                         ("💬 الرسالة فقط", send_text, "Ok.TButton"),
                         ("🖨 معاينة / طباعة", preview, "TButton"),
                         ("📁 حفظ PDF فقط", save_only, "TButton"),
                         ("📋 نسخ الرسالة", copy, "TButton")):
        ttk.Button(bar, text=txt, command=fn, style=stl).pack(side="right", padx=3)
    ttk.Label(body, text="ملاحظة: واتساب لا يقبل إرفاق ملف تلقائياً من برنامج خارجي، لذلك يُنسخ الكشف PDF للحافظة "
              "ويُفتح واتساب برسالتك، وعليك فقط الضغط على Ctrl+V ثم إرسال.", style="Muted.TLabel",
              wraplength=640, justify="right").pack(anchor="e", pady=(8, 0))
    center_on(win, root)


# ---------------- كشوف حساب جميع السائقين / السيارات دفعة واحدة ----------------
def batch_window(root):
    win = tk.Toplevel(root)
    win.title("كشوف حساب جميع السائقين / السيارات")
    win.transient(root)
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"{min(960, sw - 60)}x{min(640, sh - 90)}")
    v1, v2, hide = tk.StringVar(), tk.StringVar(), tk.BooleanVar(value=True)
    data = {}

    head = ttk.Frame(win, padding=(14, 12, 14, 0))
    head.pack(fill="x")
    ttk.Label(head, text="🖨 كشوف حساب السائقين / السيارات دفعة واحدة", font=FONT_H,
              foreground=PAL["primary"]).pack(anchor="e")
    ttk.Label(head, text="اختر الفترة ثم حدّد السائقين. الفترة فارغة = لكل سائق من آخر تصفية له حتى اليوم.",
              style="Muted.TLabel").pack(anchor="e", pady=(2, 0))

    pr = ttk.Frame(win, padding=(14, 8))
    pr.pack(fill="x")
    ttk.Label(pr, text="من").pack(side="right", padx=(0, 4))
    ttk.Entry(pr, textvariable=v1, width=12, justify="center").pack(side="right")
    ttk.Label(pr, text="إلى").pack(side="right", padx=(12, 4))
    ttk.Entry(pr, textvariable=v2, width=12, justify="center").pack(side="right")

    def setp(a, b):
        v1.set(a)
        v2.set(b)
        load()
    for txt, fn in (("الشهر الحالي", lambda: setp(month_str(0), "")), ("الشهر الماضي", lambda: setp(month_str(1), "")),
                    ("من آخر تصفية", lambda: setp("", ""))):
        ttk.Button(pr, text=txt, command=fn).pack(side="right", padx=(8, 0))
    ttk.Checkbutton(pr, text="إخفاء من لا حركة ولا رصيد له", variable=hide, command=lambda: load()).pack(side="left")

    cols = ("name", "car", "phone", "n", "bal")
    names = {"name": "اسم السائق", "car": "رقم السيارة", "phone": "الهاتف", "n": "رحلات الفترة",
             "bal": "الرصيد نهاية الفترة"}
    box = ttk.Frame(win, padding=(14, 0))
    box.pack(fill="both", expand=True)
    tree = ttk.Treeview(box, columns=cols, show="headings", selectmode="extended",
                        displaycolumns=list(reversed(cols)))
    for c, w in zip(cols, (200, 110, 130, 100, 170)):
        tree.heading(c, text=names[c])
        tree.column(c, width=w, anchor="center")
    ys = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=ys.set)
    ys.pack(side="left", fill="y")
    tree.pack(side="right", fill="both", expand=True)
    tree.tag_configure("neg", foreground=PAL["danger"])
    tree.tag_configure("odd", background=PAL["zebra"])

    status = ttk.Label(win, text="", style="Info.TLabel")
    status.pack(fill="x", padx=14, pady=(8, 0))

    def get_period():
        a, b = v1.get().strip(), v2.get().strip()
        if not (_okdate(a) and _okdate(b)):
            messagebox.showerror("خطأ", "اكتب التاريخ بصيغة YYYY-MM-DD أو شهراً فقط YYYY-MM", parent=win)
            return None
        return a, b

    def load():
        p = get_period()
        if p is None:
            return
        win.config(cursor="watch")
        win.update_idletasks()
        tree.delete(*tree.get_children())
        data.clear()
        try:
            for r in db.execute("SELECT * FROM drivers ORDER BY name").fetchall():
                r = dict(r)
                name = (r["name"] or "").strip()
                if not name:
                    continue
                D = driver_statement_data(name, *p)
                idle = not D["rows"] and not D["sets"] and abs(D["opening"]) < 0.005 and abs(D["close"]) < 0.005
                if hide.get() and idle:
                    continue
                data[str(r["id"])] = r
                tg = ("odd",) if len(data) % 2 == 0 else ()
                if D["close"] < -0.005:
                    tg += ("neg",)
                tree.insert("", "end", iid=str(r["id"]), tags=tg,
                            values=(name, r["car_no"] or "", r["phone"] or "", len(D["rows"]), f"{D['close']:,.2f}"))
        finally:
            win.config(cursor="")
        tree.selection_set(tree.get_children())
        status.config(text=f"عدد السائقين المعروضين: {len(data)}   |   المحدد: {len(tree.selection())}")

    def picked():
        sel = [data[i] for i in tree.selection() if i in data]
        if not sel:
            messagebox.showinfo("تنبيه", "حدّد سائقاً واحداً على الأقل من القائمة", parent=win)
        return sel

    tree.bind("<<TreeviewSelect>>", lambda e: status.config(
        text=f"عدد السائقين المعروضين: {len(data)}   |   المحدد: {len(tree.selection())}"))
    win.bind("<Control-a>", lambda e: tree.selection_set(tree.get_children()))

    def print_all():
        sel, p = picked(), get_period()
        if not sel or p is None:
            return
        logo, sign = logo_html(), signature_html()
        sheets = "".join(driver_sheet(driver_statement_data(r["name"], *p), False, logo, sign) for r in sel)
        bar = (f"<div class='bar topbar'><button class='btn' onclick='window.print()'>"
               f"🖨 طباعة / حفظ PDF (A4) — {len(sel)} كشف في ملف واحد</button></div>")
        save_open("drivers_statements", doc_page("كشوف حسابات السائقين", bar + sheets))

    def save_each():
        sel, p = picked(), get_period()
        if not sel or p is None:
            return
        if not find_browser():
            return messagebox.showwarning(
                "تنبيه", "لم أجد Microsoft Edge أو Google Chrome لإنشاء ملفات PDF منفصلة.\n"
                "استخدم زر «طباعة الكل في ملف واحد» ثم اختر حفظ بصيغة PDF.", parent=win)
        folder = reports_dir("pdf", f"كشوف_السائقين_{datetime.date.today().isoformat()}")
        logo, sign = logo_html(), signature_html()
        done = fail = 0
        for i, r in enumerate(sel, 1):
            status.config(text=f"جاري إنشاء PDF ({i}/{len(sel)}): {r['name']} ...")
            win.update_idletasks()
            page = doc_page("كشف حساب السائق", driver_sheet(driver_statement_data(r["name"], *p), True, logo, sign), False)
            car = f"_{safe_name(r['car_no'])}" if r.get("car_no") else ""
            if page_to_pdf(page, os.path.join(folder, f"{safe_name(r['name'])}{car}.pdf")):
                done += 1
            else:
                fail += 1
        status.config(text=f"تم إنشاء {done} ملف PDF" + (f" (تعذّر {fail})" if fail else ""))
        open_folder(folder)

    def send_each():
        sel, p = picked(), get_period()
        if not sel or p is None:
            return
        if not find_browser():
            return messagebox.showwarning("تنبيه", "لم أجد Microsoft Edge أو Google Chrome لإنشاء ملف PDF.", parent=win)
        logo, sign = logo_html(), signature_html()
        skipped = []
        for i, r in enumerate(sel, 1):
            n = wa_number(r.get("phone"))
            if not 8 <= len(n) <= 15:
                skipped.append(r["name"])
                continue
            status.config(text=f"جاري تجهيز كشف ({i}/{len(sel)}): {r['name']} ...")
            win.update_idletasks()
            dest = os.path.join(reports_dir("pdf"), f"كشف_السائق_{safe_name(r['name'])}_{datetime.date.today():%Y%m%d}.pdf")
            page = doc_page("كشف حساب السائق", driver_sheet(driver_statement_data(r["name"], *p), True, logo, sign), False)
            if not page_to_pdf(page, dest):
                skipped.append(r["name"])
                continue
            copied = copy_file_to_clipboard(dest)
            open_whatsapp(n, driver_message_text(r))
            if not copied:
                reveal_in_folder(dest)
            msg = (f"السائق: {r['name']}  ({i}/{len(sel)})\n\nفي واتساب: اضغط Ctrl+V ثم إرسال." if copied else
                   f"السائق: {r['name']}  ({i}/{len(sel)})\n\nاسحب ملف PDF الظاهر إلى محادثة واتساب ثم أرسل.")
            if not messagebox.askokcancel("إرسال الكشف", msg + "\n\nاضغط «موافق» بعد الإرسال للانتقال للسائق التالي،\n"
                                          "أو «إلغاء» للإيقاف.", parent=win):
                break
        status.config(text="انتهى الإرسال" + (f"   |   تم تخطي (بدون رقم أو تعذّر PDF): {'، '.join(skipped)}" if skipped else ""))

    bar = ttk.Frame(win, padding=(14, 10))
    bar.pack(fill="x")
    for txt, fn, stl in (("🖨 طباعة الكل في ملف واحد", print_all, "Accent.TButton"),
                         ("📁 حفظ كل كشف PDF منفصل", save_each, "TButton"),
                         ("💬 إرسال واتساب للمحدد", send_each, "Ok.TButton"),
                         ("تحديد الكل", lambda: tree.selection_set(tree.get_children()), "TButton"),
                         ("إلغاء التحديد", lambda: tree.selection_remove(tree.selection()), "TButton")):
        ttk.Button(bar, text=txt, command=fn, style=stl).pack(side="right", padx=3)
    ttk.Button(bar, text="🔄 تحديث", command=load).pack(side="left")
    load()
    center_on(win, root)


# ---------------- النسخ الاحتياطي والاسترجاع ----------------
KEEP_DAILY, KEEP_WEEKLY, KEEP_MONTHLY = 14, 8, 12          # عدد النسخ المحفوظة (الأقدم يُحذف تلقائياً)
backup_error = ""


def make_backup(path):
    if not path.endswith(".dbx"):           # نسخة عادية غير مشفّرة
        dst = sqlite3.connect(path)
        try:
            db.backup(dst)
        finally:
            dst.close()
        return
    if not SESSION["pw"]:
        raise RuntimeError("لا توجد كلمة مرور لتشفير النسخة")
    fd, tmp = tempfile.mkstemp(suffix=".db")    # الملف المؤقت في مجلد النظام وليس على الفلاش
    os.close(fd)
    try:
        dst = sqlite3.connect(tmp)
        try:
            db.backup(dst)
        finally:
            dst.close()
        with open(tmp, "rb") as f:
            blob = encrypt_bytes(f.read(), SESSION["pw"])
        with open(path + ".part", "wb") as f:
            f.write(blob)
        os.replace(path + ".part", path)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def backup_dir():
    d = get_setting("backup_dir")
    return d if d and os.path.isdir(d) else None


def prune(d, kind, keep):
    files = sorted(f for f in os.listdir(d) if f.startswith(f"office_{kind}_") and f.endswith((".db", ".dbx")))
    for f in files[:-keep]:
        try:
            os.remove(os.path.join(d, f))
        except OSError:
            pass


def auto_backup():
    """يعمل النسخة الأسبوعية/الشهرية عند استحقاقها. يرجع قائمة بما تم عمله."""
    global backup_error
    backup_error, done = "", []
    d = backup_dir()
    if not d:
        return done
    today = datetime.date.today()
    y, w, _ = today.isocalendar()
    wk, mo = f"{y}-W{w:02d}", f"{today:%Y-%m}"
    dy = f"{today:%Y-%m-%d}"
    try:
        if get_setting("last_daily") != dy:
            make_backup(os.path.join(d, f"office_daily_{dy}.dbx"))
            set_setting("last_daily", dy)
            prune(d, "daily", KEEP_DAILY)
            done.append("اليومية")
        if get_setting("last_weekly") != wk:
            make_backup(os.path.join(d, f"office_weekly_{wk}.dbx"))
            set_setting("last_weekly", wk)
            prune(d, "weekly", KEEP_WEEKLY)
            done.append("الأسبوعية")
        if get_setting("last_monthly") != mo:
            make_backup(os.path.join(d, f"office_monthly_{mo}.dbx"))
            set_setting("last_monthly", mo)
            prune(d, "monthly", KEEP_MONTHLY)
            done.append("الشهرية")
    except Exception as e:
        backup_error = str(e)
    return done


def backup_status():
    if not get_setting("backup_dir"):
        return "⚠ لم يتم تحديد مجلد النسخ الاحتياطي"
    if not backup_dir():
        return "⚠ مجلد النسخ غير متاح (هل الفلاش متصل؟)"
    if backup_error:
        return "⚠ فشل النسخ: " + backup_error
    return (f"✅ آخر نسخة يومية: {get_setting('last_daily') or '-'}  |  أسبوعية: {get_setting('last_weekly') or '-'}"
            f"  |  شهرية: {get_setting('last_monthly') or '-'}")


def backup_window(root, status_lbl):
    win = tk.Toplevel(root)
    win.title("النسخ الاحتياطي")
    info = ttk.Label(win, justify="right", wraplength=460)
    info.pack(padx=14, pady=12)

    def refresh():
        info.config(text=f"مجلد النسخ: {get_setting('backup_dir') or 'غير محدد'}\n{backup_status()}\n"
                         f"(نسخ مشفّرة: يومية وأسبوعية وشهرية وعند إغلاق البرنامج. يحتفظ بآخر "
                         f"{KEEP_WEEKLY} أسبوعية و{KEEP_MONTHLY} شهرية)")
        status_lbl.config(text=backup_status())

    def pick():
        d = filedialog.askdirectory(parent=win, title="اختر مجلد النسخ الاحتياطي (مثل الفلاش)")
        if d:
            set_setting("backup_dir", d)
            done = auto_backup()
            refresh()
            messagebox.showinfo("تم", "تم حفظ المجلد" + (f" وعمل النسخة {' و'.join(done)}" if done else ""),
                                parent=win)

    def now():
        d = backup_dir()
        if not d:
            return messagebox.showwarning("تنبيه", "اختر مجلد النسخ الاحتياطي أولاً", parent=win)
        try:
            p = os.path.join(d, f"office_manual_{datetime.datetime.now():%Y%m%d_%H%M%S}.dbx")
            make_backup(p)
            messagebox.showinfo("تم", "تم حفظ النسخة:\n" + p, parent=win)
        except Exception as e:
            messagebox.showerror("خطأ", str(e), parent=win)

    def restore():
        f = filedialog.askopenfilename(parent=win, title="اختر ملف نسخة احتياطية",
                                       initialdir=get_setting("backup_dir") or None,
                                       filetypes=[("Backup", "*.dbx *.db")])
        if not f:
            return
        src = None
        try:
            src = open_backup(f, win)
            ok = src.execute("SELECT 1 FROM sqlite_master WHERE name='trips'").fetchone()
        except sqlite3.Error:
            ok = None
        if not ok:
            if src:
                src.close()
            return messagebox.showerror("خطأ", "تعذر فتح الملف: كلمة مرور النسخة خاطئة أو الملف غير صالح", parent=win)
        if not messagebox.askyesno("تأكيد الاسترجاع",
                                   "سيتم استبدال كل البيانات الحالية ببيانات هذه النسخة.\n"
                                   "(يُحفظ نسخة من بياناتك الحالية أولاً بجوار البرنامج)\nهل تريد المتابعة؟",
                                   parent=win):
            src.close()
            return
        make_backup(os.path.join(APP_DIR, f"office_before_restore_{datetime.datetime.now():%Y%m%d_%H%M%S}.dbx"))
        src.backup(db)
        src.close()
        messagebox.showinfo("تم", "تم الاسترجاع. سيُغلق البرنامج - افتحه من جديد.", parent=win)
        root.destroy()

    bar = ttk.Frame(win)
    bar.pack(pady=(0, 12))
    ttk.Button(bar, text="📁 اختيار مجلد النسخ", command=pick).pack(side="right", padx=4)
    ttk.Button(bar, text="💾 نسخة الآن", command=now).pack(side="right", padx=4)
    ttk.Button(bar, text="♻️ استرجاع نسخة", command=restore).pack(side="right", padx=4)
    refresh()


# ---------------- الإدخال عن بُعد من جهاز ثانٍ (صفحة ويب بنفس كلمة المرور) ----------------
WEB_PORT = 8080
web = {"server": None, "sessions": set(), "fails": {}, "changed": False}
WCSS = """body{font-family:Tahoma,Arial,sans-serif;margin:0;background:#f3f6fb;color:#1b2a41}
.w{max-width:560px;margin:auto;padding:14px} h1{font-size:19px;text-align:center;color:#1f3a68}
.card{background:#fff;border-radius:10px;padding:10px 12px;margin:12px 0;box-shadow:0 1px 4px #0002}
label{display:block;margin:8px 0 2px;font-size:14px}
input,select{width:100%;box-sizing:border-box;padding:10px;font-size:16px;border:1px solid #9ab;border-radius:6px}
button{width:100%;padding:12px;margin-top:12px;font-size:17px;background:#1f3a68;color:#fff;border:0;border-radius:8px}
.ok{background:#dff5e1;padding:8px;border-radius:6px;text-align:center}
.err{background:#fde2e2;padding:8px;border-radius:6px;text-align:center}
summary{font-size:16px;font-weight:bold;padding:8px 0} table{width:100%;border-collapse:collapse;font-size:13px}
td,th{border-bottom:1px solid #ddd;padding:4px;text-align:center}"""
WSPEC = {   # الجدول: (حقول نصية، حقول رقمية، حقول مطلوبة، بادئة الكود)
    "trips": (["trip_date", "agency", "client", "importer", "cert", "container", "route", "size",
               "bol", "driver", "phone", "status"], ["trip_expenses", "advances"], ("trip_date", "client", "route", "size"), "T-"),
    "payments": (["client", "pay_type", "pay_date", "note"], ["amount"], ("client", "pay_date"), None),
    "fees": (["cert", "other_note"], [k for k, _ in FEES], ("cert",), None)}


def wconn():
    c = sqlite3.connect(DB_FILE, timeout=10)
    c.row_factory = sqlite3.Row
    return c


def wget(c, k):
    r = c.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
    return r[0] if r else ""


def wpage(body):
    return ("<!DOCTYPE html><html dir='rtl' lang='ar'><head><meta charset='utf-8'>"
            "<meta name='viewport' content='width=device-width,initial-scale=1'>"
            f"<title>{esc(APP_TITLE)}</title><style>{WCSS}</style></head><body><div class='w'>"
            f"<h1>{esc(APP_TITLE)}</h1>{body}</div></body></html>").encode("utf-8")


def wf(k, label, kind="text", opts=(), req=False, val=""):
    r = " required" if req else ""
    if kind == "select":
        inp = f"<select name='{k}'{r}>" + "".join(f"<option>{esc(x)}</option>" for x in opts) + "</select>"
    elif kind == "list":
        inp = (f"<input name='{k}' list='dl_{k}' autocomplete='off'{r}><datalist id='dl_{k}'>" +
               "".join(f"<option value='{esc(x)}'>" for x in opts) + "</datalist>")
    elif kind == "num":
        inp = f"<input type='number' step='any' inputmode='decimal' name='{k}'>"
    elif kind == "date":
        inp = f"<input type='date' name='{k}' value='{val}'{r}>"
    else:
        inp = f"<input name='{k}'{r}>"
    return f"<label>{label}{' *' if req else ''}</label>{inp}"


def web_home(msg=""):
    c = wconn()
    try:
        names = lambda sql: [r[0] for r in c.execute(sql) if r[0]]
        clients = names("SELECT DISTINCT name FROM clients ORDER BY name")
        drivers = c.execute("SELECT name, phone FROM drivers WHERE name<>'' ORDER BY name").fetchall()
        routes_ = sorted(set(names("SELECT DISTINCT route FROM client_tariff")) |
                         set(names("SELECT DISTINCT route FROM fleet_tariff")))
        certs = names("SELECT DISTINCT cert FROM fees ORDER BY cert")
        trips_ = c.execute("SELECT trip_date, client, container, route FROM trips ORDER BY id DESC LIMIT 8").fetchall()
        pays_ = c.execute("SELECT pay_date, client, amount FROM payments ORDER BY id DESC LIMIT 8").fetchall()
    finally:
        c.close()
    today = datetime.date.today().isoformat()
    phones = json.dumps({d[0]: d[1] for d in drivers}).replace("<", "\\u003c")
    trip = (wf("trip_date", "تاريخ الرحلة", "date", req=True, val=today) + wf("agency", "اسم التوكيل") +
            wf("client", "مكتب النقل", "list", clients, True) + wf("importer", "الشركة المستوردة") +
            wf("cert", "رقم الشهادة", "list", certs) + wf("container", "رقم الحاوية") +
            wf("route", "خط السير", "list", routes_, True) + wf("size", "المقاس", "select", SIZES, True) +
            wf("bol", "رقم البوليصة") + wf("driver", "اسم السائق", "list", [d[0] for d in drivers]) +
            wf("phone", "هاتف السائق") + wf("trip_expenses", "مصاريف الرحلة (للسائق)", "num") +
            wf("advances", "سُلف ومصاريف إضافية", "num") +
            wf("status", "حالة الرحلة", "select", STATUSES))
    pay = (wf("client", "مكتب النقل", "list", clients, True) + wf("pay_type", "النوع", "select", ["مبلغ", "عهدة"]) +
           wf("pay_date", "تاريخ الواصل", "date", req=True, val=today) +
           wf("amount", "المبلغ / العهدة الواصلة", "num") + wf("note", "ملاحظات"))
    fee = (wf("cert", "رقم الشهادة", req=True) + "".join(wf(k, l, "num") for k, l in FEES)
           + wf("other_note", "ملحوظة المصاريف الإضافية"))

    def card(title, kind, inner):
        return (f"<div class='card'><details><summary>{title}</summary><form method='post' action='/add/{kind}'>"
                f"{inner}<button>حفظ</button></form></details></div>")

    def rows(data):
        return "".join("<tr>" + "".join(f"<td>{esc(x)}</td>" for x in r) + "</tr>" for r in data)

    return wpage(msg + card("➕ رحلة جديدة", "trips", trip) + card("💰 مبلغ / عهدة واصلة لمكتب نقل", "payments", pay) +
                 card("📋 مصاريف شهادة", "fees", fee) +
                 f"<div class='card'><b>آخر الرحلات</b><table>{rows(trips_)}</table></div>"
                 f"<div class='card'><b>آخر الدفعات</b><table>{rows(pays_)}</table></div>"
                 f"<script>var P={phones};var d=document.querySelector(\"[name=driver]\");"
                 "d.addEventListener('input',function(){var p=P[d.value];if(p)"
                 "document.querySelector(\"[name=phone]\").value=p;});</script>")


class WebHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def out(self, body, code=200):
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def go(self, to, cookie=None):
        self.send_response(303)
        self.send_header("Location", to)
        if cookie:
            self.send_header("Set-Cookie", cookie)
        self.end_headers()

    def authed(self):
        m = http.cookies.SimpleCookie(self.headers.get("Cookie", "")).get("sid")
        return bool(m and m.value in web["sessions"])

    def login_page(self, err=""):
        e = f"<div class='err'>{err}</div>" if err else ""
        self.out(wpage(f"<div class='card'>{e}<form method='post' action='/login'>"
                       "<label>كلمة المرور</label><input type='password' name='pw' autofocus>"
                       "<button>دخول</button></form></div>"))

    def do_GET(self):
        if not self.authed():
            return self.login_page()
        q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        msg = ""
        if "ok" in q:
            msg = "<div class='ok'>✅ تم الحفظ</div>"
        elif q.get("err") == ["3"]:
            msg = "<div class='err'>⚠ لا يمكن إغلاق الرحلة من هنا، اختر حالة أخرى وأغلقها من البرنامج الرئيسي</div>"
        elif "err" in q:
            msg = "<div class='err'>⚠ تأكد من الحقول المطلوبة والأرقام</div>"
        self.out(web_home(msg))

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > 100000:
            return self.out(b"too big", 413)
        raw = self.rfile.read(n).decode("utf-8", "replace")
        data = {k: v[0] for k, v in urllib.parse.parse_qs(raw, keep_blank_values=True).items()}
        path = self.path.split("?")[0]
        if path == "/login":
            return self.do_login(data)
        if not self.authed():
            return self.go("/")
        if path.startswith("/add/") and path[5:] in WSPEC:
            return self.do_add(path[5:], data)
        self.go("/")

    def do_login(self, data):
        ip = self.client_address[0]
        if web["fails"].get(ip, (0, 0))[1] > time.time():
            return self.login_page("محاولات كثيرة. حاول بعد 5 دقائق")
        c = wconn()
        try:
            salt, h = wget(c, "pw_salt"), wget(c, "pw_hash")
        finally:
            c.close()
        if h and hmac.compare_digest(hash_pw(data.get("pw", ""), salt), h):
            web["fails"].pop(ip, None)
            sid = secrets.token_hex(24)
            web["sessions"].add(sid)
            return self.go("/", f"sid={sid}; HttpOnly; SameSite=Strict; Path=/")
        cnt = web["fails"].get(ip, (0, 0))[0] + 1
        web["fails"][ip] = (0, time.time() + 300) if cnt >= 5 else (cnt, 0)
        self.login_page("كلمة المرور غير صحيحة")

    def do_add(self, kind, data):
        txt, nums, req, prefix = WSPEC[kind]
        if any(not data.get(k, "").strip() for k in req):
            return self.go("/?err=1")
        row = {k: data.get(k, "").strip() for k in txt}
        if kind == "trips" and row.get("status") == CLOSED:
            return self.go("/?err=3")            # الإغلاق يتم من البرنامج الرئيسي بعد مراجعة السعر والمصاريف
        for k in nums:
            try:
                row[k] = float((data.get(k) or "0").replace(",", ""))
            except ValueError:
                return self.go("/?err=2")
        c = wconn()
        try:
            ks = list(row)
            cur = c.execute(f"INSERT INTO {kind} ({','.join(ks)}) VALUES ({','.join('?' * len(ks))})",
                            [row[k] for k in ks])
            if prefix:
                c.execute(f"UPDATE {kind} SET code=? WHERE id=?", (f"{prefix}{cur.lastrowid:04d}", cur.lastrowid))
            audit("إضافة", kind, summ(row), f"الجهاز الثاني ({self.client_address[0]})", c)
            if kind == "trips":
                sync_parties(c, row, f"الجهاز الثاني ({self.client_address[0]})")
        finally:
            c.close()
        web["changed"] = True            # ليحدّث البرنامج الرئيسي جدوله
        self.go("/?ok=1")


def web_start():
    if web["server"]:
        return True
    try:
        srv = http.server.ThreadingHTTPServer(("0.0.0.0", WEB_PORT), WebHandler)
    except OSError as e:
        return str(e)
    web["server"] = srv
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return True


def web_stop():
    srv = web["server"]
    if srv:
        srv.shutdown()
        srv.server_close()
        web["server"] = None
        web["sessions"].clear()


def remote_window(root):
    win = tk.Toplevel(root)
    win.title("الدخول عن بُعد")
    lbl = ttk.Label(win, justify="right", wraplength=500)
    lbl.pack(padx=14, pady=12)
    btn = ttk.Button(win)

    def refresh():
        on = web["server"] is not None
        try:
            ips = [i for i in socket.gethostbyname_ex(socket.gethostname())[2] if not i.startswith("127.")]
        except OSError:
            ips = []
        ts = [i for i in ips if i.startswith("100.")]
        loc = [i for i in ips if not i.startswith("100.")]
        t = "الحالة: " + ("✅ يعمل" if on else "⛔ متوقف") + "\n"
        if on:
            t += "داخل المكتب (نفس الواي فاي): " + "   ".join(f"http://{i}:{WEB_PORT}" for i in loc) + "\n"
            t += ("خارج المكتب (عبر Tailscale): " + "   ".join(f"http://{i}:{WEB_PORT}" for i in ts)
                  if ts else "خارج المكتب: ثبّت برنامج Tailscale (مجاني) على هذا الجهاز وعلى جهازك الثاني "
                             "وسجّل فيهما بنفس الحساب، ثم أعد فتح هذه النافذة.")
            t += "\nيجب أن يبقى هذا البرنامج مفتوحاً والجهاز شغّالاً. كلمة المرور هي كلمة مرور البرنامج نفسها."
        else:
            t += "اضغط «تشغيل» ليتمكن جهازك الثاني من إضافة البيانات."
        lbl.config(text=t)
        btn.config(text="⛔ إيقاف" if on else "▶ تشغيل")

    def toggle():
        if web["server"]:
            web_stop()
            set_setting("web_on", "0")
        else:
            r = web_start()
            if r is not True:
                return messagebox.showerror("خطأ", f"تعذر التشغيل: {r}", parent=win)
            set_setting("web_on", "1")
        refresh()

    btn.config(command=toggle)
    btn.pack(pady=(0, 12))
    refresh()


# ---------------- تشفير النسخ الاحتياطية (AES-بديل: BLAKE2 CTR + HMAC، بدون مكتبات خارجية) ----------------
MAGIC = b"AZB1"
SESSION = {"pw": None}          # كلمة المرور الحالية (في الذاكرة فقط) تُستخدم لتشفير النسخ
ASK = object()


def _keys(pw, salt):
    k = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, 300000, 64)
    return k[:32], k[32:]


def _stream_xor(data, key, nonce):
    out = bytearray()
    for off in range(0, len(data), 65536):
        chunk = data[off:off + 65536]
        n = len(chunk)
        ks = b"".join(hashlib.blake2b(nonce + (off // 64 + i).to_bytes(8, "big"), key=key,
                                      digest_size=64).digest() for i in range((n + 63) // 64))
        out += (int.from_bytes(chunk, "big") ^ int.from_bytes(ks[:n], "big")).to_bytes(n, "big")
    return bytes(out)


def encrypt_bytes(data, pw):
    salt, nonce = secrets.token_bytes(16), secrets.token_bytes(16)
    ek, mk = _keys(pw, salt)
    body = MAGIC + salt + nonce + _stream_xor(data, ek, nonce)
    return body + hmac.new(mk, body, "sha256").digest()


def decrypt_bytes(blob, pw):
    if blob[:4] != MAGIC or len(blob) < 68:
        raise ValueError("ملف غير صالح")
    salt, nonce = blob[4:20], blob[20:36]
    ek, mk = _keys(pw, salt)
    if not hmac.compare_digest(hmac.new(mk, blob[:-32], "sha256").digest(), blob[-32:]):
        raise ValueError("كلمة المرور خاطئة أو الملف تالف")
    return _stream_xor(blob[36:-32], ek, nonce)


def open_backup(f, parent):
    """يفتح ملف نسخة (.db عادي أو .dbx مشفّر) ويرجع اتصال sqlite."""
    if not f.lower().endswith(".dbx"):
        return sqlite3.connect(f)
    with open(f, "rb") as fh:
        blob = fh.read()
    data = None
    for pw in (SESSION["pw"], ASK):
        if pw is ASK:
            pw = simpledialog.askstring(APP_TITLE, "أدخل كلمة المرور التي كانت مستخدمة وقت عمل هذه النسخة:",
                                        show="*", parent=parent)
        if not pw:
            continue
        try:
            data = decrypt_bytes(blob, pw)
            break
        except ValueError:
            pass
    if data is None:
        raise sqlite3.Error("decrypt")
    fd, tmp = tempfile.mkstemp(suffix=".db")
    os.close(fd)
    try:
        with open(tmp, "wb") as fh:
            fh.write(data)
        disk, mem = sqlite3.connect(tmp), sqlite3.connect(":memory:")
        disk.backup(mem)
        disk.close()
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    return mem


# ---------------- سجل النشاط ----------------
TABLE_AR = {"trips": "سجل الرحلات", "fees": "مصاريف الشهادات", "client_tariff": "أسعار مكاتب النقل",
            "fleet_tariff": "أسعار السيارات", "drivers": "حسابات السيارات", "clients": "تصفية حسابات مكاتب النقل",
            "payments": "المبالغ والعهد الواصلة لمكاتب النقل", "settlements": "تصفية الحسابات",
            }


def audit(action, table, detail, source="الجهاز الرئيسي", conn=None):
    c = conn or db
    c.execute("INSERT INTO audit (ts, source, action, tbl, detail) VALUES (?,?,?,?,?)",
              (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), source, action,
               TABLE_AR.get(table, table), str(detail)[:300]))
    c.commit()


def summ(d):
    return "، ".join(f"{k}={v}" for k, v in d.items() if k != "id" and v not in ("", None, 0, 0.0))


def audit_window(root):
    win = tk.Toplevel(root)
    win.title("سجل النشاط (آخر 500 عملية)")
    win.geometry("980x500")
    cols = ("ts", "source", "action", "tbl", "detail")
    heads = {"ts": "الوقت", "source": "المصدر", "action": "العملية", "tbl": "الجدول", "detail": "التفاصيل"}
    tree = ttk.Treeview(win, columns=cols, show="headings", displaycolumns=list(reversed(cols)))
    for k, w in zip(cols, (140, 170, 70, 120, 420)):
        tree.heading(k, text=heads[k])
        tree.column(k, width=w, anchor="center")
    sb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    sb.pack(side="left", fill="y")
    tree.pack(side="right", fill="both", expand=True)
    for r in db.execute("SELECT * FROM audit ORDER BY id DESC LIMIT 500"):
        tree.insert("", "end", values=[r[k] for k in cols])


def close_backup():
    d = backup_dir()
    if d:
        try:
            make_backup(os.path.join(d, "office_last_close.dbx"))
        except Exception:
            pass


def fill_phone(tab, key):
    if key == "driver":
        r = db.execute("SELECT phone FROM drivers WHERE name=? LIMIT 1",
                       (tab.vars["driver"].get(),)).fetchone()
        if r:
            tab.vars["phone"].set(r[0])


# ---------------- ملف الشهادات (كل نوالين ومصاريف الشهادة في فاتورة واحدة) ----------------
CERT = {}


def all_certs():
    rows = db.execute("SELECT TRIM(cert) c FROM trips WHERE TRIM(COALESCE(cert,''))<>'' UNION "
                      "SELECT TRIM(cert) FROM fees WHERE TRIM(COALESCE(cert,''))<>'' ORDER BY 1")
    return [r[0] for r in rows]


def cert_data(cert):
    """يجمع كل رحلات الشهادة ونوالينها مجمّعة (العدد × المقاس + الوجهة + السعر) ثم مصاريف الشهادة بالتفصيل."""
    cert = (cert or "").strip()
    trips, groups, missing = [], {}, 0
    for r in db.execute("SELECT * FROM trips WHERE TRIM(cert)=? ORDER BY trip_date, id", (cert,)):
        t = dict(r)
        c = db.execute("SELECT price FROM client_tariff WHERE client=? AND route=? AND size=? LIMIT 1",
                       (t["client"], t["route"], t["size"])).fetchone() if t["client"] else None
        fr = num(c[0]) if c else 0.0
        if not c:
            missing += 1
        trips.append((t, fr, c is not None))
        key = (t["route"] or "", str(t["size"] or ""), fr)
        g = groups.setdefault(key, {"route": key[0], "size": key[1], "price": fr, "n": 0, "total": 0.0})
        g["n"] += 1
        g["total"] += fr
    fr_row = db.execute("SELECT * FROM fees WHERE TRIM(cert)=? ORDER BY id LIMIT 1", (cert,)).fetchone()
    note = (fr_row["other_note"] or "").strip() if fr_row and "other_note" in fr_row.keys() else ""
    items = [((f"{l} ({note})" if k == "other" and note else l), num(fr_row[k]))
             for k, l in FEES if fr_row and num(fr_row[k])]
    freight = sum(g["total"] for g in groups.values())
    fees_total = sum(a for _, a in items)

    def uniq(key):
        out = []
        for t, _f, _p in trips:
            v = (t.get(key) or "").strip()
            if v and v not in out:
                out.append(v)
        return out
    return {"cert": cert, "trips": trips, "groups": list(groups.values()), "missing": missing,
            "freight": freight, "items": items, "fees": fees_total, "total": freight + fees_total,
            "clients": uniq("client"), "importers": uniq("importer"), "has_fees": fr_row is not None}


def cert_summaries():
    """نولون ومصاريف وعدد رحلات كل شهادة دفعة واحدة (سريع للقوائم)."""
    tariff = {}
    for r in db.execute("SELECT client, route, size, price FROM client_tariff ORDER BY rowid"):
        tariff.setdefault((r[0], r[1], str(r[2])), num(r[3]))
    fee = {}
    for r in db.execute(f"SELECT TRIM(cert) c, {FEE_SUM} FROM fees ORDER BY id"):
        fee.setdefault(r[0], num(r[1]))
    out = {}
    for t in db.execute("SELECT * FROM trips WHERE TRIM(COALESCE(cert,''))<>'' ORDER BY trip_date, id"):
        c = (t["cert"] or "").strip()
        o = out.setdefault(c, {"freight": 0.0, "n": 0, "clients": [], "missing": 0})
        o["n"] += 1
        price = tariff.get((t["client"], t["route"], str(t["size"]))) if t["client"] else None
        if price is None:
            o["missing"] += 1
        else:
            o["freight"] += price
        cl = (t["client"] or "").strip()
        if cl and cl not in o["clients"]:
            o["clients"].append(cl)
    for c in list(fee):
        out.setdefault(c, {"freight": 0.0, "n": 0, "clients": [], "missing": 0})
    for c, o in out.items():
        o["fees"] = fee.get(c, 0.0)
        o["total"] = o["freight"] + o["fees"]
    return out


CERT_CSS = """
*{box-sizing:border-box}
body{font-family:Tahoma,Arial,sans-serif;margin:0;padding:20px 26px;color:#1f2937;font-size:13px;
-webkit-print-color-adjust:exact;print-color-adjust:exact}
.bar{margin-bottom:12px}
.btn{padding:8px 18px;font-size:15px;margin-left:6px;cursor:pointer}
.head{display:flex;align-items:center;gap:16px;padding-bottom:12px;border-bottom:3px solid #1e3a5f;margin-bottom:14px}
.head img{max-height:84px;max-width:210px}
.head .t h1{margin:0;font-size:21px;color:#1e3a5f}
.head .t p{margin:3px 0 0;color:#6b7280;font-size:12px}
.badge{margin-inline-start:auto;text-align:center;border:2px solid #1e3a5f;border-radius:8px;padding:6px 20px}
.badge b{display:block;font-size:18px;color:#1e3a5f}
.badge span{font-size:12px;color:#6b7280}
.info{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin-bottom:14px}
.c{background:#f3f6fb;border:1px solid #d6deeb;border-radius:6px;padding:7px 10px}
.c span{display:block;font-size:11px;color:#6b7280;margin-bottom:2px}
.c b{font-size:13.5px}
h3{margin:14px 0 6px;font-size:14px;color:#1e3a5f;border-right:4px solid #1e3a5f;padding-right:8px}
table{width:100%;border-collapse:collapse;margin-bottom:8px}
th{background:#1e3a5f;color:#fff;padding:7px 6px;font-weight:600;font-size:12.5px}
td{padding:6px;border-bottom:1px solid #d9dfe8;text-align:center}
tbody tr:nth-child(even) td{background:#f8fafc}
tr{page-break-inside:avoid}
.tot td{background:#e5ecf6!important;font-weight:bold;border-top:2px solid #1e3a5f}
.cols{display:flex;gap:18px;align-items:flex-start;margin-top:4px}
.cols>*{flex:1}
.sum td{padding:8px 12px}
.sum td:first-child{text-align:right}
.sum td:last-child{text-align:left;font-weight:bold}
.grand td{background:#1e3a5f!important;color:#fff;font-size:16px;font-weight:bold;border:0}
.sign{display:flex;justify-content:space-between;margin-top:46px}
.sign span{border-top:1px solid #6b7280;padding-top:6px;min-width:190px;text-align:center}
.foot{text-align:center;color:#6b7280;font-size:11.5px;margin-top:22px;border-top:1px dashed #cbd5e1;padding-top:8px}
.sheet{max-width:210mm;margin:0 auto}@media print{.bar{display:none}body{padding:0}.sheet{max-width:none;margin:0}}
@page{size:A4;margin:11mm}
"""


def cert_invoice_page(d, inv_no, auto_print=True):
    """فاتورة الشهادة: لا تظهر فيها إلا الأقسام والأعمدة التي بها بيانات ومبالغ."""
    sizes = {}
    for t, _f, _ok in d["trips"]:
        sz = str(t["size"] or "").strip()
        sizes[sz] = sizes.get(sz, 0) + 1
    boxes = " + ".join(f"{n} × {esc(z)}" for z, n in sizes.items() if z)
    cards = [("مكتب النقل", esc("، ".join(d["clients"]))), ("الشركة المستوردة", esc("، ".join(d["importers"]))),
             ("رقم الشهادة", esc(d["cert"])), ("عدد الحاويات", f"{len(d['trips'])}  ({boxes})" if boxes else
                                                 str(len(d["trips"]) or "")),
             ("تاريخ الفاتورة", datetime.date.today().isoformat())]
    info = "".join(f"<div class='c'><span>{l}</span><b>{v}</b></div>" for l, v in cards if v)

    groups = [g for g in d["groups"] if g["total"]]                      # البنود التي لها مبلغ فقط
    fr_tbl = ""
    if groups:
        rows = "".join(f"<tr><td>{i}</td><td>{g['n']} × {esc(g['size'])}</td><td>{esc(g['route'])}</td>"
                       f"<td>{money(g['price'])}</td><td>{money(g['total'])}</td></tr>"
                       for i, g in enumerate(groups, 1))
        fr_tbl = ("<h3>النوالين</h3><table><thead><tr><th>م</th><th>العدد × المقاس</th><th>الوجهة</th>"
                  f"<th>سعر النولون</th><th>الإجمالي</th></tr></thead><tbody>{rows}</tbody>"
                  f"<tfoot><tr class='tot'><td colspan='4'>إجمالي النولون</td><td>{money(d['freight'])}</td></tr>"
                  "</tfoot></table>")

    fe_tbl = ""
    if d["items"]:
        rows = "".join(f"<tr><td>{esc(l)}</td><td>{money(a)}</td></tr>" for l, a in d["items"])
        fe_tbl = ("<table><thead><tr><th>بند مصاريف الشهادة</th><th>المبلغ</th></tr></thead>"
                  f"<tbody>{rows}</tbody><tfoot><tr class='tot'><td>إجمالي المصاريف</td>"
                  f"<td>{money(d['fees'])}</td></tr></tfoot></table>")
    srows = ""
    if d["freight"]:
        srows += f"<tr><td>إجمالي النولون</td><td>{money(d['freight'])}</td></tr>"
    if d["fees"]:
        srows += f"<tr><td>إجمالي مصاريف الشهادة</td><td>{money(d['fees'])}</td></tr>"
    srows += f"<tr class='grand'><td>إجمالي الفاتورة (ج.م)</td><td>{money(d['total'])}</td></tr>"
    summ_tbl = f"<table class='sum'><tbody>{srows}</tbody></table>"
    mid = (f"<h3>مصاريف الشهادة</h3><div class='cols'>{fe_tbl}{summ_tbl}</div>" if fe_tbl
           else f"<div class='cols'><div></div>{summ_tbl}</div>")

    cand = [("التاريخ", lambda t, f, ok: t["trip_date"]), ("رقم الحاوية", lambda t, f, ok: t["container"]),
            ("المقاس", lambda t, f, ok: t["size"]), ("الوجهة", lambda t, f, ok: t["route"]),
            ("رقم البوليصة", lambda t, f, ok: t["bol"]),
            ("النولون", lambda t, f, ok: money(f) if f else "")]
    used = [(h, fn) for h, fn in cand if any(str(fn(*x) or "").strip() for x in d["trips"])]   # الأعمدة المملوءة فقط
    tr_tbl = ""
    if d["trips"] and used:
        head = "".join(f"<th>{h}</th>" for h in ["م"] + [h for h, _ in used])
        rows = "".join("<tr>" + f"<td>{i}</td>" + "".join(f"<td>{esc(fn(*x))}</td>" for _h, fn in used) + "</tr>"
                       for i, x in enumerate(d["trips"], 1))
        tr_tbl = f"<h3>تفاصيل الرحلات</h3><table><thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table>"

    return (f"<!DOCTYPE html><html dir='rtl' lang='ar'><head><meta charset='utf-8'>"
            f"<title>فاتورة شهادة {esc(d['cert'])}</title><style>{CERT_CSS}{SIGN_CSS}</style></head>"
            f"<body {_ONLOAD if auto_print else ''}>"
            f"<div class='bar'><button class='btn' onclick='window.print()'>🖨 طباعة / حفظ PDF</button>"
            f"<button class='btn' onclick='copyText()'>📋 نسخ النص</button></div>"
            f"<div class='head'>{logo_html()}<div class='t'><h1>{esc(APP_TITLE)}</h1>"
            f"<p>فاتورة مصاريف وشحن شهادة</p></div>"
            f"<div class='badge'><span>رقم الفاتورة</span><b>{inv_no:05d}</b></div></div>"
            f"<div class='info'>{info}</div>{fr_tbl}{mid}{tr_tbl}"
            f"{signature_html()}"
            f"<div class='foot'>شكراً لتعاملكم معنا</div><script>{COPY_JS}</script></body></html>")


def month_of(v):
    v = str(v or "")[:7]
    return v if len(v) == 7 and v[:4].isdigit() and v[4] == "-" and v[5:].isdigit() else ""


def cert_first_dates():
    """تاريخ أول رحلة لكل شهادة (الشهادة تتبع الشهر الذي بدأت فيه). شهادة بلا رحلات = None."""
    first = {}
    for r in db.execute("SELECT TRIM(cert) c, MIN(trip_date) d FROM trips "
                        "WHERE TRIM(COALESCE(cert,''))<>'' GROUP BY TRIM(cert)"):
        first[r["c"]] = r["d"]
    for c in all_certs():
        first.setdefault(c, None)
    return first


class CertTab(ttk.Frame):
    CUR, ALL = Tab.CUR, Tab.ALL

    def __init__(self, nb):
        super().__init__(nb)
        self.cur, self.first, self.busy = None, {}, False
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=8, pady=6)
        ttk.Label(bar, text="رقم الشهادة (اكتبه أو اختره):").pack(side="right")
        self.var = tk.StringVar()
        self.box = ttk.Combobox(bar, textvariable=self.var, width=26, justify="right")
        self.box.pack(side="right", padx=4)
        self.box.bind("<<ComboboxSelected>>", lambda e: self.show())
        self.box.bind("<Return>", lambda e: self.show())
        self.box.bind("<KeyRelease>", self.filter_list)
        ttk.Button(bar, text="🔎 عرض", command=self.show).pack(side="right", padx=3)
        ttk.Button(bar, text="🖨 طباعة فاتورة الشهادة", command=self.print_invoice).pack(side="right", padx=3)
        self.month = tk.StringVar(value=self.CUR)
        self.mbox = ttk.Combobox(bar, textvariable=self.month, width=22, justify="right", state="readonly")
        self.mbox.pack(side="left", padx=(3, 14))
        self.mbox.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())
        ttk.Label(bar, text="📅 الشهر / الأرشيف:").pack(side="left")

        fl = ttk.LabelFrame(self, text="شهادات الشهر المحدد (اضغط على شهادة لعرض فاتورتها)")
        fl.pack(fill="x", padx=8, pady=2)
        self.t_list = self.make_tree(fl, [("cert", "رقم الشهادة", 110), ("client", "مكتب النقل", 150),
                                          ("n", "عدد الرحلات", 80), ("date", "تاريخ أول رحلة", 100),
                                          ("freight", "النولون", 100), ("fees", "المصاريف", 100),
                                          ("total", "إجمالي الفاتورة", 110)], 5)
        self.t_list.bind("<<TreeviewSelect>>", self.pick)
        self.linfo = ttk.Label(self, text="", font=("Tahoma", 10, "bold"))
        self.linfo.pack(fill="x", padx=10, pady=2)

        self.head = ttk.Label(self, text="\n\n", font=("Tahoma", 10, "bold"), justify="right")
        self.head.pack(fill="x", padx=10, pady=2)

        mid = ttk.Frame(self)
        mid.pack(fill="x", padx=8, pady=2)
        f1 = ttk.LabelFrame(mid, text="النوالين")
        f1.pack(side="right", fill="both", expand=True, padx=3)
        self.t_fr = self.make_tree(f1, [("desc", "العدد × المقاس", 110), ("route", "الوجهة", 150),
                                        ("price", "سعر النولون", 100), ("total", "الإجمالي", 110)], 4)
        f2 = ttk.LabelFrame(mid, text="مصاريف الشهادة بالتفصيل")
        f2.pack(side="left", fill="both", expand=True, padx=3)
        self.t_fe = self.make_tree(f2, [("item", "البند", 200), ("amount", "المبلغ", 120)], 4)

        self.total = ttk.Label(self, text="", font=("Tahoma", 13, "bold"), justify="center")
        self.total.pack(fill="x", padx=10, pady=4)

        f3 = ttk.LabelFrame(self, text="تفاصيل الرحلات")
        f3.pack(fill="both", expand=True, padx=8, pady=2)
        self.t_tr = self.make_tree(f3, [("n", "م", 40), ("date", "التاريخ", 100), ("client", "مكتب النقل", 150),
                                        ("importer", "الشركة المستوردة", 150), ("container", "رقم الحاوية", 120),
                                        ("size", "المقاس", 60), ("route", "الوجهة", 130),
                                        ("driver", "السائق", 120), ("freight", "النولون", 90)], 4)

    def make_tree(self, parent, cols, height):
        keys = [k for k, _, _ in cols]
        box = ttk.Frame(parent)
        box.pack(fill="both", expand=True, padx=4, pady=4)
        tree = ttk.Treeview(box, columns=keys, show="headings", selectmode="browse", height=height,
                            displaycolumns=list(reversed(keys)))
        for k, h, w in cols:
            tree.heading(k, text=h)
            tree.column(k, width=w, anchor="center", stretch=True)
        tree.tag_configure("tot", font=("Tahoma", 10, "bold"), background="#eeeeee")
        tree.tag_configure("warn", foreground="#b00020")
        ys = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=ys.set)
        ys.pack(side="left", fill="y")
        tree.pack(side="right", fill="both", expand=True)
        return tree

    # -- الشهر والأرشيف (نفس منطق سجل الرحلات) --
    def today_m(self):
        return datetime.date.today().strftime("%Y-%m")

    def month_values(self):
        old = {month_of(d) for d in self.first.values() if d}
        return [f"{self.CUR} ({self.today_m()})", self.ALL] + sorted((m for m in old if m and m != self.today_m()),
                                                                      reverse=True)

    def want(self):
        sel = self.month.get()
        return self.today_m() if sel.startswith(self.CUR) else None if sel == self.ALL else sel

    def month_certs(self):
        want, out = self.want(), []
        for c, d in self.first.items():
            m = month_of(d)
            if want is None or (m == want if d else want == self.today_m()):
                out.append(c)
        return sorted(out, key=lambda c: (self.first[c] or "9999-99-99", c))

    def refresh_list(self):
        self.first = cert_first_dates()
        vals = self.month_values()
        self.mbox["values"] = vals
        if self.month.get().startswith(self.CUR):
            self.month.set(vals[0])
        certs = self.month_certs()
        self.box["values"] = certs
        self.busy = True
        self.t_list.delete(*self.t_list.get_children())
        tf = tfe = tt = 0.0
        summ = cert_summaries()
        for c in certs:
            d = summ.get(c) or {"freight": 0.0, "fees": 0.0, "total": 0.0, "n": 0, "clients": [], "missing": 0}
            tf, tfe, tt = tf + d["freight"], tfe + d["fees"], tt + d["total"]
            self.t_list.insert("", "end", iid=c, values=(
                c, "، ".join(d["clients"]), d["n"], self.first[c] or "", money(d["freight"]),
                money(d["fees"]), money(d["total"])), tags=("warn",) if d["missing"] else ())
        if self.cur and self.t_list.exists(self.cur):
            self.t_list.selection_set(self.cur)
            self.t_list.see(self.cur)
        self.update_idletasks()
        self.busy = False
        self.linfo.config(text=f"{self.month.get()}     |     عدد الشهادات: {len(certs)}     |     النولون: "
                               f"{money(tf)}     |     المصاريف: {money(tfe)}     |     الإجمالي: {money(tt)}")

    def goto(self, cert):
        """اعرض الشهر الذي تتبعه الشهادة حتى لا تختفي من القائمة."""
        if self.month.get() == self.ALL:
            return
        d = self.first.get(cert) or cert_first_dates().get(cert)
        m = month_of(d) if d else self.today_m()
        if m != self.want():
            self.month.set(self.CUR if m == self.today_m() else m)
            self.refresh_list()

    def pick(self, e=None):
        if self.busy:
            return
        sel = self.t_list.selection()
        if sel and sel[0] != self.cur:
            self.var.set(sel[0])
            self.show(cert=sel[0], jump=False)

    def filter_list(self, e):
        if e.keysym in ("Return", "Up", "Down", "Left", "Right", "Tab", "Escape"):
            return
        t = self.var.get().strip()
        allc = all_certs()
        self.box["values"] = [c for c in allc if t in c] if t else self.month_certs()

    def refresh(self):
        self.refresh_list()
        if self.cur:
            self.show(quiet=True, jump=False)

    def resolve(self, quiet=False):
        t = self.var.get().strip()
        allc = list(self.first) or all_certs()
        if t and t not in allc:
            allc = all_certs()
        if not t:
            if not quiet:
                messagebox.showinfo("تنبيه", "اكتب رقم الشهادة أو اختره من القائمة")
            return None
        if t in allc:
            return t
        m = [c for c in allc if t in c]
        if len(m) == 1:
            self.var.set(m[0])
            return m[0]
        if not quiet:
            if m:
                self.box["values"] = m
                messagebox.showinfo("تنبيه", f"يوجد {len(m)} شهادات تطابق البحث، اختر الشهادة من القائمة")
            else:
                messagebox.showinfo("تنبيه", "لا توجد شهادة بهذا الرقم")
        return None

    def show(self, quiet=False, jump=True, cert=None):
        cert = cert or self.resolve(quiet)
        if not cert:
            return
        self.cur = cert
        if jump:
            self.goto(cert)
        if self.t_list.exists(cert):
            if tuple(self.t_list.selection()) != (cert,):
                self.t_list.selection_set(cert)
            self.t_list.see(cert)
        elif self.t_list.selection():
            self.t_list.selection_remove(self.t_list.selection())
        d = cert_data(cert)
        for t in (self.t_fr, self.t_fe, self.t_tr):
            t.delete(*t.get_children())
        for g in d["groups"]:
            self.t_fr.insert("", "end", values=(f"{g['n']} × {g['size']}", g["route"],
                                                money(g["price"]), money(g["total"])),
                             tags=("" if g["price"] else "warn",))
        if d["groups"]:
            self.t_fr.insert("", "end", values=("", "إجمالي النولون", "", money(d["freight"])), tags=("tot",))
        for l, a in d["items"]:
            self.t_fe.insert("", "end", values=(l, money(a)))
        if d["items"]:
            self.t_fe.insert("", "end", values=("إجمالي المصاريف", money(d["fees"])), tags=("tot",))
        for i, (t, fr, ok) in enumerate(d["trips"], 1):
            self.t_tr.insert("", "end", values=(i, t["trip_date"], t["client"], t["importer"], t["container"],
                                                t["size"], t["route"], t["driver"],
                                                money(fr) if ok else "بدون سعر"),
                             tags=("" if ok else "warn",))
        info = f"الشهادة: {cert}     |     عدد الرحلات: {len(d['trips'])}"
        if d["clients"]:
            info += "     |     مكتب النقل: " + "، ".join(d["clients"])
        if d["importers"]:
            info += "     |     الشركة: " + "، ".join(d["importers"])
        if d["missing"]:
            info += f"\n⚠ {d['missing']} رحلة بدون سعر في «أسعار مكاتب النقل» (النولون محسوب صفر)"
        if not d["has_fees"]:
            info += "\n⚠ لا توجد مصاريف مسجلة لهذه الشهادة في «مصاريف الشهادات»"
        self.head.config(text=info + "\n" * (2 - info.count("\n")))
        self.total.config(text=f"إجمالي النولون {money(d['freight'])}   +   مصاريف الشهادة {money(d['fees'])}"
                               f"   =   إجمالي الفاتورة {money(d['total'])} ج.م")

    def print_invoice(self):
        cert = self.resolve()
        if not cert:
            return
        d = cert_data(cert)
        if not d["trips"] and not d["items"]:
            return messagebox.showinfo("تنبيه", "لا توجد بيانات لهذه الشهادة")
        if d["missing"] and not messagebox.askyesno(
                "تنبيه", f"يوجد {d['missing']} رحلة بدون سعر نولون، ولن يظهر لها مبلغ في الفاتورة.\n"
                         "هل تريد الطباعة رغم ذلك؟"):
            return
        n = int(get_setting("inv_no", "0")) + 1
        set_setting("inv_no", str(n))
        folder = os.path.join(APP_DIR, "reports")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"cert_{re.sub(r'[^0-9A-Za-z_-]', '_', cert)}_{datetime.datetime.now():%Y%m%d_%H%M%S}.html")
        with open(path, "w", encoding="utf-8") as f:
            f.write(cert_invoice_page(d, n))
        webbrowser.open(pathlib.Path(path).as_uri())


def do_open_cert(tab):
    r = sel_row(tab)
    if not r:
        return
    cert = (r["cert"] or "").strip()
    if not cert:
        return messagebox.showinfo("تنبيه", "هذه الرحلة لا تحمل رقم شهادة")
    ct = CERT["tab"]
    ct.var.set(cert)
    CERT["nb"].select(ct)
    ct.show()


def remain_text(kind, rem):
    who = KIND_AR[kind]
    if abs(rem) < 0.005:
        return "تمت التسوية كاملة — لا يوجد رصيد مرحّل"
    return (f"يبقى مستحقاً {lam(who)} {money(rem)} ويُضاف إلى حسابه في الفترة التالية" if rem > 0 else
            f"يبقى على {who} {money(-rem)} للمكتب ويُخصم من مستحقاته في الفترة التالية")


def bal_dir(kind, b):
    who = KIND_AR[kind]
    if abs(b) < 0.005:
        return "متزن"
    return f"مستحق {lam(who)}" if b > 0 else f"على {who} للمكتب"


def save_open(prefix, page):
    folder = os.path.join(APP_DIR, "reports")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"{prefix}_{datetime.datetime.now():%Y%m%d_%H%M%S}.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)
    webbrowser.open(pathlib.Path(path).as_uri())


_ONLOAD = "onload='setTimeout(function(){window.print()},500)'"


def settle_labels(kind):
    """(إجمالي المستحق، إجمالي المسدد، الرصيد، المبلغ المسوّى) لمحضر التصفية."""
    if kind == "client":
        return ("إجمالي مستحقات مكتب النقل (نولون + مصاريف شهادات)", "إجمالي الواصل له (مبالغ وعهد + تصفيات سابقة)",
                "الرصيد قبل التصفية", "المبلغ المدفوع لمكتب النقل عند التصفية")
    return ("إجمالي مستحقات السائق (نولون + مصاريف رحلات)", "إجمالي المخصوم (عهد وسلف) + المدفوع سابقاً",
            "الرصيد قبل التصفية", "المبلغ المدفوع للسائق عند التصفية")


def settlement_report(r):
    """محضر تصفية حساب للطباعة، وعليه توقيع المحاسب."""
    save_open("settlement", settlement_page(r))


def settlement_page(r, auto_print=True):
    kind = r["kind"]
    who = KIND_AR[kind]
    labels = settle_labels(kind)
    rows = (f"<tr><td>{labels[0]}</td><td>{money(r['due'])}</td></tr>"
            f"<tr><td>{labels[1]}</td><td>{money(r['paid'])}</td></tr>"
            f"<tr class='tot'><td>{labels[2]} ({bal_dir(kind, r['balance'])})</td><td>{money(abs(r['balance']))}</td></tr>"
            f"<tr><td>{labels[3]}</td><td>{money(abs(r['paid_now']))}</td></tr>"
            f"<tr class='grand'><td>{remain_text(kind, r['remaining'])}</td><td>{money(abs(r['remaining']))}</td></tr>")
    cards = "".join(f"<div class='c'><span>{l}</span><b>{esc(v)}</b></div>" for l, v in
                    ((who, r["name"]), ("تاريخ التصفية", r["settle_date"]), ("وقت التسجيل", r["created"])))
    cards = "".join(f"<div class='kpi'><span>{l}</span><b>{esc(v)}</b></div>" for l, v in
                    ((who, r["name"]), ("تاريخ التصفية", r["settle_date"]), ("وقت التسجيل", r["created"])))
    page = (f"<!DOCTYPE html><html dir='rtl' lang='ar'><head><meta charset='utf-8'>"
            f"<title>محضر تصفية حساب</title><style>{CSS}{SIGN_CSS}</style></head>"
            f"<body {_ONLOAD if auto_print else ''}>"
            f"<div class='sheet'>"
            f"<div class='bar'><button class='btn' onclick='window.print()'>🖨 طباعة / حفظ PDF (A4)</button></div>"
            f"<div class='head'><div class='brand'>{logo_html()}<div><h1>{esc(APP_TITLE)}</h1><h2>محضر تصفية حساب {who}</h2></div></div>"
            f"<div class='doc-tag'><span>تاريخ التصفية</span><b>{esc(r['settle_date'])}</b></div></div>"
            f"<div class='kpis'>{cards}</div><table class='sum' style='width:100%'><tbody>{rows}</tbody></table>"
            f"<p class='note'>* كل ما سُجّل حتى تاريخ التصفية يُعدّ «تمت التصفية»، والرصيد المتبقي يُرحَّل إلى بداية الفترة التالية.</p>"
            f"{signature_html()}<div class='doc-foot'>{esc(APP_TITLE)} — محضر تصفية رسمي مطبوع بنظام A4</div></div></body></html>")
    return page


def settle_prompt(kind, d, due, paid, bal):
    who = KIND_AR[kind]
    lb = settle_labels(kind)
    head = f"{lb[0]} حتى {d}: {money(due)}\n{lb[1]}: {money(paid)}\n"
    ask = (f"المستحق {lam(who)}: {money(bal)}\nاكتب المبلغ الذي دُفع له الآن (كما هو = تسوية كاملة):" if bal > 0.005 else
           f"على {who} للمكتب: {money(-bal)} (ما وصله يزيد عن مستحقاته)\nاكتب المبلغ الذي سدّده الآن (كما هو = تسوية كاملة):"
           if bal < -0.005 else "الحساب متزن، لا يوجد مبلغ مستحق.\nاكتب 0 للمتابعة:")
    return head, ask


def do_settle(tab, kind):
    """تصفية حساب مكتب نقل / سائق عند أي تاريخ: كل ما قبله «تمت التصفية» وما تبقّى يُرحَّل."""
    r = sel_row(tab)
    if not r:
        return
    name, root, who = r["name"], tab.winfo_toplevel(), KIND_AR[kind]
    today, last = datetime.date.today().isoformat(), last_settle_date(kind, name)
    d = simpledialog.askstring(
        "تصفية الحساب", f"تصفية حساب {who}: {name}\n" + (f"(آخر تصفية بتاريخ {last})\n" if last else "") +
        "\nتاريخ التصفية (YYYY-MM-DD)\nكل ما سُجّل حتى هذا التاريخ يصبح «تمت التصفية»:",
        initialvalue=today, parent=root)
    if d is None:
        return
    d = d.strip()
    try:
        datetime.date.fromisoformat(d)
    except ValueError:
        return messagebox.showerror("خطأ", "اكتب التاريخ بصيغة YYYY-MM-DD مثل 2026-11-30", parent=root)
    if d > today:
        return messagebox.showwarning("تنبيه", "لا يمكن التصفية بتاريخ مستقبلي", parent=root)
    if last and d < last:
        return messagebox.showwarning("تنبيه", f"توجد تصفية أحدث بتاريخ {last}، اختر تاريخاً بعده أو مثله", parent=root)
    due, paid, bal = balance_at(kind, name, d)
    head, ask = settle_prompt(kind, d, due, paid, bal)
    ans = simpledialog.askstring("مبلغ التسوية", head + ask,
                                 initialvalue=f"{abs(bal):.2f}" if abs(bal) > 0.005 else "0", parent=root)
    if ans is None:
        return
    try:
        amt = float(ans.replace(",", "").strip() or "0")
    except ValueError:
        return messagebox.showerror("خطأ", "القيمة المدخلة ليست رقماً", parent=root)
    if amt < 0:
        return messagebox.showerror("خطأ", "لا يمكن أن يكون المبلغ سالباً", parent=root)
    paid_now = -amt if bal < -0.005 else amt          # سالب إذا سدّد الطرف ما عليه للمكتب
    rem = bal - paid_now
    if not messagebox.askyesno("تأكيد تصفية الحساب",
                               f"تصفية حساب {who}: {name} بتاريخ {d}\n\n"
                               f"الرصيد قبل التصفية ({bal_dir(kind, bal)}): {money(abs(bal))}\n"
                               f"{settle_labels(kind)[3]}: {money(amt)}\n"
                               f"{remain_text(kind, rem)}\n\nهل تريد اعتماد التصفية؟", parent=root):
        return
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cur = db.execute("INSERT INTO settlements (kind, name, settle_date, due, paid, balance, paid_now, remaining, created)"
                     " VALUES (?,?,?,?,?,?,?,?,?)", (kind, name, d, due, paid, bal, paid_now, rem, now))
    db.commit()
    audit("تصفية حساب", "settlements", f"{who}={name}، تاريخ={d}، رصيد={money(bal)}، مسوّى={money(paid_now)}، متبقي={money(rem)}")
    for t in TABS:
        t.refresh()
    if messagebox.askyesno("تمت التصفية", "تم تسجيل تصفية الحساب بنجاح.\nهل تريد طباعة محضر التصفية الآن؟", parent=root):
        settlement_report(dict(db.execute("SELECT * FROM settlements WHERE id=?", (cur.lastrowid,)).fetchone()))
LOGO_B64 = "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"


def init_db():
    """تهيئة قاعدة البيانات وإنشاء جميع الجداول المطلوبة."""
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS settings (
            k TEXT PRIMARY KEY,
            v TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS trips (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT DEFAULT '',
            trip_date TEXT DEFAULT '',
            agency TEXT DEFAULT '',
            client TEXT DEFAULT '',
            importer TEXT DEFAULT '',
            cert TEXT DEFAULT '',
            container TEXT DEFAULT '',
            route TEXT DEFAULT '',
            size TEXT DEFAULT '',
            bol TEXT DEFAULT '',
            driver TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            trip_expenses REAL DEFAULT 0,
            advances REAL DEFAULT 0,
            status TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS fees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cert TEXT DEFAULT '',
            cartat REAL DEFAULT 0,
            sharayeh REAL DEFAULT 0,
            mawazin REAL DEFAULT 0,
            estmara REAL DEFAULT 0,
            efraj REAL DEFAULT 0,
            xray_car REAL DEFAULT 0,
            xray_inv REAL DEFAULT 0,
            bayata REAL DEFAULT 0,
            mofrqat REAL DEFAULT 0,
            takhsis REAL DEFAULT 0,
            ta3tiq REAL DEFAULT 0,
            molhaq REAL DEFAULT 0,
            other REAL DEFAULT 0,
            other_note TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS client_tariff (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client TEXT DEFAULT '',
            route TEXT DEFAULT '',
            size TEXT DEFAULT '',
            price REAL DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS fleet_tariff (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            route TEXT DEFAULT '',
            size TEXT DEFAULT '',
            wage REAL DEFAULT 0,
            custody REAL DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS clients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT DEFAULT '',
            name TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            old_transport REAL DEFAULT 0,
            old_broker REAL DEFAULT 0,
            notes TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS drivers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT DEFAULT '',
            name TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            car_no TEXT DEFAULT '',
            notes TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client TEXT DEFAULT '',
            pay_type TEXT DEFAULT 'مبلغ',
            pay_date TEXT DEFAULT '',
            amount REAL DEFAULT 0,
            note TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS settlements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kind TEXT DEFAULT '',
            name TEXT DEFAULT '',
            settle_date TEXT DEFAULT '',
            due REAL DEFAULT 0,
            paid REAL DEFAULT 0,
            balance REAL DEFAULT 0,
            paid_now REAL DEFAULT 0,
            remaining REAL DEFAULT 0,
            created TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS audit (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts TEXT DEFAULT '',
            source TEXT DEFAULT '',
            action TEXT DEFAULT '',
            tbl TEXT DEFAULT '',
            detail TEXT DEFAULT ''
        );
    """)
    for ix in ("trips(client, trip_date)", "trips(driver, trip_date)", "trips(cert)", "fees(cert)",
               "client_tariff(client, route, size)", "fleet_tariff(route, size)",
               "payments(client, pay_date)", "settlements(kind, name, settle_date)"):
        try:                                     # فهارس لتسريع الحسابات (تُتجاهل إن كانت قاعدة بيانات قديمة تنقصها أعمدة)
            conn.execute(f"CREATE INDEX IF NOT EXISTS ix_{re.sub(r'[^a-z_]+', '_', ix).strip('_')} ON {ix}")
        except sqlite3.Error:
            pass
    conn.commit()
    return conn


_CACHE = {}


def _cached(fn):
    """يحفظ نتيجة حساب الصف أثناء تحديث الجدول فقط، فلا تُحسب الرحلة الواحدة مرة لكل عمود."""
    def wrap(r):
        if not _CACHE.get("on"):
            return fn(r)
        k = (fn.__name__, r["id"])
        if k not in _CACHE:
            _CACHE[k] = fn(r)
        return _CACHE[k]
    return wrap


@_cached
def _driver_row_calc(r):
    st = driver_stats(r)
    return {"cur_n": st["n"], "wages": st["wages"], "expenses": st["expenses"],
            "ded": st["ded"], "opening": st["opening"], "net": st["net"],
            "sd": st["sd"] or ""}


@_cached
def _client_row_calc(r):
    st = client_stats(r)
    return {"cur_n": st["n"], "fr": st["fr"], "fe": st["fe"], "due": st["due"],
            "paid": st["paid"], "opening": st["opening"], "bal": st["bal"],
            "sd": st["sd"] or ""}


@_cached
def _trip_calc_cols(r):
    c = trip_view(r)
    return {"freight": c["freight"], "fees": c["fees"], "total": c["total"],
            "wage": c["wage"], "custody": c["custody"], "net": c["net"],
            "settled_tag": settled_label(r, "trips")}


def main():
    global db
    db = init_db()
    sync_all_parties()

    if os.name == "nt":                          # نص حاد وواضح على الشاشات عالية الدقة
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    root.title(APP_TITLE)
    apply_theme(root)
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    w, h = min(1380, sw - 60), min(840, sh - 90)
    root.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 2 - 20)}")
    root.minsize(1000, 600)

    enable_copy(root)

    if not login(root):
        root.destroy()
        return

    auto_backup()
    if get_setting("web_on") == "1":
        web_start()

    top_bar = ttk.Frame(root, style="Top.TFrame", padding=(16, 10))
    top_bar.pack(fill="x")
    ttk.Label(top_bar, text="🏢  " + APP_TITLE, style="TopTitle.TLabel").pack(side="right")

    status_lbl = ttk.Label(top_bar, text=backup_status(), style="Top.TLabel")
    status_lbl.pack(side="left", padx=(8, 12))

    for txt, fn in (("↩ تراجع", lambda: undo_last(root)),
                    ("💾 النسخ الاحتياطي", lambda: backup_window(root, status_lbl)),
                    ("🌐 الدخول عن بُعد", lambda: remote_window(root)),
                    ("📜 سجل النشاط", lambda: audit_window(root)),
                    ("🖼 شعار المكتب", lambda: choose_logo(root)),
                    ("🔑 تغيير كلمة المرور", lambda: change_password(root))):
        ttk.Button(top_bar, text=txt, style="Top.TButton", command=fn).pack(side="left", padx=3)

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=10, pady=(8, 8))
    CERT["nb"] = nb

    t_trips = Tab(
        nb, "trips",
        fields=[
            ("code", "الكود", "auto"),
            ("trip_date", "التاريخ", "date"),
            ("agency", "اسم التوكيل", "text"),
            ("client", "مكتب النقل", "combo"),
            ("importer", "الشركة المستوردة", "text"),
            ("cert", "رقم الشهادة", "combo"),
            ("container", "رقم الحاوية", "text"),
            ("route", "خط السير", "combo"),
            ("size", "المقاس", "combo"),
            ("bol", "رقم البوليصة", "text"),
            ("driver", "اسم السائق", "combo"),
            ("phone", "هاتف السائق", "text"),
            ("trip_expenses", "مصاريف الرحلة", "num"),
            ("advances", "سُلف / إضافات", "num"),
            ("status", "الحالة", "combo"),
        ],
        computed=[
            ("freight", "النولون", lambda r: _trip_calc_cols(r)["freight"]),
            ("fees", "مصاريف الشهادة", lambda r: _trip_calc_cols(r)["fees"]),
            ("total", "إجمالي العميل", lambda r: _trip_calc_cols(r)["total"]),
            ("wage", "أجرة السائق", lambda r: _trip_calc_cols(r)["wage"]),
            ("custody", "العهدة", lambda r: _trip_calc_cols(r)["custody"]),
            ("net", "صافي السائق", lambda r: _trip_calc_cols(r)["net"]),
            ("settled_tag", "حالة التصفية", lambda r: _trip_calc_cols(r)["settled_tag"]),
        ],
        prefix="T-",
        required=("trip_date", "client", "route", "size"),
        combos={
            "client": lambda: col("clients", "name"),
            "cert": all_certs,
            "route": routes,
            "size": SIZES,
            "driver": lambda: col("drivers", "name"),
            "status": STATUSES,
        },
        sums=("freight", "fees", "total", "wage", "trip_expenses", "advances", "net"),
        on_pick=fill_phone,
        month_field="trip_date",
        status_field="status",
        extra=[
            ("🧾 فاتورة رحلة", do_trip_invoice),
            ("📄 ملف الشهادة", do_open_cert),
        ],
    )
    nb.add(t_trips, text="🚛 سجل الرحلات")

    t_cert = CertTab(nb)
    CERT["tab"] = t_cert
    nb.add(t_cert, text="📑 ملف الشهادات")

    fee_fields = [("cert", "رقم الشهادة", "text")] + [(k, lbl, "num") for k, lbl in FEES] + [
        ("other_note", "ملاحظة المصاريف الأخرى", "text")
    ]
    t_fees = Tab(
        nb, "fees",
        fields=fee_fields,
        required=("cert",),
        sums=[k for k, _ in FEES],
    )
    nb.add(t_fees, text="🧾 مصاريف الشهادات")

    t_clients = Tab(
        nb, "clients",
        fields=[
            ("code", "الكود", "auto"),
            ("name", "اسم مكتب النقل", "text"),
            ("phone", "رقم الهاتف", "text"),
            ("old_transport", "حساب قديم للنقل", "num"),
            ("old_broker", "حساب قديم للمستخلص", "num"),
            ("notes", "ملاحظات", "text"),
        ],
        computed=[
            ("cur_n", "رحلات الفترة", lambda r: _client_row_calc(r)["cur_n"]),
            ("fr", "النوالين", lambda r: _client_row_calc(r)["fr"]),
            ("fe", "مصاريف الشهادات", lambda r: _client_row_calc(r)["fe"]),
            ("due", "إجمالي المستحق", lambda r: _client_row_calc(r)["due"]),
            ("paid", "الواصل", lambda r: _client_row_calc(r)["paid"]),
            ("opening", "رصيد مرحّل", lambda r: _client_row_calc(r)["opening"]),
            ("bal", "الرصيد الحالي", lambda r: _client_row_calc(r)["bal"]),
            ("sd", "آخر تصفية", lambda r: _client_row_calc(r)["sd"]),
        ],
        prefix="K-",
        required=("name",),
        sums=("fr", "fe", "old_transport", "old_broker", "due", "paid", "opening", "bal"),
        extra=[
            ("🧾 فاتورة فترة", lambda tab: do_report(tab, "invoice", "client")),
            ("📊 كشف حساب", lambda tab: do_report(tab, "statement", "client")),
            ("💬 رسالة / واتساب", lambda tab: do_message(tab, "client")),
            ("⚖️ تصفية حساب", lambda tab: do_settle(tab, "client")),
        ],
    )
    nb.add(t_clients, text="🏢 مكاتب النقل")

    t_pays = Tab(
        nb, "payments",
        fields=[
            ("client", "مكتب النقل", "combo"),
            ("pay_type", "النوع", "combo"),
            ("pay_date", "تاريخ الواصل", "date"),
            ("amount", "المبلغ", "num"),
            ("note", "ملاحظات", "text"),
        ],
        required=("client", "pay_date", "amount"),
        combos={
            "client": lambda: col("clients", "name"),
            "pay_type": ["مبلغ", "عهدة"],
        },
        sums=("amount",),
        month_field="pay_date",
    )
    nb.add(t_pays, text="💰 الواصل لمكاتب النقل")

    t_drivers = Tab(
        nb, "drivers",
        fields=[
            ("code", "الكود", "auto"),
            ("name", "اسم السائق", "text"),
            ("phone", "رقم الهاتف", "text"),
            ("car_no", "رقم السيارة", "text"),
            ("notes", "ملاحظات", "text"),
        ],
        computed=[
            ("cur_n", "رحلات الفترة", lambda r: _driver_row_calc(r)["cur_n"]),
            ("wages", "إجمالي الأجور", lambda r: _driver_row_calc(r)["wages"]),
            ("expenses", "مصاريف الرحلات", lambda r: _driver_row_calc(r)["expenses"]),
            ("ded", "الخصومات / العهد", lambda r: _driver_row_calc(r)["ded"]),
            ("opening", "رصيد مرحّل", lambda r: _driver_row_calc(r)["opening"]),
            ("net", "الصافي المستحق", lambda r: _driver_row_calc(r)["net"]),
            ("sd", "آخر تصفية", lambda r: _driver_row_calc(r)["sd"]),
        ],
        prefix="D-",
        required=("name",),
        sums=("wages", "expenses", "ded", "opening", "net"),
        extra=[
            ("📊 كشف حساب", lambda tab: do_report(tab, "statement", "driver")),
            ("💬 واتساب / رسالة", lambda tab: do_message(tab, "driver")),
            ("🖨 كشوف الجميع", lambda tab: batch_window(tab.winfo_toplevel())),
            ("⚖️ تصفية حساب", lambda tab: do_settle(tab, "driver")),
        ],
    )
    nb.add(t_drivers, text="👷 السائقون")

    t_ctariff = Tab(
        nb, "client_tariff",
        fields=[
            ("client", "مكتب النقل", "combo"),
            ("route", "خط السير", "text"),
            ("size", "المقاس", "combo"),
            ("price", "سعر النولون", "num"),
        ],
        required=("client", "route", "size", "price"),
        combos={
            "client": lambda: col("clients", "name"),
            "size": SIZES,
        },
    )
    nb.add(t_ctariff, text="💵 أسعار مكاتب النقل")

    t_ftariff = Tab(
        nb, "fleet_tariff",
        fields=[
            ("route", "خط السير", "text"),
            ("size", "المقاس", "combo"),
            ("wage", "أجرة السائق", "num"),
            ("custody", "العهدة", "num"),
        ],
        required=("route", "size"),
        combos={"size": SIZES},
    )
    nb.add(t_ftariff, text="🚚 أسعار السيارات")

    for t in TABS:
        t.refresh()
    t_cert.refresh_list()

    def poll_remote():
        if web.get("changed"):
            web["changed"] = False
            sync_all_parties()
            for t in TABS:
                t.refresh()
            t_cert.refresh()
            status_lbl.config(text=backup_status())
        root.after(2000, poll_remote)

    root.after(2000, poll_remote)

    def on_close():
        web_stop()
        close_backup()
        try:
            db.close()
        except Exception:
            pass
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        err = traceback.format_exc()
        if sys.stdin is None:
            try:
                import ctypes
                ctypes.windll.user32.MessageBoxW(0, err[:1500], "خطأ غير متوقع", 0x10)
            except Exception:
                pass
        else:
            print(err)
