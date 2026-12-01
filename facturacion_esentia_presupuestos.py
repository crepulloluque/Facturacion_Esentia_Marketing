#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FACTURACIÓN ESENTIA — seguimiento interno de facturas pendientes
-----------------------------------------------------------------
* Python 3.9+. Para descargar Excel y PDF: py -m pip install openpyxl reportlab.
* Los datos se guardan en  facturacion.db  (junto a este archivo).
* Se abre en tu navegador, pero el servidor SOLO escucha en tu propio
  ordenador (127.0.0.1): nadie más de la red puede acceder.
* Cada día se hace una copia automática en la carpeta  copias_seguridad/.

Uso:  python facturacion_esentia.py
Para cerrar: botón "Cerrar programa" (abajo a la izquierda) o Ctrl+C.
"""
import calendar
import glob
import json
import os
import html
import re
import tempfile
import socket
import sqlite3
import threading
import traceback
import webbrowser
from contextlib import closing
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, "facturacion.db")
BACKUPS = os.path.join(BASE, "copias_seguridad")
HOST = "127.0.0.1"
PORT = 8765
MESES_ADELANTE = 3          # meses futuros para los que se generan las facturas recurrentes
STATUSES = ("en_curso", "pendiente", "emitida")
LOCK = threading.Lock()

# ───────────────────────────── Base de datos ─────────────────────────────

SCHEMA = """
CREATE TABLE IF NOT EXISTS clients(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  notes TEXT DEFAULT '',
  recurring INTEGER DEFAULT 0,
  rec_amount REAL DEFAULT 0,
  rec_days TEXT DEFAULT '1,20',
  rec_concept TEXT DEFAULT 'Servicios mensuales',
  rec_start TEXT,
  rec_end TEXT
);
CREATE TABLE IF NOT EXISTS projects(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  name TEXT NOT NULL,
  kind TEXT DEFAULT '',
  total REAL DEFAULT 0,
  notes TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS invoices(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  project_id INTEGER REFERENCES projects(id) ON DELETE CASCADE,
  concept TEXT DEFAULT '',
  amount REAL DEFAULT 0,
  due_date TEXT NOT NULL,
  status TEXT DEFAULT 'pendiente',
  issued_date TEXT,
  period_key TEXT,
  UNIQUE(client_id, period_key)
);
CREATE TABLE IF NOT EXISTS costs(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
  concept TEXT DEFAULT '',
  amount REAL DEFAULT 0
);
"""

FIELDS = {
    "client": ["name", "notes", "recurring", "rec_amount", "rec_days",
               "rec_concept", "rec_start", "rec_end"],
    "project": ["client_id", "name", "kind", "total", "notes"],
    "invoice": ["client_id", "project_id", "concept", "amount", "due_date",
                "status", "issued_date"],
    "cost": ["project_id", "concept", "amount"],
}
TABLES = {"client": "clients", "project": "projects", "invoice": "invoices", "cost": "costs"}
NUMERIC = {"rec_amount", "total", "amount"}
DATES = {"rec_start", "rec_end", "due_date", "issued_date"}


def connect():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    return con


def init_db():
    with closing(connect()) as con:
        upgrade_quotes(con)
        con.executescript(SCHEMA)
        con.commit()


def backup():
    if not os.path.exists(DB):
        return
    os.makedirs(BACKUPS, exist_ok=True)
    dest = os.path.join(BACKUPS, "facturacion_%s.db" % date.today().strftime("%Y%m%d"))
    if not os.path.exists(dest):
        fd, temporary = tempfile.mkstemp(prefix=".copia_", dir=BACKUPS)
        os.close(fd)
        try:
            sqlite_backup(temporary)
            os.replace(temporary, dest)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)
    for old in sorted(glob.glob(os.path.join(BACKUPS, "facturacion_*.db")))[:-14]:
        try:
            os.remove(old)
        except OSError:
            pass


# ─────────────────────────── Facturación recurrente ───────────────────────────

def shift_month(d, n):
    """Suma n meses a una fecha manteniendo el día (ajustado a fin de mes)."""
    m = d.month - 1 + n
    y, mo = d.year + m // 12, m % 12 + 1
    return date(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))


def horizon():
    t = date.today()
    return shift_month(date(t.year, t.month, 1), MESES_ADELANTE + 1)


def parse_days(s):
    out = set()
    for x in str(s or "").replace(";", ",").split(","):
        x = x.strip()
        if x:
            n = int(x)
            if not 1 <= n <= 31:
                raise ValueError("Los días deben estar entre 1 y 31 (ej. 1,20)")
            out.add(n)
    return sorted(out)


def recurring_dates(c, limit):
    if not c["recurring"]:
        return []
    try:
        days = parse_days(c["rec_days"])
    except ValueError:
        return []
    start = date.fromisoformat(c["rec_start"]) if c["rec_start"] else date.today()
    end = date.fromisoformat(c["rec_end"]) if c["rec_end"] else None
    out, cur = set(), date(start.year, start.month, 1)
    while cur < limit:
        last = calendar.monthrange(cur.year, cur.month)[1]
        for dd in days:
            d = date(cur.year, cur.month, min(dd, last))
            if d >= start and (end is None or d <= end):
                out.add(d)
        cur = shift_month(cur, 1)
    return sorted(out)


def generate_recurring(con):
    """Crea las facturas recurrentes que falten. No duplica nunca (clave única)."""
    lim = horizon()
    for c in con.execute("SELECT * FROM clients WHERE recurring=1").fetchall():
        for d in recurring_dates(c, lim):
            con.execute(
                "INSERT OR IGNORE INTO invoices(client_id,concept,amount,due_date,status,period_key)"
                " VALUES(?,?,?,?,?,?)",
                (c["id"], c["rec_concept"], c["rec_amount"], d.isoformat(), "pendiente", d.isoformat()),
            )


def sync_client(con, cid):
    """Tras editar un cliente: ajusta las recurrentes aún no emitidas."""
    c = con.execute("SELECT * FROM clients WHERE id=?", (cid,)).fetchone()
    keys = {d.isoformat() for d in recurring_dates(c, horizon())}
    rows = con.execute(
        "SELECT id, period_key FROM invoices WHERE client_id=? AND period_key IS NOT NULL"
        " AND status IN ('pendiente','en_curso')", (cid,)).fetchall()
    for r in rows:
        if r["period_key"] not in keys:
            con.execute("DELETE FROM invoices WHERE id=?", (r["id"],))
    if c["recurring"]:
        con.execute(
            "UPDATE invoices SET amount=?, concept=? WHERE client_id=? AND period_key IS NOT NULL"
            " AND status IN ('pendiente','en_curso')", (c["rec_amount"], c["rec_concept"], cid))


# ───────────────────────────── Operaciones ─────────────────────────────

def clean(entity, d):
    vals = {}
    for k in FIELDS[entity]:
        if k not in d:
            continue
        v = d[k]
        if k in NUMERIC:
            try:
                v = round(float(v or 0), 2)
            except (TypeError, ValueError):
                raise ValueError("Importe no válido")
        elif k in DATES:
            v = (v or "").strip() or None
            if v:
                date.fromisoformat(v)
        elif k in ("recurring",):
            v = 1 if v else 0
        elif k in ("client_id", "project_id"):
            v = int(v) if v not in (None, "") else None
        elif isinstance(v, str):
            v = v.strip()
        vals[k] = v
    return vals


def save(con, entity, d):
    if entity not in FIELDS:
        raise ValueError("Entidad desconocida")
    vals = clean(entity, d)
    if entity in ("client", "project") and "name" in vals and not vals["name"]:
        raise ValueError("Falta el nombre")
    if entity == "client" and vals.get("recurring"):
        parse_days(vals.get("rec_days"))
    if entity == "invoice":
        if d.get("id"):
            old = con.execute("""SELECT i.status, l.invoice_id AS linked FROM invoices i
                                 LEFT JOIN quote_invoices l ON l.invoice_id=i.id WHERE i.id=?""",
                              (int(d["id"]),)).fetchone()
            if old and old["linked"] and (
                set(vals) - {"due_date", "status", "issued_date"}
                or (old["status"] == "emitida" and ("status" in vals or "issued_date" in vals))
            ):
                raise ValueError("La factura vinculada conserva los importes y conceptos del presupuesto")
            if old and vals.get("status", old["status"]) != "emitida":
                con.execute("DELETE FROM invoice_collections WHERE invoice_id=?", (int(d["id"]),))
        if vals.get("project_id"):
            p = con.execute("SELECT client_id FROM projects WHERE id=?", (vals["project_id"],)).fetchone()
            if not p:
                raise ValueError("Proyecto no encontrado")
            vals["client_id"] = p["client_id"]
        if "status" in vals:
            if vals["status"] not in STATUSES:
                raise ValueError("Estado no válido")
            if vals["status"] == "emitida":
                vals["issued_date"] = vals.get("issued_date") or date.today().isoformat()
            else:
                vals["issued_date"] = None
        if not d.get("id") and not vals.get("client_id"):
            raise ValueError("Falta el cliente")
        if not d.get("id") and not vals.get("due_date"):
            raise ValueError("Falta la fecha")
    if entity == "cost":
        if not d.get("id") and not vals.get("project_id"):
            raise ValueError("Falta el proyecto")
        if "amount" in vals and vals["amount"] <= 0:
            raise ValueError("Indica un importe mayor que 0")
    table = TABLES[entity]
    if d.get("id"):
        rid = int(d["id"])
        if vals:
            con.execute("UPDATE %s SET %s WHERE id=?" % (table, ",".join(k + "=?" for k in vals)),
                        [*vals.values(), rid])
    else:
        cur = con.execute("INSERT INTO %s(%s) VALUES(%s)" % (table, ",".join(vals), ",".join("?" * len(vals))),
                          list(vals.values()))
        rid = cur.lastrowid
    if entity == "client":
        sync_client(con, rid)
    return rid


def delete(con, entity, rid):
    rid = int(rid)
    if entity == "invoice":
        r = con.execute("""SELECT i.period_key,i.status,l.quote_id FROM invoices i
                            LEFT JOIN quote_invoices l ON l.invoice_id=i.id WHERE i.id=?""", (rid,)).fetchone()
        if r and r["quote_id"]:
            if r["status"] == "emitida":
                raise ValueError("La factura emitida está vinculada a un presupuesto")
            con.execute("UPDATE quotes SET revision=revision+1 WHERE id=?", (r["quote_id"],))
        if r and r["period_key"]:
            # Recurrente: se marca como omitida para que no se vuelva a generar
            con.execute("UPDATE invoices SET status='omitida', issued_date=NULL WHERE id=?", (rid,))
        else:
            con.execute("DELETE FROM invoices WHERE id=?", (rid,))
    elif entity in TABLES:
        if entity == "client" and con.execute("SELECT 1 FROM quotes WHERE client_id=?", (rid,)).fetchone():
            raise ValueError("Este cliente tiene presupuestos vinculados")
        con.execute("DELETE FROM %s WHERE id=?" % TABLES[entity], (rid,))
    else:
        raise ValueError("Entidad desconocida")


def split_project(con, d):
    p = con.execute("SELECT * FROM projects WHERE id=?", (int(d["project_id"]),)).fetchone()
    if not p:
        raise ValueError("Proyecto no encontrado")
    n = int(d["n"])
    if not 1 <= n <= 60:
        raise ValueError("El número de pagos debe estar entre 1 y 60")
    sched = con.execute("SELECT COALESCE(SUM(amount),0) FROM invoices WHERE project_id=?", (p["id"],)).fetchone()[0]
    base = round(p["total"] - sched, 2)
    if base <= 0:
        raise ValueError("No queda importe sin asignar en este proyecto")
    start = date.fromisoformat(d["start"])
    every = max(0, int(d.get("every") or 1))
    share = round(base / n, 2)
    for k in range(n):
        amt = share if k < n - 1 else round(base - share * (n - 1), 2)
        con.execute(
            "INSERT INTO invoices(client_id,project_id,concept,amount,due_date,status) VALUES(?,?,?,?,?,?)",
            (p["client_id"], p["id"], "Pago %d de %d" % (k + 1, n), amt,
             shift_month(start, k * every).isoformat(), "pendiente"))


def get_data():
    with LOCK, closing(connect()) as con:
        generate_recurring(con)
        con.commit()
        return {
            "today": date.today().isoformat(),
            "clients": [dict(r) for r in con.execute("""SELECT c.*, x.contact FROM clients c
                           LEFT JOIN client_contacts x ON c.id=x.client_id ORDER BY name COLLATE NOCASE""")],
            "quotes": quotes_data(con),
            "projects": [dict(r) for r in con.execute("SELECT * FROM projects ORDER BY id DESC")],
            "costs": [dict(r) for r in con.execute("SELECT * FROM costs ORDER BY id")],
            "invoices": [dict(r) for r in con.execute(
                """SELECT i.*, q.quote_id,c.collected_on FROM invoices i
                   LEFT JOIN quote_invoices q ON q.invoice_id=i.id
                   LEFT JOIN invoice_collections c ON c.invoice_id=i.id
                   WHERE i.status!='omitida' ORDER BY i.due_date, i.id""")],
        }


# ───────────────────────────── Presupuestos ───────────────────────────────

QUOTE_SCHEMA = """
CREATE TABLE IF NOT EXISTS quotes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  number TEXT NOT NULL COLLATE NOCASE UNIQUE,
  client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE RESTRICT,
  client_name TEXT NOT NULL,
  contact TEXT NOT NULL,
  issued_on TEXT NOT NULL,
  valid_until TEXT NOT NULL,
  payment TEXT NOT NULL,
  terms TEXT NOT NULL,
  payment_plan TEXT NOT NULL,
  notes TEXT NOT NULL,
  status TEXT NOT NULL,
  sent_on TEXT,
  accepted_on TEXT,
  lines TEXT NOT NULL,
  base_cents INTEGER NOT NULL,
  tax_cents INTEGER NOT NULL,
  total_cents INTEGER NOT NULL,
  revision INTEGER NOT NULL DEFAULT 1
);
CREATE TABLE IF NOT EXISTS quote_notes(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  quote_id INTEGER NOT NULL REFERENCES quotes(id) ON DELETE RESTRICT,
  entered_on TEXT NOT NULL,
  note TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS quote_invoices(
  invoice_id INTEGER PRIMARY KEY REFERENCES invoices(id) ON DELETE CASCADE,
  quote_id INTEGER NOT NULL REFERENCES quotes(id) ON DELETE RESTRICT,
  lines TEXT NOT NULL,
  base_cents INTEGER NOT NULL,
  tax_cents INTEGER NOT NULL,
  total_cents INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS quote_invoices_quote ON quote_invoices(quote_id);
CREATE TABLE IF NOT EXISTS invoice_collections(
  invoice_id INTEGER PRIMARY KEY REFERENCES invoices(id) ON DELETE CASCADE,
  collected_on TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS client_contacts(
  client_id INTEGER PRIMARY KEY REFERENCES clients(id) ON DELETE CASCADE,
  contact TEXT NOT NULL
);
"""
QUOTE_STATES = ("borrador", "enviado", "pendiente", "aceptado", "rechazado", "caducado")
LIMIT_CENTS = 100_000_000_000


def sqlite_backup(destination):
    with closing(connect()) as source, closing(sqlite3.connect(destination)) as target:
        source.backup(target)
        if target.execute("PRAGMA quick_check").fetchone()[0] != "ok":
            raise RuntimeError("La copia de seguridad no ha superado la comprobación de SQLite")


def upgrade_quotes(con):
    if con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='quotes'").fetchone():
        return
    if con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='clients'").fetchone():
        os.makedirs(BACKUPS, exist_ok=True)
        fd, path = tempfile.mkstemp(prefix="antes_presupuestos_", suffix=".db", dir=BACKUPS)
        os.close(fd)
        try:
            sqlite_backup(path)
        except Exception:
            os.unlink(path)
            raise
    con.executescript("BEGIN IMMEDIATE;\n" + QUOTE_SCHEMA + "\nCOMMIT;")


def quote_text(value, length):
    value = str(value or "").strip()
    if len(value) > length or any(ord(c) < 32 and c not in "\t\r\n" for c in value):
        raise ValueError("Hay un texto demasiado largo o con caracteres no válidos")
    return value


def quote_date(value):
    return date.fromisoformat(str(value)).isoformat()


def decimal_input(value, maximum, places):
    try:
        number = Decimal(str(value).replace(",", "."))
        precision = Decimal(1).scaleb(-places)
        if number.is_finite() and 0 <= number <= maximum and number == number.quantize(precision):
            return number
    except InvalidOperation:
        pass
    raise ValueError("Revisa los importes, unidades y porcentajes")


def rounded(value):
    return int(value.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def quote_lines(items):
    if not isinstance(items, list) or not 1 <= len(items) <= 80:
        raise ValueError("Añade entre 1 y 80 conceptos")
    lines = []
    for item in items:
        desc = quote_text(item.get("description"), 450)
        qty = decimal_input(item.get("qty"), 100000, 3)
        price = decimal_input(item.get("price"), 100000000, 2)
        discount = decimal_input(item.get("discount", 0), 100, 2)
        vat = decimal_input(item.get("vat", 21), 100, 2)
        if not desc or not qty:
            raise ValueError("Cada concepto necesita una descripción y unidades mayores que cero")
        base = rounded(qty * price * (100 - discount))
        tax = rounded(Decimal(base) * vat / 100)
        lines.append(dict(description=desc, qty=str(qty), price=str(price), discount=str(discount),
                          vat=str(vat), base_cents=base, tax_cents=tax))
    base = sum(line["base_cents"] for line in lines)
    tax = sum(line["tax_cents"] for line in lines)
    if base + tax > LIMIT_CENTS:
        raise ValueError("El total supera el máximo admitido")
    return lines, base, tax


def planned_cents(total, plan):
    amounts = []
    running = Decimal(0)
    previous = 0
    for share in plan:
        running += Decimal(share)
        current = rounded(total * running / 100)
        amounts.append(current - previous)
        previous = current
    return amounts


def quote_record(con, qid):
    row = con.execute("SELECT * FROM quotes WHERE id=?", (int(qid),)).fetchone()
    if not row:
        raise ValueError("Presupuesto no encontrado")
    return row


def save_quote(con, data):
    qid = int(data.get("id") or 0)
    old = quote_record(con, qid) if qid else None
    if old and (old["status"] == "aceptado" or old["revision"] != data.get("revision")):
        raise ValueError("El presupuesto está aceptado o se ha actualizado. Recarga la ficha")
    number = quote_text(data.get("number"), 40)
    if not number or not number.isascii() or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 /._-]*", number):
        raise ValueError("Indica un número. Puedes usar letras, cifras, espacios, /, punto y guion")
    if number.isdigit():
        number = str(int(number))
    if con.execute("SELECT 1 FROM quotes WHERE number=? AND id<>?", (number, qid)).fetchone():
        raise ValueError("Ya existe un presupuesto con ese número")
    issued = quote_date(data["issued_on"])
    until = quote_date(data["valid_until"])
    if until < issued:
        raise ValueError("La validez debe acabar en la fecha de emisión o después")
    lines, base, tax = quote_lines(data.get("lines"))
    contact = quote_text(data.get("contact"), 180)
    payment = quote_text(data.get("payment"), 100)
    terms = quote_text(data.get("terms"), 800)
    notes = quote_text(data.get("notes"), 1200)
    raw_plan = quote_text(data.get("payment_plan"), 150)
    plan = [decimal_input(part, 100, 2) for part in raw_plan.split("/")] if raw_plan else []
    if plan and (not 2 <= len(plan) <= 20 or not all(plan) or sum(plan) != 100):
        raise ValueError("Indica de 2 a 20 porcentajes positivos que sumen 100, separados por /")
    if plan and any(part <= 0 for part in planned_cents(base + tax, plan)):
        raise ValueError("El total es demasiado pequeño para el reparto elegido")
    payment_plan = json.dumps([str(part.normalize().quantize(Decimal("0.01"))).rstrip("0").rstrip(".") for part in plan])
    cid = int(data.get("client_id") or 0)
    if cid:
        customer = con.execute("SELECT name FROM clients WHERE id=?", (cid,)).fetchone()
        if not customer:
            raise ValueError("Cliente no encontrado")
        client_name = old["client_name"] if old and old["client_id"] == cid else customer["name"]
    else:
        client_name = quote_text(data.get("client_name"), 120)
        if not client_name:
            raise ValueError("Selecciona un cliente o indica el nombre del nuevo")
        cid = save(con, "client", {"name": client_name})
    if contact:
        con.execute("INSERT INTO client_contacts VALUES (?,?) ON CONFLICT(client_id) DO UPDATE"
                    " SET contact=excluded.contact", (cid, contact))
    values = (number, cid, client_name, contact, issued, until, payment, terms, payment_plan, notes,
              json.dumps(lines, ensure_ascii=False), base, tax, base + tax)
    if old:
        con.execute("""UPDATE quotes SET number=?,client_id=?,client_name=?,contact=?,issued_on=?,
                    valid_until=?,payment=?,terms=?,payment_plan=?,notes=?,lines=?,base_cents=?,tax_cents=?,
                    total_cents=?,revision=revision+1 WHERE id=?""", (*values, qid))
        return qid
    return con.execute("""INSERT INTO quotes(number,client_id,client_name,contact,issued_on,valid_until,
                        payment,terms,payment_plan,notes,lines,base_cents,tax_cents,total_cents,status)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,'borrador')""", values).lastrowid


def update_quote_status(con, data):
    q = quote_record(con, data["id"])
    status = data.get("status")
    if status not in QUOTE_STATES:
        raise ValueError("Estado no válido")
    if q["revision"] != data.get("revision"):
        raise ValueError("El presupuesto se ha actualizado. Recarga la ficha")
    if con.execute("SELECT 1 FROM quote_invoices WHERE quote_id=?", (q["id"],)).fetchone():
        raise ValueError("Ya hay facturas vinculadas a este presupuesto")
    if status == "aceptado" and not q["total_cents"]:
        raise ValueError("El presupuesto debe tener un total mayor que cero")
    sent = quote_date(data["sent_on"]) if data.get("sent_on") else None
    accepted = quote_date(data["accepted_on"]) if status == "aceptado" else None
    if status in ("enviado", "pendiente") and not sent:
        raise ValueError("Indica la fecha de envío")
    if sent and sent < q["issued_on"] or accepted and accepted < (sent or q["issued_on"]):
        raise ValueError("Revisa el orden de las fechas de emisión, envío y aceptación")
    con.execute("UPDATE quotes SET status=?,sent_on=?,accepted_on=?,revision=revision+1 WHERE id=?",
                (status, sent, accepted, q["id"]))


def quote_installment(con, data):
    q = quote_record(con, data["id"])
    if q["status"] != "aceptado" or q["revision"] != data.get("revision"):
        raise ValueError("El presupuesto debe estar aceptado y actualizado")
    already = con.execute("SELECT lines FROM quote_invoices WHERE quote_id=?", (q["id"],)).fetchall()
    original = json.loads(q["lines"])
    bases = [ln["base_cents"] for ln in original]
    taxes = [ln["tax_cents"] for ln in original]
    for invoice in already:
        for ln in json.loads(invoice["lines"]):
            bases[ln["position"]] -= ln["base_cents"]
            taxes[ln["position"]] -= ln["tax_cents"]
    remaining = sum(bases) + sum(taxes)
    amount = rounded(decimal_input(data["amount"], Decimal(LIMIT_CENTS) / 100, 2) * 100)
    if not 0 < amount <= remaining:
        raise ValueError("El importe debe ser mayor que cero y no superar el saldo disponible")
    due = quote_date(data["due_date"])
    position = len(already) + 1
    concept = ("Presupuesto " + q["number"] if not already and amount == q["total_cents"]
               else "Pago %d · Presupuesto %s" % (position, q["number"]))
    invoice_id = save(con, "invoice", dict(client_id=q["client_id"], concept=concept,
                                           amount=amount / 100, due_date=due, status="pendiente"))
    allocated = []
    cumulative = 0
    for idx, (ln, base, tax) in enumerate(zip(original, bases, taxes)):
        start = cumulative * amount // remaining
        cumulative += base
        middle = cumulative * amount // remaining
        cumulative += tax
        end = cumulative * amount // remaining
        if end > start or (not already and amount == q["total_cents"]):
            allocated.append(dict(ln, position=idx, base_cents=middle-start, tax_cents=end-middle))
    base = sum(ln["base_cents"] for ln in allocated)
    con.execute("INSERT INTO quote_invoices VALUES (?,?,?,?,?,?)",
                (invoice_id, q["id"], json.dumps(allocated, ensure_ascii=False), base, amount-base, amount))
    con.execute("UPDATE quotes SET revision=revision+1 WHERE id=?", (q["id"],))
    return invoice_id


def set_collection(con, data):
    invoice_id = int(data["id"])
    row = con.execute("SELECT status FROM invoices WHERE id=?", (invoice_id,)).fetchone()
    if not row or row["status"] != "emitida":
        raise ValueError("Solo se puede registrar el cobro de una factura emitida")
    if data.get("collected"):
        con.execute("INSERT OR IGNORE INTO invoice_collections VALUES (?,?)",
                    (invoice_id, date.today().isoformat()))
    else:
        con.execute("DELETE FROM invoice_collections WHERE invoice_id=?", (invoice_id,))


def quotes_data(con):
    quotes = [dict(q) for q in con.execute("SELECT * FROM quotes ORDER BY issued_on DESC,id DESC")]
    by_id = {q["id"]: q for q in quotes}
    for q in quotes:
        q["lines"] = json.loads(q["lines"])
        q["payment_plan"] = json.loads(q["payment_plan"])
        q["payments"] = planned_cents(q["total_cents"], q["payment_plan"])
        q["notes_log"] = []
        q["invoices"] = []
    for note in con.execute("SELECT * FROM quote_notes ORDER BY id DESC"):
        by_id[note["quote_id"]]["notes_log"].append(dict(note))
    for invoice in con.execute("""SELECT l.quote_id,i.id,i.concept,i.due_date,i.issued_date,i.status,
                                  l.total_cents,c.collected_on FROM quote_invoices l
                                  JOIN invoices i ON i.id=l.invoice_id
                                  LEFT JOIN invoice_collections c ON c.invoice_id=i.id ORDER BY i.id"""):
        by_id[invoice["quote_id"]]["invoices"].append(dict(invoice))
    return quotes


# ───────────────────────────── Documentos A4 ──────────────────────────────

BRAND_FOOTER = "Esentia Marketing · 650 308 664 · hola@esentiamarketing.es"
GOLD = "DEC68C"
MONEY = '#,##0.00" €"'


def format_cents(cents):
    return ("{:,.2f} €".format(cents / 100)).translate(str.maketrans(",.", ".,"))


def printable_date(value):
    return date.fromisoformat(value).strftime("%d/%m/%Y")


def export_document(con, kind, item_id):
    if kind != "factura.pdf":
        q = dict(quote_record(con, item_id))
        q["title"] = "Presupuesto"
        q["lines"] = json.loads(q["lines"])
        plan = json.loads(q["payment_plan"])
        if plan:
            detail = " · ".join("%s %% (%s)" % (share.replace(".", ","), format_cents(cents))
                                for share, cents in zip(plan, planned_cents(q["total_cents"], plan)))
            q["terms"] = (q["terms"] + "\n" if q["terms"] else "") + "Pagos previstos  " + detail
        return q
    invoice = con.execute("""SELECT l.*, i.due_date, i.issued_date, i.concept
                             FROM quote_invoices l JOIN invoices i ON i.id=l.invoice_id
                             WHERE l.invoice_id=?""", (item_id,)).fetchone()
    if not invoice:
        raise ValueError("Factura vinculada no encontrada")
    q = dict(quote_record(con, invoice["quote_id"]))
    q.update(title="Borrador de factura", number="Presupuesto " + q["number"],
             issued_on=invoice["issued_date"] or invoice["due_date"], valid_until=None,
             lines=json.loads(invoice["lines"]), base_cents=invoice["base_cents"],
             tax_cents=invoice["tax_cents"], total_cents=invoice["total_cents"], notes=invoice["concept"])
    return q


def quote_excel(q):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.worksheet.properties import PageSetupProperties
    except ImportError as exc:
        raise ValueError("Instala Excel/PDF con: py -m pip install openpyxl reportlab") from exc
    book = Workbook()
    sheet = book.active
    sheet.title = "Presupuesto"
    sheet.sheet_view.showGridLines = False
    for col, width in zip("ABCDEFG", (55, 10, 16, 14, 11, 16, 16)):
        sheet.column_dimensions[col].width = width

    def put(row, col, value, formula=False):
        cell = sheet.cell(row, col, value)
        if isinstance(value, str) and not formula:
            cell.data_type = "s"
        return cell

    def merged(row, first, last, value):
        sheet.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)
        cell = put(row, first, value)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        return cell

    gold = PatternFill("solid", fgColor=GOLD)
    bold = Font(bold=True, color="201D17")
    merged(2, 1, 3, "Presupuesto").font = Font(size=19, bold=True)
    for cell in sheet[2][:3]:
        cell.fill = gold
    sheet.row_dimensions[2].height = 29
    for row, label, value in (
        (3, "Cliente", q["client_name"]), (4, "Contacto", q["contact"]),
    ):
        merged(row, 1, 3, label + "  " + value)
        sheet.row_dimensions[row].height = 30
    for row, label, value in (
        (3, "Fecha de emisión", printable_date(q["issued_on"])),
        (4, "N.º de presupuesto", q["number"]),
        (5, "Válido hasta", printable_date(q["valid_until"])),
        (6, "Forma de pago", q["payment"]),
    ):
        merged(row, 4, 5, label).font = bold
        merged(row, 6, 7, value)
    sheet.row_dimensions[6].height = 32
    header_row = 8
    for col, label in enumerate(("Descripción", "Uds.", "Precio unitario", "Dto.", "IVA", "Base", "Total"), 1):
        cell = put(header_row, col, label)
        cell.font = bold
        cell.fill = gold
    for row, item in enumerate(q["lines"], header_row + 1):
        description = item["description"]
        values = (description, float(item["qty"]), float(item["price"]),
                  float(item["discount"]) / 100, float(item["vat"]) / 100,
                  "=ROUND(B{0}*C{0}*(1-D{0}),2)".format(row),
                  "=F{0}+ROUND(F{0}*E{0},2)".format(row))
        for col, value in enumerate(values, 1):
            cell = put(row, col, value, col >= 6)
            cell.border = Border(bottom=Side(style="hair", color="D9D5CB"))
            cell.alignment = Alignment(vertical="top", wrap_text=col == 1)
            if col in (3, 6, 7):
                cell.number_format = MONEY
            if col in (4, 5):
                cell.number_format = "0.##%"
        sheet.row_dimensions[row].height = max(20, 15 * sum(max(1, (len(s) + 44)//45) for s in description.splitlines()))
    last = header_row + len(q["lines"])
    subtotal = "=ROUND(SUM(F%d:F%d),2)" % (header_row+1, last)
    total = "=ROUND(SUM(G%d:G%d),2)" % (header_row+1, last)
    for offset, label, formula in ((2, "Subtotal", subtotal), (3, "IVA", "=ROUND(G%d-G%d,2)" % (last+4, last+2)), (4, "TOTAL", total)):
        row = last + offset
        name = merged(row, 5, 6, label)
        name.font = bold
        amount = put(row, 7, formula, True)
        amount.font, amount.number_format = bold, MONEY
        if offset == 4:
            for cell in sheet[row][4:7]:
                cell.fill = gold
    row = last + 6
    for label, value in (("Condiciones de pago", q["terms"]), ("Observaciones", q["notes"])):
        if value:
            merged(row, 1, 7, label + "\n" + value)
            sheet.row_dimensions[row].height = min(270, 16 * (2 + sum(max(1, (len(s)+109)//110) for s in value.splitlines())))
            row += 1
    sheet.print_area = "A1:G%d" % (row-1)
    sheet.print_title_rows = "1:8"
    sheet.oddFooter.center.text = BRAND_FOOTER
    sheet.oddFooter.center.size = 9
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.page_margins.left = sheet.page_margins.right = 0.35
    output = BytesIO()
    book.save(output)
    return output.getvalue()


def quote_pdf(q):
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_RIGHT
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError as exc:
        raise ValueError("Instala Excel/PDF con: py -m pip install openpyxl reportlab") from exc
    output = BytesIO()
    doc = SimpleDocTemplate(output, pagesize=landscape(A4), leftMargin=30, rightMargin=30,
                            topMargin=32, bottomMargin=45, title=q["title"] + " " + q["number"])
    gold = colors.HexColor("#" + GOLD)
    body = ParagraphStyle("body", fontName="Helvetica", fontSize=10, leading=14)
    right = ParagraphStyle("right", parent=body, alignment=TA_RIGHT)
    title = ParagraphStyle("title", parent=body, fontName="Helvetica-Bold", fontSize=21, leading=26)

    def p(value, style=body):
        return Paragraph(html.escape(str(value or "—")).replace("\n", "<br/>"), style)

    def entry(label, value):
        return Paragraph("<b>" + html.escape(label) + "</b>  " + html.escape(str(value or "—")).replace("\n", "<br/>"), body)

    heading = Table([[p(q["title"], title), entry("Fecha de presupuesto" if q["valid_until"] else "Fecha", printable_date(q["issued_on"]))],
                     [entry("Cliente", q["client_name"]), entry("N.º de presupuesto" if q["valid_until"] else "Referencia", q["number"])],
                     [entry("Contacto", q["contact"]), entry("Válido hasta", printable_date(q["valid_until"])) if q["valid_until"] else ""],
                     ["", entry("Forma de pago", q["payment"])]], colWidths=[511, 259])
    heading.setStyle(TableStyle([("BACKGROUND",(0,0),(0,0),gold),("VALIGN",(0,0),(-1,-1),"TOP"),
                                 ("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    render_quote = bool(q["valid_until"])
    labels = ("Descripción", "Uds.", "Precio unitario", "Dto.", "IVA", "Base", "Total") if render_quote else ("Descripción", "IVA de origen", "Base", "Cuota IVA", "Total")
    rows = [[Paragraph("<b>"+field+"</b>", body if idx == 0 else right) for idx, field in enumerate(labels)]]
    for item in q["lines"]:
        base, tax = item["base_cents"], item["tax_cents"]
        rate = item["vat"].replace(".", ",") + " %"
        values = (item["qty"].replace(".", ","), format_cents(rounded(Decimal(item["price"]) * 100)),
                  item["discount"].replace(".", ",") + " %", rate, format_cents(base), format_cents(base+tax)) if render_quote else (rate, format_cents(base), format_cents(tax), format_cents(base+tax))
        rows.append([p(item["description"])] + [p(n, right) for n in values])
    table = Table(rows, colWidths=[315,49,96,59,63,91,97] if render_quote else [415,85,90,90,90], repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),gold),("VALIGN",(0,0),(-1,-1),"TOP"),
                               ("LINEBELOW",(0,1),(-1,-1),0.4,colors.HexColor("#ded9cc")),
                               ("TOPPADDING",(0,0),(-1,-1),7),("BOTTOMPADDING",(0,0),(-1,-1),7)]))
    totals = Table([[p(label), p(format_cents(q[key]), right)] for label, key in
                    (("Subtotal","base_cents"),("IVA","tax_cents"),("TOTAL","total_cents"))],
                   colWidths=[136,115], hAlign="RIGHT")
    totals.setStyle(TableStyle([("BACKGROUND",(0,-1),(-1,-1),gold),
                                ("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    story = [heading, Spacer(1, 22), table, KeepTogether([Spacer(1, 17), totals])]
    for label, value in (("Condiciones de pago", q["terms"]), ("Observaciones", q["notes"])):
        if value:
            story.extend([Spacer(1, 10), entry(label, value)])

    def footer(canvas, document):
        canvas.setFont("Helvetica", 9)
        canvas.setFillColor(colors.HexColor("#57524a"))
        canvas.drawCentredString(document.pagesize[0] / 2, 24, BRAND_FOOTER)
        canvas.drawRightString(document.pagesize[0] - 30, 24, str(document.page))

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return output.getvalue()


def quote_print(q):
    def e(value):
        return html.escape(str(value or "—"))

    rows = []
    for ln in q["lines"]:
        values = (ln["description"], ln["qty"], format_cents(rounded(Decimal(ln["price"]) * 100)),
                  ln["discount"] + " %", ln["vat"] + " %", format_cents(ln["base_cents"]),
                  format_cents(ln["base_cents"]+ln["tax_cents"]))
        rows.append("<tr>" + "".join("<td>"+e(value)+"</td>" for value in values) + "</tr>")
    css = """
    @page{size:A4 landscape;margin:12mm}
    *{box-sizing:border-box}body{font:11pt Arial,sans-serif;color:#201d17;max-width:273mm;margin:20px auto;padding:0 12px}
    header{display:grid;grid-template-columns:2fr 1fr;gap:22px;margin:16px 0 30px}
    h1,th,.total{background:#dec68c}h1{font-size:22pt;margin:0 0 12px;padding:5px 8px}
    p{margin:6px 0} table{width:100%;border-collapse:collapse}th,td{padding:8px;text-align:right}
    th:first-child,td:first-child{text-align:left;width:39%;white-space:pre-wrap;overflow-wrap:anywhere}
    td{border-bottom:1px solid #ded9cc}.totals{margin:18px 0 12px auto;max-width:90mm;break-inside:avoid}
    .totals p{display:flex;justify-content:space-between;padding:5px 8px}
    .details{white-space:pre-wrap;overflow-wrap:anywhere}.brandline{text-align:center;margin-top:25px;color:#57524a;font-size:9pt}
    tr{break-inside:avoid}button{font:inherit;padding:6px 12px;cursor:pointer}
    @media print{button{display:none}body{max-width:none;margin:0;padding:0;print-color-adjust:exact;-webkit-print-color-adjust:exact}}
    """
    return (
        '<!doctype html><html lang="es"><meta charset="utf-8"><title>Imprimir presupuesto</title><style>'+css+'</style>'
        '<button onclick="window.print()">Imprimir presupuesto</button><article><header><div><h1>Presupuesto</h1>'
        '<p><b>Cliente</b> '+e(q["client_name"])+'</p><p><b>Contacto</b> '+e(q["contact"])+'</p></div><div>'
        '<p><b>Fecha de presupuesto</b> '+e(printable_date(q["issued_on"]))+'</p>'
        '<p><b>N.º de presupuesto</b> '+e(q["number"])+'</p><p><b>Válido hasta</b> '+e(printable_date(q["valid_until"]))+'</p>'
        '<p><b>Forma de pago</b> '+e(q["payment"])+'</p></div></header>'
        '<table><thead><tr><th>Descripción</th><th>Uds.</th><th>Precio unitario</th><th>Dto.</th><th>IVA</th><th>Base</th><th>Total</th></tr></thead><tbody>'
        +''.join(rows)+'</tbody></table><div class="totals"><p>Subtotal <b>'+format_cents(q["base_cents"])+'</b></p>'
        '<p>IVA <b>'+format_cents(q["tax_cents"])+'</b></p><p class="total">TOTAL <b>'+format_cents(q["total_cents"])+'</b></p></div>'+
        ''.join('<p class="details"><b>'+label+'</b><br>'+e(value)+'</p>' for label,value in
                (("Condiciones de pago",q["terms"]),("Observaciones",q["notes"])) if value)+
        '<p class="brandline">'+BRAND_FOOTER+'</p></article><script>window.addEventListener("load",()=>window.print())</script></html>'
    )


# ───────────────────────────── Servidor local ─────────────────────────────

class Server(ThreadingHTTPServer):
    """En Windows, el modo por defecto deja que varias copias usen el mismo puerto
    a la vez (y las peticiones se reparten al azar). Aquí se prohíbe."""
    allow_reuse_address = False
    daemon_threads = True

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


class Handler(BaseHTTPRequestHandler):
    server_version = "FacturacionEsentia"

    def log_message(self, *a):
        pass

    def _allowed(self):
        p = self.server.server_port
        return self.headers.get("Host", "") in ("127.0.0.1:%d" % p, "localhost:%d" % p)

    def _send(self, code, body, ctype="application/json"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False)
        body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if not self._allowed():
            return self._send(403, {"error": "Acceso no permitido"})
        try:
            path = urlparse(self.path).path
            if path == "/":
                return self._send(200, HTML, "text/html")
            if path == "/api/data":
                return self._send(200, get_data())
            match = re.fullmatch(r"/documento/(\d+)/(presupuesto\.xlsx|presupuesto\.pdf|imprimir|factura\.pdf)", path)
            if match:
                item, kind = match.groups()
                with closing(connect()) as con:
                    q = export_document(con, kind, int(item))
                if kind == "imprimir":
                    return self._send(200, quote_print(q), "text/html")
                if kind.endswith(".xlsx"):
                    content = quote_excel(q)
                    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                else:
                    content, mime = quote_pdf(q), "application/pdf"
                name = re.sub(r"[^A-Za-z0-9._-]+", "-", q["number"]).strip("-.") or item
                self.send_response(200)
                self.send_header("Content-Type", mime)
                self.send_header("Content-Length", str(len(content)))
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Disposition", 'attachment; filename="%s-%s"' % (name, kind))
                self.end_headers()
                self.wfile.write(content)
                return
            self._send(404, {"error": "No encontrado"})
        except ValueError as e:
            self._send(400, {"error": str(e)})
        except Exception as e:  # nunca dejar la petición sin respuesta
            traceback.print_exc()
            self._send(500, {"error": "%s: %s (base de datos: %s)" % (type(e).__name__, e, DB)})

    def do_POST(self):
        if not self._allowed():
            return self._send(403, {"error": "Acceso no permitido"})
        p = self.server.server_port
        origin = self.headers.get("Origin")
        if origin and origin not in ("http://127.0.0.1:%d" % p, "http://localhost:%d" % p):
            return self._send(403, {"error": "Origen no permitido"})
        if not self.headers.get("Content-Type", "").startswith("application/json"):
            return self._send(400, {"error": "Formato no válido"})
        try:
            n = int(self.headers.get("Content-Length") or 0)
            body = json.loads(self.rfile.read(n) or b"{}")
            path = urlparse(self.path).path
            if path == "/api/shutdown":
                self._send(200, {"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
            with LOCK, closing(connect()) as con:
                con.execute("BEGIN IMMEDIATE")
                result = {"ok": True}
                if path == "/api/save":
                    save(con, body.get("entity"), body.get("data") or {})
                elif path == "/api/delete":
                    delete(con, body.get("entity"), body.get("id"))
                elif path == "/api/split":
                    split_project(con, body)
                elif path == "/api/quote/save":
                    result["id"] = save_quote(con, body)
                elif path == "/api/quote/status":
                    update_quote_status(con, body)
                elif path == "/api/quote/installment":
                    result["id"] = quote_installment(con, body)
                elif path == "/api/quote/note":
                    q = quote_record(con, body.get("id"))
                    note = quote_text(body.get("note"), 1000)
                    if not note:
                        raise ValueError("Escribe una anotación")
                    con.execute("INSERT INTO quote_notes(quote_id,entered_on,note) VALUES (?,?,?)",
                                (q["id"], date.today().isoformat(), note))
                elif path == "/api/invoice/collection":
                    set_collection(con, body)
                else:
                    return self._send(404, {"error": "No encontrado"})
                con.commit()
            self._send(200, result)
        except (ValueError, KeyError, TypeError) as e:
            self._send(400, {"error": str(e) or "Datos no válidos"})
        except Exception as e:
            traceback.print_exc()
            self._send(500, {"error": "%s: %s" % (type(e).__name__, e)})


# ───────────────────────────── Interfaz (HTML/CSS/JS) ─────────────────────────────

LOGO_W = "data:image/png;base64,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"
FAV = "data:image/png;base64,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"

HTML = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Facturación · Esentia</title>
<link rel="icon" href="%%FAV%%">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap">
<style>
:root{
  --navy:#01071A; --navy-2:#0e1736; --bg:#f3f4f8; --card:#ffffff; --ink:#01071A; --mut:#6a7186; --line:#e4e6ee;
  --accent:#2f4bff;
  --amber:#8f5400; --amber-bg:#fff0cf; --blue:#2339b8; --blue-bg:#e4e9ff;
  --green:#12683f; --green-bg:#d8f3e4; --red:#b42318; --red-bg:#fde4e1;
}
*{box-sizing:border-box}
body{margin:0;display:flex;min-height:100vh;background:var(--bg);color:var(--ink);
  font:14px/1.5 "Manrope","Segoe UI",system-ui,-apple-system,Roboto,sans-serif}
button,input,select,textarea{font:inherit;color:inherit}
aside{width:236px;flex:none;background:var(--navy);color:#a8b0c8;padding:26px 14px 18px;margin:14px;
  border-radius:26px;display:flex;flex-direction:column;position:sticky;top:14px;height:calc(100vh - 28px)}
.brand{display:flex;align-items:center;gap:12px;padding:0 10px 30px}
.brand img{height:40px;width:auto;display:block}
.brand b{display:block;color:#fff;font-size:19px;font-weight:800;letter-spacing:-.02em;line-height:1.1}
.brand span{display:block;font-size:12.5px;color:#7f89a8}
nav{display:flex;flex-direction:column;gap:4px}
nav a{padding:11px 16px;border-radius:999px;cursor:pointer;color:#a8b0c8;user-select:none;font-weight:600}
nav a:hover{background:rgba(255,255,255,.08);color:#fff}
nav a.on{background:#fff;color:var(--navy)}
.side-foot{margin-top:auto;padding:0 6px;font-size:12px;color:#6f7a9b}
.side-foot button{margin-top:10px;background:none;border:1px solid #2a3558;color:#a8b0c8;
  padding:9px 12px;border-radius:999px;cursor:pointer;width:100%;font-weight:600}
.side-foot button:hover{background:rgba(255,255,255,.08);color:#fff}
main{flex:1;min-width:0;padding:34px 40px 70px 26px;max-width:1260px}
.head{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;margin-bottom:26px;flex-wrap:wrap}
h1{margin:0;font-size:36px;font-weight:800;letter-spacing:-.035em;line-height:1.1}
.sub{margin:6px 0 0;color:var(--mut);font-size:14.5px}
.hactions{display:flex;gap:8px;flex-wrap:wrap}
.btn{background:var(--navy);color:#fff;border:1px solid var(--navy);border-radius:999px;padding:11px 24px;cursor:pointer;font-weight:700}
.btn:hover{background:var(--navy-2)}
.btn.ghost{background:#fff;color:var(--navy);border-color:var(--line);font-weight:600}
.btn.ghost:hover{border-color:var(--navy)}
.btn.sm{padding:5px 14px;font-size:12.5px}
.btn.ok{background:var(--green-bg);color:var(--green);border-color:transparent}
.btn.ok:hover{background:#c3ecd5}
.btn.del{color:var(--red)}
.btn.del:hover{border-color:var(--red)}
:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
.kpis{display:grid;grid-template-columns:1.2fr 1.2fr 1fr 1fr 1fr;gap:14px;margin-bottom:18px}
.kpi{background:var(--card);border:1px solid var(--line);border-radius:22px;padding:20px 22px;position:relative}
.kpi.main{background:var(--navy);color:#fff;border-color:var(--navy)}
.kpi.main::before,.kpi.main::after{content:"";position:absolute;width:16px;height:16px;border:2px solid rgba(255,255,255,.55)}
.kpi.main::before{top:12px;right:12px;border-left:0;border-bottom:0}
.kpi.main::after{bottom:12px;left:12px;border-right:0;border-top:0}
.kpi .l{color:var(--mut);font-size:13px;font-weight:600}
.kpi.main .l{color:#9fa9c7}
.kpi .v{font-size:32px;font-weight:800;letter-spacing:-.03em;margin:6px 0 2px;font-variant-numeric:tabular-nums;line-height:1.1}
.kpi .s{color:var(--mut);font-size:12.5px}
.kpi.main .s{color:#9fa9c7}
.kpi.warn .v{color:var(--red)}
.kpi.rent .v{color:var(--green)}
.kpi.rent.neg .v{color:var(--red)}
.cols{display:grid;grid-template-columns:1.15fr 1fr;gap:16px}
.panel{background:var(--card);border:1px solid var(--line);border-radius:22px;padding:8px 22px 14px;margin-bottom:16px}
.panel h2{font-size:16px;font-weight:800;letter-spacing:-.01em;margin:16px 0 8px}
.li{display:flex;align-items:center;gap:12px;padding:11px 0;border-top:1px solid var(--line)}
.li:first-of-type{border-top:0}
.li-main{flex:1;min-width:0;display:flex;flex-direction:column}
.li-main span{color:var(--mut);font-size:12.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.li-date{font-size:12.5px;color:var(--mut);text-align:right;min-width:92px}
.red{color:var(--red)!important;font-weight:700}
.amt{font-weight:700;min-width:84px;text-align:right;font-variant-numeric:tabular-nums}
.empty{color:var(--mut);padding:14px 0}
.pill{display:inline-block;padding:3px 11px;border-radius:999px;font-size:12px;font-weight:700;white-space:nowrap}
.pill.en_curso{background:var(--blue-bg);color:var(--blue)}
.pill.pendiente{background:var(--amber-bg);color:var(--amber)}
.pill.emitida{background:var(--green-bg);color:var(--green)}
.tag{font-size:11.5px;padding:2px 9px;border-radius:999px;margin-left:6px;font-weight:600}
.tag.late{background:var(--red-bg);color:var(--red);font-weight:700}
.tag.rec{background:#eceef5;color:var(--mut)}
.filters{display:flex;gap:10px;margin-bottom:16px;flex-wrap:wrap}
select,input,textarea{border:1px solid #d9dce7;border-radius:12px;padding:9px 12px;background:#fff;width:100%}
select:focus,input:focus,textarea:focus{outline:0;border-color:var(--navy);box-shadow:0 0 0 3px rgba(1,7,26,.08)}
.filters select{width:auto;min-width:200px;border-radius:999px;padding:9px 16px}
table{width:100%;border-collapse:separate;border-spacing:0;background:var(--card);border:1px solid var(--line);
  border-radius:22px;overflow:hidden}
th{text-align:left;font-weight:700;color:var(--mut);font-size:12.5px;padding:13px 16px;border-bottom:1px solid var(--line)}
td{padding:12px 16px;border-top:1px solid var(--line);vertical-align:middle}
tbody tr:first-child td{border-top:0}
tbody tr:hover td{background:#f8f9fc}
td.r,th.r{text-align:right}
td.num{font-variant-numeric:tabular-nums;font-weight:700;text-align:right;white-space:nowrap}
td.act{text-align:right;white-space:nowrap}
tfoot td{background:#f8f9fc;font-weight:700}
.proj{background:var(--card);border:1px solid var(--line);border-radius:22px;padding:22px 24px;margin-bottom:16px}
.proj-h{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;flex-wrap:wrap}
.proj-h h3{margin:0;font-size:21px;font-weight:800;letter-spacing:-.02em}
.proj-h .m{color:var(--mut)}
.stats{display:flex;gap:36px;margin:18px 0 12px;flex-wrap:wrap}
.stats div span{display:block;color:var(--mut);font-size:12.5px;font-weight:600}
.stats div b{font-size:22px;font-weight:800;letter-spacing:-.02em;font-variant-numeric:tabular-nums}
.bar{height:10px;background:#e8eaf2;border-radius:999px;overflow:hidden;margin:6px 0}
.bar i{display:block;height:100%;background:var(--navy);border-radius:999px}
.note{font-size:12.5px;color:var(--amber);margin:4px 0 8px;font-weight:600}
.note.bad{color:var(--red)}
.cal-nav{display:flex;align-items:center;gap:10px}
.cal-nav b{min-width:160px;text-align:center;font-size:17px;font-weight:800}
.cal{display:grid;grid-template-columns:repeat(7,1fr);border:1px solid var(--line);border-radius:22px;
  overflow:hidden;background:var(--card)}
.cal .dow{padding:11px 10px;font-size:12.5px;color:var(--mut);font-weight:700;border-bottom:1px solid var(--line)}
.day{min-height:108px;padding:7px;border-top:1px solid var(--line);border-left:1px solid var(--line);position:relative}
.day:nth-child(7n+1){border-left:0}
.day.out{background:#f8f9fc}
.day .n{font-size:12.5px;color:var(--mut);display:flex;justify-content:space-between;align-items:center}
.day.today .n b{background:var(--navy);color:#fff;border-radius:999px;padding:1px 8px}
.day .plus{opacity:0;border:0;background:none;color:var(--navy);cursor:pointer;font-size:17px;line-height:1;padding:0 4px;font-weight:700}
.day:hover .plus,.day .plus:focus-visible{opacity:1}
.chip{font-size:12px;border-radius:8px;padding:3px 8px;margin-top:3px;cursor:pointer;white-space:nowrap;
  overflow:hidden;text-overflow:ellipsis;font-weight:600}
.chip.en_curso{background:var(--blue-bg);color:var(--blue)}
.chip.pendiente{background:var(--amber-bg);color:var(--amber)}
.chip.emitida{background:var(--green-bg);color:var(--green)}
.chip.late{background:var(--red-bg);color:var(--red);font-weight:700}
.legend{display:flex;gap:14px;margin:14px 4px 0;font-size:12.5px;color:var(--mut)}
#modal{position:fixed;inset:0;background:rgba(1,7,26,.55);backdrop-filter:blur(3px);display:none;align-items:flex-start;
  justify-content:center;padding:6vh 16px;overflow:auto;z-index:10}
#modal.open{display:flex}
.box{background:#fff;border-radius:26px;padding:26px 28px;width:100%;max-width:540px;box-shadow:0 24px 60px rgba(1,7,26,.35)}
.box h3{margin:0 0 18px;font-size:22px;font-weight:800;letter-spacing:-.02em}
.form{display:grid;gap:13px}
.form label{display:block;font-size:12.5px;color:var(--mut);margin-bottom:4px;font-weight:600}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.check{display:flex!important;align-items:center;gap:8px;color:var(--ink)!important;font-size:14px!important}
.check input{width:auto}
.hint{font-size:12.5px;color:var(--mut);margin:0}
.actions{display:flex;justify-content:flex-end;gap:8px;margin-top:22px}
#toast{position:fixed;bottom:24px;left:50%;transform:translateX(-50%);background:var(--navy);color:#fff;
  padding:11px 22px;border-radius:999px;display:none;z-index:20;font-weight:600}
#toast.bad{background:var(--red)}
@media(max-width:1380px){.kpis{grid-template-columns:repeat(3,1fr)}}
@media(max-width:1100px){.kpis{grid-template-columns:1fr 1fr}.cols{grid-template-columns:1fr}}
@media(max-width:760px){body{flex-direction:column}aside{width:auto;height:auto;position:static;padding:14px;margin:10px}
  .brand{padding-bottom:14px}nav{flex-direction:row;overflow:auto}.side-foot{display:none}main{padding:16px}h1{font-size:28px}}
 .quotePanel{margin-bottom:18px}
.quotePanel h2{font-size:17px;margin:0 0 8px}.q-toolbar h2{margin:0 auto 0 0}
.q-toolbar,.q-fields,.q-paired{display:flex;flex-wrap:wrap;gap:9px;align-items:end}
.q-toolbar{margin-bottom:14px;align-items:center}.q-fields{margin-bottom:10px}
.q-fields>div,.q-paired>div{min-width:95px;flex:1}.q-paired{flex:1.5!important}
.quotePanel input,.quotePanel select{width:100%;border:1px solid var(--line);border-radius:8px;padding:7px;background:white}
.q-fields label{display:block;color:var(--mut);font-size:12px;margin:0 0 3px}
.q-kpis,.q-facts{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:10px;margin:12px 0}
.q-kpis>div{border:1px solid var(--line);border-radius:12px;padding:12px;display:grid;gap:5px}
.q-kpis span,.q-muted{color:var(--mut);font-size:12px}.q-kpis strong{font-size:20px}
.q-scroll{overflow:auto}.q-copy{white-space:pre-wrap;overflow-wrap:anywhere}.q-facts b{display:block}
#modal .quoteEditor{max-width:850px;max-height:91vh;overflow:auto}
.q-line{display:grid;grid-template-columns:minmax(160px,3fr) repeat(4,minmax(68px,1fr)) auto;gap:6px;align-items:start;margin:8px 0}
.q-line textarea,.q-line input{width:100%}.q-estimate{margin:10px 0;text-align:right;font-weight:800}
@media(max-width:650px){.q-line{grid-template-columns:repeat(3,minmax(60px,1fr))}.q-line .q-desc{grid-column:1/-1}}
</style>
</head>
<body>
<aside>
  <div class="brand"><img src="%%LOGO_W%%" alt="Esentia"><div><b>esentia</b><span>facturación</span></div></div>
  <nav>
    <a data-v="dash" onclick="go('dash')">Panel</a>
    <a data-v="cal" onclick="go('cal')">Calendario</a>
    <a data-v="inv" onclick="go('inv')">Facturas</a>
    <a data-v="quotes" onclick="openQuote(0)">Presupuestos</a>
    <a data-v="proj" onclick="go('proj')">Proyectos</a>
    <a data-v="cli" onclick="go('cli')">Clientes</a>
  </nav>
  <div class="side-foot">Datos guardados en tu equipo.<button onclick="quit()">Cerrar programa</button></div>
</aside>
<main id="main"></main>
<div id="modal"></div>
<div id="toast"></div>

<script>
const S = {view:'dash', clients:[], projects:[], invoices:[], costs:[], quotes:[], today:'', cal:{y:0,m:0}, f:{client:'',status:'por_emitir'}, pf:''};
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const eur = n => new Intl.NumberFormat('es-ES',{style:'currency',currency:'EUR'}).format(n||0);
const pad = n => String(n).padStart(2,'0');
const iso = d => d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const parse = s => { const [y,m,d] = s.split('-').map(Number); return new Date(y,m-1,d); };
const fdate = s => s ? parse(s).toLocaleDateString('es-ES',{day:'2-digit',month:'short',year:'numeric'}) : '—';
const addDays = (s,n) => { const d = parse(s); d.setDate(d.getDate()+n); return iso(d); };
const sum = a => a.reduce((t,i) => t + (+i.amount||0), 0);
const byDate = (a,b) => a.due_date.localeCompare(b.due_date) || a.id - b.id;
const ST = {en_curso:'En curso', pendiente:'Pendiente de emitir', emitida:'Emitida'};
const client = id => S.clients.find(c => c.id === id);
const project = id => S.projects.find(p => p.id === id);
const cname = i => (client(i.client_id)||{}).name || '—';
const label = i => { const p = i.project_id ? project(i.project_id) : null;
  return [p && p.name, i.concept].filter(Boolean).join(' · ') || 'Sin concepto'; };
const isLate = i => i.status !== 'emitida' && i.due_date < S.today;
const isSoon = i => i.status !== 'emitida' && i.due_date >= S.today && i.due_date <= addDays(S.today,7);
const rel = d => { const n = Math.round((parse(d)-parse(S.today))/86400000);
  return n===0 ? 'Hoy' : n===1 ? 'Mañana' : n===-1 ? 'Ayer' : n>0 ? 'En '+n+' días' : 'Hace '+(-n)+' días'; };
function projStats(p){
  const inv = S.invoices.filter(i => i.project_id === p.id);
  const billed = sum(inv.filter(i => i.status === 'emitida'));
  const sched = sum(inv);
  const cost = sum(S.costs.filter(c => c.project_id === p.id));
  return {inv, billed, sched, cost, margin: p.total - cost, pending: Math.max(0, p.total - billed), unassigned: p.total - sched};
}

async function api(path, body){
  const r = await fetch(path, body === undefined ? {} : {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(body)});
  const j = await r.json().catch(() => ({error:'Error inesperado'}));
  if(!r.ok) throw new Error(j.error || 'Error');
  return j;
}
async function load(){
  Object.assign(S, await api('/api/data'));
  if(!S.cal.y){ const t = parse(S.today); S.cal = {y:t.getFullYear(), m:t.getMonth()}; }
  render();
}
async function act(path, body, msg){
  try { await api(path, body); await load(); if(msg) toast(msg); return true; }
  catch(e){ toast(e.message, true); return false; }
}
let tt;
function toast(m, bad){ const t = $('#toast'); t.textContent = m; t.className = bad ? 'bad' : ''; t.style.display = 'block';
  clearTimeout(tt); tt = setTimeout(() => t.style.display = 'none', 2600); }
async function quit(){
  if(!confirm('¿Cerrar el programa? Tus datos quedan guardados.')) return;
  try{ await api('/api/shutdown', {}); }catch(e){}
  document.body.innerHTML = '<p style="padding:40px;font-size:16px">Programa cerrado. Ya puedes cerrar esta pestaña.</p>';
}

/* ---------- ventana modal ---------- */
function modal(title, body, onSave, saveLabel){
  $('#modal').innerHTML = '<div class="box"><h3>'+esc(title)+'</h3><div class="form">'+body+'</div>'+
    '<div class="actions"><button class="btn ghost" onclick="closeModal()">Cancelar</button>'+
    '<button class="btn" id="msave">'+(saveLabel||'Guardar')+'</button></div></div>';
  $('#modal').classList.add('open');
  const saveButton = $('#msave');
  saveButton.onclick = async () => {
    if(saveButton.disabled) return;
    saveButton.disabled = true;
    try { if(await onSave() !== false && $('#msave') === saveButton) closeModal(); }
    finally { saveButton.disabled = false; }
  };
  const f = $('#modal input:not([type=checkbox]),#modal select'); if(f) f.focus();
}
function closeModal(){ $('#modal').classList.remove('open'); $('#modal').innerHTML = ''; }
document.addEventListener('keydown', e => {
  if(!$('#modal').classList.contains('open')) return;
  if(e.key === 'Escape') closeModal();
  if(e.key === 'Enter' && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON'){ e.preventDefault(); const b = $('#msave'); if(b) b.click(); }
});
$('#modal').addEventListener('mousedown', e => { if(e.target.id === 'modal') closeModal(); });
const fld = (l, inner) => '<div><label>'+l+'</label>'+inner+'</div>';
const v = id => $('#'+id).value;

/* ---------- formularios ---------- */
function clientForm(id){
  const c = id ? client(id) : {name:'',notes:'',recurring:0,rec_amount:'',rec_days:'1,20',rec_concept:'Servicios mensuales',rec_start:S.today,rec_end:''};
  modal(id ? 'Editar cliente' : 'Nuevo cliente',
    fld('Nombre','<input id="f_name" value="'+esc(c.name)+'">')+
    fld('Notas','<textarea id="f_notes" rows="2">'+esc(c.notes)+'</textarea>')+
    '<label class="check"><input type="checkbox" id="f_rec" '+(c.recurring?'checked':'')+'> Facturación recurrente mensual</label>'+
    '<div id="recbox" class="form" style="display:'+(c.recurring?'grid':'none')+'">'+
      '<div class="grid2">'+fld('Importe por factura (€)','<input id="f_amt" type="number" step="0.01" min="0" value="'+esc(c.rec_amount)+'">')+
      fld('Días del mes (ej. 1,20)','<input id="f_days" value="'+esc(c.rec_days)+'">')+'</div>'+
      fld('Concepto','<input id="f_concept" value="'+esc(c.rec_concept)+'">')+
      '<div class="grid2">'+fld('Desde','<input id="f_start" type="date" value="'+esc(c.rec_start||S.today)+'">')+
      fld('Hasta (opcional)','<input id="f_end" type="date" value="'+esc(c.rec_end||'')+'">')+'</div>'+
      '<p class="hint">Las facturas se crean solas para los próximos meses, sin duplicarse.</p>'+
    '</div>',
    async () => {
      const rec = $('#f_rec').checked;
      const data = {id:id||undefined, name:v('f_name').trim(), notes:v('f_notes'), recurring:rec?1:0,
        rec_amount:+v('f_amt')||0, rec_days:v('f_days'), rec_concept:v('f_concept')||'Servicios mensuales',
        rec_start:v('f_start')||S.today, rec_end:v('f_end')||null};
      if(!data.name){ toast('Escribe el nombre del cliente', true); return false; }
      if(rec && !(data.rec_amount > 0)){ toast('Indica el importe de la factura recurrente', true); return false; }
      return await act('/api/save', {entity:'client', data}, 'Cliente guardado');
    });
  $('#f_rec').onchange = e => $('#recbox').style.display = e.target.checked ? 'grid' : 'none';
}
const copts = sel => S.clients.map(c => '<option value="'+c.id+'" '+(c.id===sel?'selected':'')+'>'+esc(c.name)+'</option>').join('');
function projectForm(id){
  if(!S.clients.length){ toast('Primero crea un cliente', true); return; }
  const p = id ? project(id) : {client_id:(S.pf && +S.pf) || S.clients[0].id, name:'', kind:'', total:'', notes:''};
  modal(id ? 'Editar proyecto' : 'Nuevo proyecto',
    fld('Cliente','<select id="f_client">'+copts(p.client_id)+'</select>')+
    fld('Nombre del proyecto','<input id="f_name" value="'+esc(p.name)+'">')+
    '<div class="grid2">'+fld('Tipo','<input id="f_kind" list="kinds" value="'+esc(p.kind)+'"><datalist id="kinds"><option>Diseño web</option><option>Marketing</option><option>Formación</option><option>Redes sociales</option><option>Otro</option></datalist>')+
    fld('Presupuesto total (€)','<input id="f_total" type="number" step="0.01" min="0" value="'+esc(p.total)+'">')+'</div>'+
    fld('Notas','<textarea id="f_notes" rows="2">'+esc(p.notes)+'</textarea>'),
    async () => {
      const data = {id:id||undefined, client_id:+v('f_client'), name:v('f_name').trim(), kind:v('f_kind'), total:+v('f_total')||0, notes:v('f_notes')};
      if(!data.name){ toast('Escribe el nombre del proyecto', true); return false; }
      return await act('/api/save', {entity:'project', data}, 'Proyecto guardado');
    });
}
function invForm(id, pre){
  const invoice = id && S.invoices.find(i=>i.id===id);
  if(invoice?.quote_id) return linkedInvoiceForm(invoice);
  if(!S.clients.length){ toast('Primero crea un cliente', true); return; }
  pre = pre || {};
  const i = id ? S.invoices.find(x => x.id === id) :
    {client_id:pre.client_id||S.clients[0].id, project_id:pre.project_id||null, concept:'', amount:'', due_date:pre.due_date||S.today, status:'pendiente', issued_date:''};
  modal(id ? 'Editar factura' : 'Nueva factura / pago',
    fld('Cliente','<select id="f_client" onchange="onClient()">'+copts(i.client_id)+'</select>')+
    fld('Proyecto','<select id="f_proj" onchange="onProj()"></select>')+
    fld('Concepto','<input id="f_concept" value="'+esc(i.concept)+'" placeholder="Ej. Primer pago 50%">')+
    '<div class="grid2">'+fld('Importe (€)','<input id="f_amount" type="number" step="0.01" min="0" value="'+esc(i.amount)+'" oninput="onAmt()">')+
    '<div id="pctwrap">'+fld('% del proyecto','<input id="f_pct" type="number" step="0.01" min="0" oninput="onPct()">')+'</div></div>'+
    '<div class="grid2">'+fld('Fecha prevista','<input id="f_date" type="date" value="'+esc(i.due_date)+'">')+
    fld('Estado','<select id="f_status" onchange="onStatus()">'+Object.keys(ST).map(k => '<option value="'+k+'" '+(i.status===k?'selected':'')+'>'+ST[k]+'</option>').join('')+'</select>')+'</div>'+
    '<div id="issuedwrap">'+fld('Fecha de emisión','<input id="f_issued" type="date" value="'+esc(i.issued_date||S.today)+'">')+'</div>',
    async () => {
      const proj = v('f_proj') ? +v('f_proj') : null;
      const st = v('f_status');
      const data = {id:id||undefined, client_id:+v('f_client'), project_id:proj, concept:v('f_concept').trim(),
        amount:+v('f_amount')||0, due_date:v('f_date'), status:st, issued_date: st==='emitida' ? v('f_issued') : null};
      if(!data.due_date){ toast('Indica la fecha prevista', true); return false; }
      if(!(data.amount > 0)){ toast('Indica el importe', true); return false; }
      return await act('/api/save', {entity:'invoice', data}, 'Factura guardada');
    });
  window._inv = {project_id: i.project_id};
  onClient(); onStatus();
}
function onClient(){
  const cid = +v('f_client'), cur = window._inv && window._inv.project_id;
  $('#f_proj').innerHTML = '<option value="">— Sin proyecto (factura suelta) —</option>' +
    S.projects.filter(p => p.client_id === cid).map(p => '<option value="'+p.id+'" '+(p.id===cur?'selected':'')+'>'+esc(p.name)+'</option>').join('');
  window._inv.project_id = null;
  onProj();
}
function onProj(){
  const p = v('f_proj') ? project(+v('f_proj')) : null;
  $('#pctwrap').style.visibility = p ? 'visible' : 'hidden';
  if(p) onAmt();
}
function onAmt(){ const p = v('f_proj') ? project(+v('f_proj')) : null;
  if(p && p.total > 0) $('#f_pct').value = (Math.round((+v('f_amount')||0)/p.total*10000)/100) || ''; }
function onPct(){ const p = project(+v('f_proj')); if(p) $('#f_amount').value = Math.round(p.total*(+v('f_pct')||0))/100 || ''; }
function onStatus(){ $('#issuedwrap').style.display = v('f_status')==='emitida' ? 'block' : 'none'; }

function splitForm(pid){
  const p = project(pid), st = projStats(p);
  if(st.unassigned <= 0){ toast('Este proyecto ya tiene todo el importe repartido en pagos', true); return; }
  modal('Dividir en pagos: '+p.name,
    '<p class="hint">Se reparten '+eur(st.unassigned)+' (importe aún sin asignar) a partes iguales. Después puedes editar cada pago.</p>'+
    '<div class="grid2">'+fld('Número de pagos','<input id="f_n" type="number" min="1" max="60" value="2">')+
    fld('Cada cuántos meses','<input id="f_every" type="number" min="0" max="12" value="1">')+'</div>'+
    fld('Fecha del primer pago','<input id="f_start" type="date" value="'+S.today+'">'),
    async () => act('/api/split', {project_id:pid, n:+v('f_n'), every:+v('f_every'), start:v('f_start')}, 'Pagos creados'),
    'Crear pagos');
}

/* ---------- costes del proyecto ---------- */
function costsModal(pid){
  const p = project(pid); if(!p){ closeModal(); return; }
  const cs = S.costs.filter(c => c.project_id === pid);
  const tot = sum(cs), marg = p.total - tot, pc = p.total > 0 ? Math.round(marg/p.total*1000)/10 : 0;
  $('#modal').innerHTML = '<div class="box"><h3>Costes: '+esc(p.name)+'</h3><div class="form">'+
    '<div class="stats" style="margin:0 0 4px"><div><span>Presupuesto</span><b>'+eur(p.total)+'</b></div>'+
    '<div><span>Costes</span><b>'+eur(tot)+'</b></div>'+
    '<div><span>Rentabilidad</span><b style="color:'+(marg<0?'var(--red)':'var(--green)')+'">'+eur(marg)+'</b>'+(p.total>0?' <small style="color:var(--mut)">'+pc+' %</small>':'')+'</div></div>'+
    (cs.length ? '<div>'+cs.map(c => '<div class="li"><div class="li-main"><b>'+esc(c.concept||'Coste')+'</b></div><div class="amt">'+eur(c.amount)+'</div>'+
      '<button class="btn sm ghost del" onclick="delCost('+pid+','+c.id+')">Eliminar</button></div>').join('')+'</div>' : '<p class="empty">Aún no hay costes. Añade el primero abajo.</p>')+
    '<div style="display:grid;grid-template-columns:1fr 130px auto;gap:8px;align-items:end">'+
      fld('Concepto','<input id="f_cc" placeholder="Ej. Dominio, freelance, licencia..." onkeydown="if(event.key===\'Enter\')addCost('+pid+')">')+
      fld('Importe (€)','<input id="f_ca" type="number" step="0.01" min="0" onkeydown="if(event.key===\'Enter\')addCost('+pid+')">')+
      '<button class="btn" onclick="addCost('+pid+')">Añadir</button></div>'+
    '</div><div class="actions"><button class="btn ghost" onclick="closeModal()">Cerrar</button></div></div>';
  $('#modal').classList.add('open');
  const f = $('#f_cc'); if(f) f.focus();
}
async function addCost(pid){
  const amount = +v('f_ca') || 0;
  if(!(amount > 0)){ toast('Indica el importe del coste', true); return; }
  if(await act('/api/save', {entity:'cost', data:{project_id:pid, concept:v('f_cc').trim(), amount}}, 'Coste añadido')) costsModal(pid);
}
async function delCost(pid, id){ if(await act('/api/delete', {entity:'cost', id}, 'Coste eliminado')) costsModal(pid); }

/* ---------- acciones ---------- */
const issue = id => act('/api/save', {entity:'invoice', data:{id, status:'emitida', issued_date:S.today}}, 'Marcada como emitida');
function del(entity, id, msg){ if(confirm(msg)) act('/api/delete', {entity, id}, 'Eliminado'); }
const delInv = id => del('invoice', id, '¿Eliminar esta factura/pago?');
const delProj = id => del('project', id, '¿Eliminar el proyecto y todos sus pagos (también los emitidos)?');
const delCli = id => del('client', id, '¿Eliminar el cliente con todos sus proyectos y facturas?');

/* ---------- vistas ---------- */
const head = (t, sub, actions) => '<div class="head"><div><h1>'+t+'</h1>'+(sub?'<p class="sub">'+sub+'</p>':'')+'</div><div class="hactions">'+(actions||'')+'</div></div>';
const pill = i => '<span class="pill '+i.status+'">'+ST[i.status]+'</span>'+(isLate(i)?'<span class="tag late">Atrasada</span>':'');
const issueBtn = i => i.status !== 'emitida' ? '<button class="btn sm ok" onclick="issue('+i.id+')">Marcar emitida</button> ' : '';
const rowBtns = i => issueBtn(i)+collectionButton(i)+' <button class="btn sm ghost" onclick="invForm('+i.id+')">Editar</button> '+
  (i.quote_id&&i.status==='emitida'?'':'<button class="btn sm ghost del" onclick="delInv('+i.id+')">Eliminar</button>');

function liRow(i){
  return '<div class="li"><div class="li-main"><b>'+esc(cname(i))+'</b><span>'+esc(label(i))+'</span></div>'+
    '<div class="li-date '+(isLate(i)?'red':'')+'">'+rel(i.due_date)+'<br><small>'+fdate(i.due_date)+'</small></div>'+
    '<div class="amt">'+eur(i.amount)+'</div>'+(i.status!=='emitida'?'<button class="btn sm ok" onclick="issue('+i.id+')">Marcar emitida</button>':'')+'</div>';
}

function dashView(){
  if(!S.clients.length) return head('Panel','Bienvenida') +
    '<div class="panel"><p class="empty">Aún no hay datos. Empieza creando tu primer cliente.</p><button class="btn" onclick="clientForm()">Nuevo cliente</button></div>';
  const open = S.invoices.filter(i => i.status !== 'emitida');
  const loose = sum(open.filter(i => !i.project_id));
  const projP = S.projects.reduce((t,p) => t + projStats(p).pending, 0);
  const unas = S.projects.reduce((t,p) => t + Math.max(0, projStats(p).unassigned), 0);
  const pend = loose + projP;
  const costP = S.projects.reduce((t,p) => projStats(p).pending > 0 ? t + projStats(p).cost : t, 0);
  const rent = pend - costP;
  const late = open.filter(isLate);
  const emitted = S.invoices.filter(i => i.status === 'emitida');
  const dm = i => (i.issued_date || i.due_date);
  const mes = sum(emitted.filter(i => dm(i).slice(0,7) === S.today.slice(0,7)));
  const anio = sum(emitted.filter(i => dm(i).slice(0,4) === S.today.slice(0,4)));
  const cur = open.filter(i => i.status === 'en_curso');
  const alerts = late.sort(byDate).concat(open.filter(isSoon).sort(byDate));
  const next = open.filter(i => i.due_date >= S.today).sort(byDate).slice(0,8);
  const live = S.projects.filter(p => projStats(p).pending > 0).slice(0,6);
  return head('Panel', fdate(S.today), '<button class="btn" onclick="invForm()">Nueva factura</button>')+
  '<div class="kpis">'+
    '<div class="kpi main"><div class="l">Pendiente de emitir</div><div class="v">'+eur(loose+projP)+'</div><div class="s">'+(unas>0?eur(unas)+' sin fecha asignada':'Todo con fecha asignada')+'</div></div>'+
    '<div class="kpi rent '+(rent<0?'neg':'')+'"><div class="l">Rentabilidad pendiente</div><div class="v">'+eur(rent)+'</div><div class="s">'+eur(pend)+' pendiente − '+eur(costP)+' costes'+(pend>0?' · '+Math.round(rent/pend*100)+' %':'')+'</div></div>'+
    '<div class="kpi '+(late.length?'warn':'')+'"><div class="l">Atrasadas</div><div class="v">'+late.length+'</div><div class="s">'+eur(sum(late))+'</div></div>'+
    '<div class="kpi"><div class="l">Emitido este mes</div><div class="v">'+eur(mes)+'</div><div class="s">'+eur(anio)+' en el año</div></div>'+
    '<div class="kpi"><div class="l">Trabajos en curso</div><div class="v">'+cur.length+'</div><div class="s">'+eur(sum(cur))+'</div></div>'+
  '</div><div class="cols"><div>'+
    '<div class="panel"><h2>Avisos (atrasadas y próximos 7 días)</h2>'+(alerts.length?alerts.map(liRow).join(''):'<p class="empty">Todo al día.</p>')+'</div>'+
    '<div class="panel"><h2>Próximas fechas de facturación</h2>'+(next.length?next.map(liRow).join(''):'<p class="empty">No hay fechas próximas.</p>')+'</div>'+
  '</div><div>'+
    '<div class="panel"><h2>Proyectos con importe pendiente</h2>'+(live.length?live.map(p => {
      const st = projStats(p), pc = p.total>0 ? Math.min(100, st.billed/p.total*100) : 0;
      return '<div class="li" style="flex-direction:column;align-items:stretch;gap:2px"><div style="display:flex;justify-content:space-between"><b>'+esc(p.name)+'</b><span class="amt">'+eur(st.pending)+'</span></div>'+
        '<span style="color:var(--mut);font-size:12.5px">'+esc((client(p.client_id)||{}).name)+' · facturado '+eur(st.billed)+' de '+eur(p.total)+'</span><div class="bar"><i style="width:'+pc+'%"></i></div></div>';
    }).join(''):'<p class="empty">No hay proyectos pendientes.</p>')+'</div>'+
  '</div></div>';
}

function calView(){
  const {y,m} = S.cal, first = new Date(y,m,1), off = (first.getDay()+6)%7, nd = new Date(y,m+1,0).getDate();
  const ms = y+'-'+pad(m+1);
  const inMonth = S.invoices.filter(i => i.due_date.slice(0,7) === ms);
  const by = {}; inMonth.forEach(i => (by[i.due_date] = by[i.due_date] || []).push(i));
  let cells = '';
  ['Lun','Mar','Mié','Jue','Vie','Sáb','Dom'].forEach(d => cells += '<div class="dow">'+d+'</div>');
  const total = Math.ceil((off+nd)/7)*7;
  for(let k = 0; k < total; k++){
    const d = k-off+1;
    if(d < 1 || d > nd){ cells += '<div class="day out"></div>'; continue; }
    const ds = ms+'-'+pad(d);
    cells += '<div class="day '+(ds===S.today?'today':'')+'"><div class="n"><b>'+d+'</b><button class="plus" title="Añadir" onclick="invForm(null,{due_date:\''+ds+'\'})">+</button></div>'+
      (by[ds]||[]).map(i => '<div class="chip '+(isLate(i)?'late':i.status)+'" title="'+esc(cname(i)+' · '+label(i)+' · '+eur(i.amount))+'" onclick="invForm('+i.id+')">'+esc(cname(i))+' · '+eur(i.amount).replace(/,00/,'')+'</div>').join('')+'</div>';
  }
  let mn = new Date(y,m,1).toLocaleDateString('es-ES',{month:'long',year:'numeric'}); mn = mn.charAt(0).toUpperCase()+mn.slice(1);
  return head('Calendario', 'Por emitir este mes: <b>'+eur(sum(inMonth.filter(i => i.status!=='emitida')))+'</b> · Emitido: <b>'+eur(sum(inMonth.filter(i => i.status==='emitida')))+'</b>',
    '<div class="cal-nav"><button class="btn ghost" onclick="calMove(-1)">‹</button><b>'+mn+'</b><button class="btn ghost" onclick="calMove(1)">›</button>'+
    '<button class="btn ghost" onclick="calToday()">Hoy</button></div>')+
    '<div class="cal">'+cells+'</div>'+
    '<div class="legend"><span><span class="pill en_curso">En curso</span></span><span><span class="pill pendiente">Pendiente</span></span><span><span class="pill emitida">Emitida</span></span><span><span class="pill" style="background:var(--red-bg);color:var(--red)">Atrasada</span></span></div>';
}
function calMove(n){ const d = new Date(S.cal.y, S.cal.m+n, 1); S.cal = {y:d.getFullYear(), m:d.getMonth()}; render(); }
function calToday(){ const t = parse(S.today); S.cal = {y:t.getFullYear(), m:t.getMonth()}; render(); }

function invView(){
  const f = S.f; let list = S.invoices.slice();
  if(f.client) list = list.filter(i => String(i.client_id) === f.client);
  if(f.status === 'por_emitir') list = list.filter(i => i.status !== 'emitida');
  else if(f.status === 'atrasadas') list = list.filter(isLate);
  else if(f.status) list = list.filter(i => i.status === f.status);
  list.sort(f.status === 'emitida' ? (a,b) => b.due_date.localeCompare(a.due_date) : byDate);
  const so = (val, t) => '<option value="'+val+'" '+(f.status===val?'selected':'')+'>'+t+'</option>';
  return head('Facturas', 'Todos los pagos y facturas programados', '<button class="btn" onclick="invForm()">Nueva factura</button>')+
    '<div class="filters"><select onchange="S.f.client=this.value;render()"><option value="">Todos los clientes</option>'+
    S.clients.map(c => '<option value="'+c.id+'" '+(f.client===String(c.id)?'selected':'')+'>'+esc(c.name)+'</option>').join('')+'</select>'+
    '<select onchange="S.f.status=this.value;render()">'+so('por_emitir','Por emitir (en curso + pendientes)')+so('','Todos los estados')+so('atrasadas','Atrasadas')+so('en_curso','En curso')+so('pendiente','Pendiente de emitir')+so('emitida','Emitidas')+'</select></div>'+
    (list.length ? '<table><thead><tr><th>Fecha</th><th>Cliente</th><th>Concepto</th><th class="r">Importe</th><th>Estado</th><th></th></tr></thead><tbody>'+
    list.map(i => '<tr><td style="white-space:nowrap">'+fdate(i.due_date)+'</td><td>'+esc(cname(i))+'</td><td>'+esc(label(i))+(i.period_key?'<span class="tag rec">recurrente</span>':'')+'</td><td class="num">'+eur(i.amount)+'</td><td>'+pill(i)+(i.status==='emitida'?'<div class="q-muted">'+collectionLabel(i)+'</div>':'')+'</td><td class="act">'+rowBtns(i)+'</td></tr>').join('')+
    '</tbody><tfoot><tr><td colspan="3">Total ('+list.length+')</td><td class="num">'+eur(sum(list))+'</td><td colspan="2"></td></tr></tfoot></table>' : '<div class="panel"><p class="empty">No hay facturas con estos filtros.</p></div>');
}

function projView(){
  let list = S.projects.slice();
  if(S.pf) list = list.filter(p => String(p.client_id) === S.pf);
  return head('Proyectos', 'Presupuestos repartidos en pagos', '<button class="btn" onclick="projectForm()">Nuevo proyecto</button>')+
    '<div class="filters"><select onchange="S.pf=this.value;render()"><option value="">Todos los clientes</option>'+
    S.clients.map(c => '<option value="'+c.id+'" '+(S.pf===String(c.id)?'selected':'')+'>'+esc(c.name)+'</option>').join('')+'</select></div>'+
    (list.length ? list.map(p => {
      const st = projStats(p), pc = p.total > 0 ? Math.min(100, st.billed/p.total*100) : 0;
      const warn = st.unassigned > 0.005 ? '<div class="note">Faltan '+eur(st.unassigned)+' por asignar a algún pago.</div>' :
        st.unassigned < -0.005 ? '<div class="note bad">Los pagos suman '+eur(-st.unassigned)+' más que el presupuesto.</div>' : '';
      return '<div class="proj"><div class="proj-h"><div><h3>'+esc(p.name)+'</h3><div class="m">'+esc((client(p.client_id)||{}).name)+(p.kind?' · '+esc(p.kind):'')+'</div></div>'+
        '<div class="hactions"><button class="btn sm ghost" onclick="invForm(null,{client_id:'+p.client_id+',project_id:'+p.id+'})">Añadir pago</button>'+
        '<button class="btn sm ghost" onclick="splitForm('+p.id+')">Dividir en pagos</button>'+
        '<button class="btn sm ghost" onclick="costsModal('+p.id+')">Costes</button>'+
        '<button class="btn sm ghost" onclick="projectForm('+p.id+')">Editar</button>'+
        '<button class="btn sm ghost del" onclick="delProj('+p.id+')">Eliminar</button></div></div>'+
        '<div class="stats"><div><span>Presupuesto</span><b>'+eur(p.total)+'</b></div><div><span>Facturado</span><b style="color:var(--green)">'+eur(st.billed)+'</b></div><div><span>Pendiente de emitir</span><b style="color:var(--amber)">'+eur(st.pending)+'</b></div>'+
        '<div><span>Costes</span><b>'+eur(st.cost)+'</b></div><div><span>Rentabilidad</span><b style="color:'+(st.margin<0?'var(--red)':'var(--green)')+'">'+eur(st.margin)+'</b></div></div>'+
        '<div class="bar"><i style="width:'+pc+'%"></i></div>'+warn+
        (st.inv.length ? '<table style="margin-top:10px"><tbody>'+st.inv.sort(byDate).map(i => '<tr><td style="white-space:nowrap">'+fdate(i.due_date)+'</td><td>'+esc(i.concept||'Pago')+'</td><td class="num">'+(p.total>0?Math.round(i.amount/p.total*1000)/10+' %':'')+'</td><td class="num">'+eur(i.amount)+'</td><td>'+pill(i)+(i.status==='emitida'?'<div class="q-muted">'+collectionLabel(i)+'</div>':'')+'</td><td class="act">'+rowBtns(i)+'</td></tr>').join('')+'</tbody></table>' : '<p class="empty">Sin pagos todavía. Usa «Añadir pago» o «Dividir en pagos».</p>')+
        '</div>';
    }).join('') : '<div class="panel"><p class="empty">No hay proyectos.</p></div>');
}

function cliView(){
  return head('Clientes', S.clients.length+' en total', '<button class="btn" onclick="clientForm()">Nuevo cliente</button>')+
    (S.clients.length ? '<table><thead><tr><th>Cliente</th><th>Facturación recurrente</th><th class="r">Proyectos</th><th class="r">Pendiente de emitir</th><th></th></tr></thead><tbody>'+
    S.clients.map(c => {
      const ps = S.projects.filter(p => p.client_id === c.id);
      const pend = ps.reduce((t,p) => t + projStats(p).pending, 0) + sum(S.invoices.filter(i => i.client_id===c.id && !i.project_id && i.status!=='emitida'));
      return '<tr><td><b>'+esc(c.name)+'</b>'+(c.notes?'<br><span style="color:var(--mut);font-size:12.5px">'+esc(c.notes)+'</span>':'')+'</td>'+
        '<td>'+(c.recurring ? eur(c.rec_amount)+' · días '+esc(c.rec_days)+(c.rec_end?' · hasta '+fdate(c.rec_end):'') : '<span style="color:var(--mut)">No</span>')+'</td>'+
        '<td class="num">'+ps.length+'</td><td class="num">'+eur(pend)+'</td>'+
        '<td class="act"><button class="btn sm ghost" onclick="clientForm('+c.id+')">Editar</button> <button class="btn sm ghost del" onclick="delCli('+c.id+')">Eliminar</button></td></tr>';
    }).join('')+'</tbody></table>' : '<div class="panel"><p class="empty">Aún no hay clientes.</p></div>');
}

const QS = {borrador:'Borrador', enviado:'Enviado', pendiente:'Pendiente de respuesta', aceptado:'Aceptado',
  rechazado:'Rechazado', caducado:'Caducado', parcial:'Facturado parcialmente', completo:'Facturado completamente'};
const Q = {id:0, client:'', number:'', status:'', from:'', until:'', period:'mes', month:'', year:'', start:'', end:''};
const quote = id => S.quotes.find(q => q.id === id);
const cents = n => eur(n / 100);
const quoteInvoiceSum = (q, emittedOnly) => q.invoices.reduce((total, i) =>
  total + ((!emittedOnly || i.status === 'emitida') ? i.total_cents : 0), 0);
function qState(q){
  const billed = quoteInvoiceSum(q, true);
  if(q.status === 'aceptado' && billed) return billed >= q.total_cents ? 'completo' : 'parcial';
  if(['enviado','pendiente'].includes(q.status) && q.valid_until < S.today) return 'caducado';
  return q.status;
}
const qPill = state => '<span class="pill '+({aceptado:'emitida', completo:'emitida', parcial:'en_curso', caducado:'pendiente'}[state]||'')+'">'+QS[state]+'</span>';
const qButton = (name, script, mode='ghost') => '<button class="btn '+mode+'" onclick="'+script+'">'+name+'</button>';
const inputQ = (name,id,value,type='text',attributes='') =>
  fld(name,'<input id="'+id+'" type="'+type+'" value="'+esc(value)+'" '+attributes+'>');
const areaQ = (name,id,value,max) => fld(name,'<textarea id="'+id+'" rows="2" maxlength="'+max+'">'+esc(value)+'</textarea>');
const qOptions = (values,selected) => Object.keys(values).map(k =>
  '<option value="'+k+'" '+(selected===k?'selected':'')+'>'+values[k]+'</option>').join('');
const qRange = (d,a,b) => d && (!a||d>=a) && (!b||d<=b);
const filtersQ = () => {
  for(const key of ['client','number','status','from','until']) Q[key]=v('qf_'+key);
  render();
};
const periodQ = () => {
  for(const key of ['month','year','start','end']){
    const el = $('#qp_'+key); if(el) Q[key]=el.value;
  }
  if($('#qp_monthPick')) Q.month=Q.year+'-'+v('qp_monthPick');
  else if(Q.year) Q.month=Q.year+'-'+(Q.month.split('-')[1]||'01');
  Q.period = v('qp_period');
  render();
};
function quoteIndicators(){
  if(!Q.month) Q.month=S.today.slice(0,7);
  if(!Q.year) Q.year=S.today.slice(0,4);
  let inPeriod;
  if(Q.period === 'mes') inPeriod=d=>Boolean(d && d.startsWith(Q.month));
  else if(Q.period === 'ano') inPeriod=d=>Boolean(d && d.startsWith(Q.year+'-'));
  else inPeriod=d=>qRange(d,Q.start,Q.end);
  const sent = S.quotes.filter(q=>inPeriod(q.sent_on));
  const accepted = S.quotes.filter(q=>q.status==='aceptado' && inPeriod(q.accepted_on));
  const sentAccepted = sent.filter(q=>q.status==='aceptado').length;
  const total = items => items.reduce((n,q)=>n+q.total_cents,0);
  const summary = [
    ['Enviados', sent.length],
    ['Total presupuestado', cents(total(S.quotes.filter(q=>q.status!=='borrador' && inPeriod(q.issued_on))))],
    ['Pendientes de respuesta', cents(total(sent.filter(q=>['enviado','pendiente'].includes(qState(q)))))],
    ['Importe aceptado', cents(total(accepted))],
    ['Aceptado por facturar', cents(accepted.reduce((n,q)=>n+q.total_cents-quoteInvoiceSum(q,true),0))],
    ['Tasa de aceptación', sent.length ? (100*sentAccepted/sent.length).toLocaleString('es-ES',{maximumFractionDigits:1})+' %' : '—']
  ];
  const change='onchange="periodQ()"';
  const months = Array.from({length:12},(_,i)=>String(i+1).padStart(2,'0'));
  const month = Q.month.split('-')[1];
  const monthFields = '<div class="q-paired">'+inputQ('Año','qp_year',Q.year,'number','min="1900" max="9999" '+change)+
    fld('Mes','<select id="qp_monthPick" onchange="periodQ()">'+months.map(m=>'<option value="'+m+'" '+(m===month?'selected':'')+'>'+
      new Intl.DateTimeFormat('es-ES',{month:'long'}).format(new Date(2020,Number(m)-1,1))+'</option>').join('')+'</select>')+'</div>';
  const periodFields = Q.period==='mes' ? monthFields
    : Q.period==='ano' ? inputQ('Año','qp_year',Q.year,'number','min="1900" max="9999" '+change)
    : inputQ('Desde','qp_start',Q.start,'date',change)+inputQ('Hasta','qp_end',Q.end,'date',change);
  return '<section class="panel quotePanel"><h2>Indicadores</h2><div class="filters q-fields">'+
    fld('Periodo','<select id="qp_period" '+change+'>'+qOptions({mes:'Mes',ano:'Año',personal:'Fechas personalizadas'},Q.period)+'</select>')+
    periodFields+'</div><div class="q-kpis">'+summary.map(([name,value])=>'<div><span>'+name+'</span><strong>'+value+'</strong></div>').join('')+
    '</div><p class="q-muted">Importes con IVA. Tasa de aceptación sobre los presupuestos enviados en el periodo. Los importes aceptados usan la fecha de aceptación.</p></section>';
}
function quoteView(){
  if(Q.id && quote(Q.id)) return quoteDetail(quote(Q.id));
  const selected = S.quotes.filter(q=>(!Q.client||String(q.client_id)===Q.client) &&
    (!Q.number||q.number.toLowerCase().includes(Q.number.toLowerCase())) &&
    (!Q.status||qState(q)===Q.status) && qRange(q.issued_on,Q.from,Q.until));
  return head('Presupuestos','Crea, prepara y sigue tus presupuestos',qButton('Nuevo presupuesto','quoteForm()',''))+
    quoteIndicators()+
    '<section class="panel quotePanel"><h2>Presupuestos registrados</h2><div class="filters q-fields">'+
    fld('Cliente','<select id="qf_client"><option value="">Todos</option>'+copts(Number(Q.client))+'</select>')+
    inputQ('Número','qf_number',Q.number)+fld('Estado','<select id="qf_status"><option value="">Todos</option>'+qOptions(QS,Q.status)+'</select>')+
    inputQ('Emitido desde','qf_from',Q.from,'date')+inputQ('Emitido hasta','qf_until',Q.until,'date')+qButton('Filtrar','filtersQ()')+'</div>'+
    (selected.length ? '<div class="q-scroll"><table><thead><tr><th>Número</th><th>Cliente</th><th>Fecha</th><th>Estado</th><th class="r">Total</th><th></th></tr></thead><tbody>'+
      selected.map(q=>'<tr><td>'+esc(q.number)+'</td><td>'+esc(q.client_name)+'</td><td>'+fdate(q.issued_on)+'</td><td>'+qPill(qState(q))+
        '</td><td class="num">'+cents(q.total_cents)+'</td><td class="act">'+qButton('Abrir','openQuote('+q.id+')','sm ghost')+'</td></tr>').join('')+
      '</tbody></table></div>' : '<p class="empty">No hay presupuestos con estos filtros.</p>')+'</section>';
}
function openQuote(id){ Q.id=id; go('quotes'); }
function nextQuoteNumber(){
  return (S.quotes.reduce((max,q)=>/^\d{1,14}$/.test(q.number)?Math.max(max,Number(q.number)):max,0)+1).toString();
}
function quoteForm(id, duplicate=false){
  const original = id ? quote(id) : null;
  const q = original ? {...original} : {client_id:0,payment:'Transferencia',lines:[{qty:1, vat:21}],payment_plan:[]};
  if(!original || duplicate){
    q.id=0; q.number=nextQuoteNumber(); q.issued_on=S.today; q.valid_until=addDays(S.today,15);
  }
  modal(duplicate ? 'Duplicar presupuesto' : q.id ? 'Editar presupuesto' : 'Nuevo presupuesto',
    '<div class="q-fields">'+inputQ('N.º de presupuesto','qe_number',q.number,'text','maxlength="40"')+
    inputQ('Fecha de emisión','qe_issued',q.issued_on,'date')+inputQ('Válido hasta','qe_until',q.valid_until,'date')+'</div>'+
    '<div class="grid2">'+fld('Cliente','<select id="qe_client" onchange="quoteClient()"><option value="0">Crear nuevo cliente</option>'+copts(q.client_id)+'</select>')+
    '<div id="qe_namewrap">'+inputQ('Nombre del nuevo cliente','qe_name','','text','maxlength="120"')+'</div>'+
    inputQ('Contacto','qe_contact',q.contact,'text','maxlength="180"')+
    inputQ('Forma de pago','qe_payment',q.payment,'text','maxlength="100"')+'</div>'+
    '<section><label>Conceptos</label><div id="qe_lines"></div>'+qButton('Añadir concepto','quoteLine()')+
    '<div class="q-estimate" id="qe_totals" aria-live="polite"></div></section>'+
    inputQ('Reparto opcional en porcentajes','qe_plan',q.payment_plan.join(' / '),'text','placeholder="Ej. 50 / 50" maxlength="150"')+
    areaQ('Condiciones de pago','qe_terms',q.terms,800)+areaQ('Observaciones para el cliente','qe_notes',q.notes,1200),
    async ()=>{
      const payload={id:q.id,revision:q.revision,number:v('qe_number'),issued_on:v('qe_issued'),valid_until:v('qe_until'),
        client_id:+v('qe_client'),client_name:v('qe_name'),contact:v('qe_contact'),payment:v('qe_payment'),
        terms:v('qe_terms'),notes:v('qe_notes'),payment_plan:v('qe_plan'),lines:readQuoteLines()};
      try{ const result=await api('/api/quote/save',payload); Q.id=result.id; await load(); toast('Presupuesto guardado'); return true; }
      catch(e){toast(e.message,true);return false;}
    });
  $('#modal .box').classList.add('quoteEditor');
  q.lines.forEach(line=>quoteLine(line));
  quoteClient(false);
}
function quoteClient(refresh=true){
  const id=+v('qe_client');
  $('#qe_namewrap').hidden=Boolean(id);
  if(refresh) $('#qe_contact').value=client(id)?.contact||'';
}
function quoteLine(line={}){
  const list=$('#qe_lines');
  if(list.children.length>=80) return;
  const field=(label,name,value,step,max)=>'<label>'+label+'<input data-key="'+name+'" type="number" min="0" max="'+max+'" step="'+step+'" value="'+esc(value)+'"></label>';
  const row=document.createElement('div'); row.className='q-line';
  row.innerHTML='<label class="q-desc">Descripción<textarea data-key="description" rows="2" maxlength="450">'+esc(line.description)+'</textarea></label>'+
    field('Uds.','qty',line.qty??1,0.001,100000)+field('Precio sin IVA','price',line.price??'',0.01,100000000)+
    field('Dto. %','discount',line.discount??0,0.01,100)+field('IVA %','vat',line.vat??21,0.01,100)+
    '<button class="btn ghost sm" type="button" aria-label="Quitar concepto" title="Quitar concepto">×</button>';
  row.querySelector('button').onclick=()=>{if(list.children.length>1){ row.remove(); quoteEstimate(); }};
  row.oninput=quoteEstimate;
  list.appendChild(row); quoteEstimate();
}
function readQuoteLines(){
  return [...document.querySelectorAll('.q-line')].map(row=>Object.fromEntries(
    [...row.querySelectorAll('[data-key]')].map(el=>[el.dataset.key,el.value || (el.dataset.key==='discount'?'0':'')])));
}
function quoteEstimate(){
  let base=0, tax=0;
  for(const i of readQuoteLines()){
    const subtotal=Math.round(Number(i.qty)*Number(i.price)*(100-Number(i.discount))+1e-8);
    base+=subtotal; tax+=Math.round(subtotal*Number(i.vat)/100+1e-8);
  }
  $('#qe_totals').textContent='Subtotal '+cents(base)+' · IVA '+cents(tax)+' · Total '+cents(base+tax);
}
function quoteStatus(id){
  const q=quote(id), labels=Object.fromEntries(Object.entries(QS).slice(0,6));
  modal('Actualizar estado',fld('Estado','<select id="qs_state" onchange="showAcceptDate()">'+qOptions(labels,q.status)+'</select>')+
    inputQ('Fecha de envío','qs_sent',q.sent_on,'date')+
    '<div id="qs_accepted">'+inputQ('Fecha de aceptación','qs_accept',q.accepted_on||S.today,'date')+'</div>',
    ()=>act('/api/quote/status',{id,revision:q.revision,status:v('qs_state'),sent_on:v('qs_sent'),accepted_on:v('qs_accept')},'Estado actualizado'));
  showAcceptDate();
}
function showAcceptDate(){
  const state=v('qs_state');
  $('#qs_accepted').hidden=state!=='aceptado';
  if(['enviado','pendiente'].includes(state)&&!v('qs_sent')) $('#qs_sent').value=S.today;
}
function quoteNote(id){
  modal('Añadir seguimiento',areaQ('Nota interna','qn_note','',1000),
    ()=>act('/api/quote/note',{id,note:v('qn_note')},'Seguimiento guardado'));
}
function quotePay(id){
  const q=quote(id), left=q.total_cents-quoteInvoiceSum(q,false);
  const proposed=Math.min(left,q.payments[q.invoices.length]??left);
  const amt=(proposed/100).toFixed(2);
  modal('Preparar factura', '<p>Disponible para asignar con IVA <b>'+cents(left)+'</b></p><div class="grid2">'+
    inputQ('Porcentaje del presupuesto','qp_pct',(proposed*100/q.total_cents).toFixed(2),'number','min="0.01" max="100" step="0.01" oninput="payFromPercent('+id+')"')+
    inputQ('Importe con IVA','qp_amt',amt,'number','min="0.01" step="0.01" oninput="payFromAmount('+id+')"')+'</div>'+
    qButton('Usar todo el saldo','useQuoteBalance('+id+')','sm ghost')+
    inputQ('Fecha prevista','qp_due',S.today,'date')+'<p class="q-muted">Se añadirá a Facturas como pendiente de emitir.</p>',
    ()=>act('/api/quote/installment',{id,revision:q.revision,amount:v('qp_amt'),due_date:v('qp_due')},'Factura preparada'),
    'Confirmar factura');
}
function payFromPercent(id){
  $('#qp_amt').value=(Math.round(quote(id).total_cents*Number(v('qp_pct'))/100)/100).toFixed(2);
}
function payFromAmount(id){
  $('#qp_pct').value=(Number(v('qp_amt'))*10000/quote(id).total_cents).toFixed(2);
}
function useQuoteBalance(id){
  const q=quote(id);
  $('#qp_amt').value=((q.total_cents-quoteInvoiceSum(q,false))/100).toFixed(2); payFromAmount(id);
}
const collectionLabel = i => i.status!=='emitida' ? 'Por emitir' : i.collected_on ? 'Cobrada' : 'Pendiente de cobro';
const collectionButton = i => i.status==='emitida' ? qButton(i.collected_on?'Marcar pendiente':'Marcar cobrada',
  'changeCollection('+i.id+','+!i.collected_on+')','sm ghost') : '';
const changeCollection = (id,collected) => act('/api/invoice/collection',{id,collected},'Cobro actualizado');
function linkedInvoiceForm(i){
  modal('Factura vinculada', '<p>'+esc(i.concept)+' · <b>'+eur(i.amount)+'</b></p>'+
    inputQ('Fecha prevista','qi_due',i.due_date,'date')+
    (i.status==='emitida' ? '<p>Emitida el '+fdate(i.issued_date)+'</p>' : ''),
    ()=>act('/api/save',{entity:'invoice',data:{id:i.id,due_date:v('qi_due')}},'Factura guardada'));
}
const docLink = (href,label) => '<a class="btn ghost sm" href="'+href+'">'+label+'</a>';
function quoteDetail(q){
  const billed=quoteInvoiceSum(q,true), reserved=quoteInvoiceSum(q,false);
  const collected=q.invoices.filter(i=>i.collected_on).reduce((t,i)=>t+i.total_cents,0);
  const actions=qButton('Volver','openQuote(0)')+qButton('Duplicar','quoteForm('+q.id+',true)')+
    (q.status!=='aceptado'?qButton('Editar','quoteForm('+q.id+')'):'');
  const url='/documento/'+q.id+'/';
  return head('Presupuesto '+esc(q.number),esc(q.client_name),actions)+
    '<section class="panel quotePanel"><div class="q-toolbar">'+qPill(qState(q))+
    (!q.invoices.length?qButton('Cambiar estado','quoteStatus('+q.id+')','sm ghost'):'')+
    docLink(url+'presupuesto.xlsx','Excel editable')+docLink(url+'presupuesto.pdf','Descargar PDF')+
    '<a class="btn ghost sm" href="'+url+'imprimir" target="_blank" rel="noopener">Imprimir</a></div>'+
    '<div class="q-kpis">'+[['Presupuestado',q.total_cents],['Facturado',billed],['Por facturar',q.total_cents-billed],['Cobrado',collected]]
      .map(([label,value])=>'<div><span>'+label+'</span><strong>'+cents(value)+'</strong></div>').join('')+'</div>'+
    '<div class="q-facts"><div><b>Emisión</b> '+fdate(q.issued_on)+'</div><div><b>Válido hasta</b> '+fdate(q.valid_until)+'</div><div><b>Envío</b> '+fdate(q.sent_on)+
    '</div><div><b>Aceptación</b> '+fdate(q.accepted_on)+'</div><div><b>Contacto</b> '+esc(q.contact||'—')+'</div><div><b>Forma de pago</b> '+esc(q.payment||'—')+'</div></div>'+
    (q.terms?'<p class="q-copy"><b>Condiciones de pago</b><br>'+esc(q.terms)+'</p>':'')+
    (q.notes?'<p class="q-copy"><b>Observaciones</b><br>'+esc(q.notes)+'</p>':'')+
    (q.payments.length?'<p><b>Reparto previsto</b> '+q.payment_plan.map((pc,x)=>pc+' % · '+cents(q.payments[x])).join(' / ')+'</p>':'')+
    '<div class="q-scroll"><table><thead><tr><th>Descripción</th><th>Uds.</th><th>Precio unitario</th><th>Dto.</th><th>IVA</th><th class="r">Total</th></tr></thead><tbody>'+
    q.lines.map(i=>'<tr><td class="q-copy">'+esc(i.description)+'</td><td>'+esc(i.qty)+'</td><td>'+eur(i.price)+'</td><td>'+esc(i.discount)+
      ' %</td><td>'+esc(i.vat)+' %</td><td class="num">'+cents(i.base_cents+i.tax_cents)+'</td></tr>').join('')+
    '</tbody></table></div><p>Subtotal <b>'+cents(q.base_cents)+'</b> · IVA <b>'+cents(q.tax_cents)+'</b></p></section>'+
    '<section class="panel quotePanel"><div class="q-toolbar"><h2>Facturas vinculadas</h2>'+
    (q.status==='aceptado'&&reserved<q.total_cents?qButton('Preparar factura','quotePay('+q.id+')',''):'')+'</div>'+
    (reserved>billed?'<p>'+cents(reserved-billed)+' preparados y pendientes de emitir.</p>':'')+
    (q.invoices.length?'<div class="q-scroll"><table><thead><tr><th>Concepto</th><th>Fecha</th><th>Importe</th><th>Cobro</th><th></th></tr></thead><tbody>'+
      q.invoices.map(i=>'<tr><td>'+esc(i.concept)+'</td><td>'+fdate(i.issued_date||i.due_date)+'</td><td>'+cents(i.total_cents)+'</td><td>'+collectionLabel(i)+
        '</td><td class="act">'+docLink('/documento/'+i.id+'/factura.pdf','Borrador PDF')+' '+issueBtn(i)+' '+collectionButton(i)+'</td></tr>').join('')+
      '</tbody></table></div>':'<p class="empty">Sin facturas vinculadas.</p>')+'</section>'+
    '<section class="panel quotePanel"><div class="q-toolbar"><h2>Seguimiento</h2>'+qButton('Añadir nota','quoteNote('+q.id+')','sm ghost')+'</div>'+
    (q.notes_log.length?q.notes_log.map(n=>'<p class="q-copy"><b>'+fdate(n.entered_on)+'</b><br>'+esc(n.note)+'</p>').join(''):'<p class="empty">Sin notas de seguimiento.</p>')+'</section>';
}

function go(view){ S.view = view; render(); window.scrollTo(0,0); }
function render(){
  document.querySelectorAll('nav a').forEach(a => a.classList.toggle('on', a.dataset.v === S.view));
  $('#main').innerHTML = ({dash:dashView, cal:calView, inv:invView, quotes:quoteView, proj:projView, cli:cliView})[S.view]();
}
load().catch(e => $('#main').innerHTML = '<p>No se pudieron cargar los datos: '+esc(e.message)+'</p>');
</script>
</body>
</html>
"""
HTML = HTML.replace("%%LOGO_W%%", LOGO_W).replace("%%FAV%%", FAV)


# ───────────────────────────── Arranque ─────────────────────────────

def main():
    init_db()
    backup()
    srv = None
    for port in range(PORT, PORT + 20):
        try:
            srv = Server((HOST, port), Handler)
            break
        except OSError:
            continue
    if srv is None:
        print("No se pudo abrir ningún puerto local. Cierra otras copias del programa.")
        return
    url = "http://%s:%d/" % (HOST, srv.server_port)
    print("Facturación Esentia en marcha:", url)
    print("Para cerrar: botón 'Cerrar programa' en la web, o Ctrl+C aquí.")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    srv.server_close()


if __name__ == "__main__":
    main()
