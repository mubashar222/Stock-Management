"""Warehouse User ke naye products: pehle PENDING, Admin approve kare to hi save hon."""
import db_config as sqlite3
from datetime import date

import pandas as pd
import streamlit as st

import inventory_core as inv

FIELDS = ["name", "sku", "ptype", "unit", "min_stock", "rate", "variant", "lot",
          "wid", "qty", "supplier", "day", "remarks"]


@st.cache_resource(show_spinner=False)
def _ensure_schema(db_path):
    c = sqlite3.connect(db_path)
    try:
        c.execute("""CREATE TABLE IF NOT EXISTS product_requests (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT, sku TEXT, ptype TEXT, unit TEXT, min_stock REAL, rate REAL,
        variant TEXT, lot TEXT, wid INTEGER, qty REAL, supplier TEXT, day TEXT, remarks TEXT,
        status TEXT NOT NULL DEFAULT 'PENDING', requested_by TEXT,
        requested_at TEXT DEFAULT (datetime('now','localtime')),
        reviewed_by TEXT, reviewed_at TEXT, reason TEXT)""")
        c.commit()
        return True
    finally:
        c.close()

def _connect(db_path):
    _ensure_schema(db_path)
    return sqlite3.connect(db_path)


def submit(db_path, items, user):
    """Saari rows ek saath save hoti hain; koi masla ho to kuch save nahi hota."""
    c = _connect(db_path)
    try:
        with c:
            for x in items:
                if c.execute("SELECT 1 FROM products WHERE sku=? COLLATE NOCASE", (x["sku"],)).fetchone():
                    raise ValueError(f"SKU {x['sku']} already exists.")
                if c.execute("""SELECT 1 FROM product_requests WHERE status='PENDING' AND wid=?
                        AND sku=? COLLATE NOCASE AND variant=? COLLATE NOCASE AND lot=? COLLATE NOCASE""",
                             (x["wid"], x["sku"], x["variant"], x["lot"])).fetchone():
                    raise ValueError(f"SKU {x['sku']} / lot {x['lot']} already has a pending request.")
                c.execute(f"INSERT INTO product_requests({','.join(FIELDS)},requested_by) "
                          f"VALUES ({','.join('?' * (len(FIELDS) + 1))})",
                          [x.get(f) for f in FIELDS] + [user])
    finally:
        c.close()


def pending_count(db_path):
    c = _connect(db_path)
    try:
        return c.execute("SELECT COUNT(*) FROM product_requests WHERE status='PENDING'").fetchone()[0]
    finally:
        c.close()


def send_rows_button(db_path, rows, user):
    """Excel upload mein jo products naye hain unko Admin approval ke liye bhejta hai."""
    st.warning(f"{len(rows)} row(s) contain new products. These will be added after Admin approval.")
    st.dataframe(pd.DataFrame(rows)[["sku", "name", "variant", "lot", "qty"]], hide_index=True)
    if st.button(f"Send {len(rows)} new product row(s) to Admin", key="pr_send_excel", type="primary"):
        try:
            submit(db_path, rows, user)
        except ValueError as e:
            st.error(str(e))
        else:
            st.success("Request submitted for Admin approval.")


def approve(db_path, request_id, admin, calc_rate):
    c = _connect(db_path)
    try:
        c.execute("BEGIN IMMEDIATE")
        row = c.execute(f"SELECT {','.join(FIELDS)},status FROM product_requests WHERE id=?",
                        (request_id,)).fetchone()
        if not row or row[-1] != "PENDING":
            raise ValueError("This request is not pending.")
        x = dict(zip(FIELDS, row))

        p = c.execute("SELECT id,name,unit,active FROM products WHERE sku=? COLLATE NOCASE",
                      (x["sku"],)).fetchone()
        if p:   # isi SKU ki doosri variant/lot row pehle approve ho chuki ho
            if p[1].casefold() != x["name"].casefold() or p[2] != x["unit"] or not p[3]:
                raise ValueError("This SKU belongs to another or archived product. Reject the request.")
            pid = p[0]
        else:
            pid = c.execute("INSERT INTO products(name,sku,product_type,unit,min_stock,unit_cost,active) "
                            "VALUES (?,?,?,?,?,0,1)",
                            (x["name"], x["sku"], x["ptype"], x["unit"], x["min_stock"])).lastrowid

        v = c.execute("SELECT id FROM product_variants WHERE product_id=? AND variant_code=? COLLATE NOCASE",
                      (pid, x["variant"])).fetchone()
        vid = v[0] if v else c.execute("INSERT INTO product_variants(product_id,variant_code) VALUES (?,?)",
                                       (pid, x["variant"])).lastrowid
        c.execute("INSERT OR IGNORE INTO warehouse_products(warehouse_id,product_id,active) VALUES (?,?,1)",
                  (x["wid"], pid))
        c.execute("UPDATE warehouse_products SET active=1 WHERE warehouse_id=? AND product_id=?", (x["wid"], pid))
        if x["supplier"] and not c.execute("SELECT 1 FROM suppliers WHERE name=? COLLATE NOCASE AND active=1",
                                           (x["supplier"],)).fetchone():
            c.execute("INSERT INTO suppliers(name,active) VALUES (?,1)", (x["supplier"],))

        qty = float(x["qty"] or 0)
        if qty > 0 and x["rate"]:
            c.execute("UPDATE products SET unit_cost=? WHERE id=?", (calc_rate(c, pid, qty, x["rate"]), pid))
        elif x["rate"] and not p:
            c.execute("UPDATE products SET unit_cost=? WHERE id=?", (x["rate"], pid))
        lot_id = inv._get_or_create_lot(c, x["wid"], pid, vid, x["lot"])
        if qty > 0:
            inv._post(c, x["wid"], pid, vid, lot_id, "IN", qty, x["unit"], x["supplier"] or "",
                      x["lot"], x["remarks"] or "Approved product request", x["day"])

        c.execute("UPDATE product_requests SET status='APPROVED', reviewed_by=?, "
                  "reviewed_at=datetime('now','localtime') WHERE id=?", (admin, request_id))
        inv._audit(c, admin, "Product Request Approved", f"#{request_id} {x['sku']} {x['name']} qty {qty:g}")
        c.commit()
    except Exception:
        c.rollback()
        raise
    finally:
        c.close()


def reject(db_path, request_id, admin, reason):
    c = _connect(db_path)
    try:
        with c:
            c.execute("UPDATE product_requests SET status='REJECTED', reviewed_by=?, "
                      "reviewed_at=datetime('now','localtime'), reason=? WHERE id=? AND status='PENDING'",
                      (admin, reason, request_id))
    finally:
        c.close()


def render(db_path, role, user, warehouse_id, calc_rate):
    st.subheader("🆕 Product Requests")
    msg = st.session_state.pop("pr_msg", None)
    if msg:
        st.success(msg)

    if role != "Admin":
        with st.form("pr_form", clear_on_submit=True):
            a, b = st.columns(2)
            name = a.text_input("Product Name *")
            sku = b.text_input("Product SKU *")
            c, d, e = st.columns(3)
            ptype = c.selectbox("Product Type", ["IMPORT", "TOLLING", "LOCAL"])
            unit = d.selectbox("Unit", ["PCS", "KG", "BOX", "SET", "METER", "OTHER"])
            minimum = e.number_input("Minimum Stock", min_value=0, step=1)
            f, g = st.columns(2)
            variant = f.text_input("Variant Number *")
            lot = g.text_input("Lot Number *")
            h, i, j = st.columns(3)
            qty = h.number_input("Quantity (optional)", min_value=0.0, step=1.0)
            rate = i.number_input("Rate per unit, PKR (optional)", min_value=0.0, step=1.0)
            supplier = j.text_input("Supplier (optional)")
            received = st.date_input("Received Date", value=date.today(), max_value=date.today())
            send = st.form_submit_button("Submit for Admin Approval", use_container_width=True)
        if send:
            if not all(t.strip() for t in (name, sku, variant, lot)):
                st.error("Name, SKU, variant and lot are required.")
            else:
                item = dict(name=name.strip(), sku=sku.strip(), ptype=ptype, unit=unit, min_stock=minimum,
                            rate=rate, variant=variant.strip().upper(), lot=lot.strip().upper(),
                            wid=warehouse_id, qty=qty, supplier=supplier.strip(),
                            day=received.isoformat(), remarks="")
                try:
                    submit(db_path, [item], user)
                except ValueError as e:
                    st.error(str(e))
                else:
                    st.success("Request submitted for Admin approval.")

    c = _connect(db_path)
    df = pd.read_sql_query("""SELECT r.id ID, r.status Status, r.requested_by Requested_By, w.name Warehouse,
        r.sku SKU, r.name Product, r.ptype Type, r.unit Unit, r.variant Variant, r.lot Lot,
        r.qty Quantity, r.rate Rate, r.min_stock Min_Stock, r.supplier Supplier, r.day Date,
        r.reviewed_by Reviewed_By, r.reason Reason
        FROM product_requests r JOIN warehouses w ON w.id=r.wid
        WHERE ?='Admin' OR r.wid=? ORDER BY r.id DESC""", c, params=(role, warehouse_id))
    c.close()
    st.dataframe(df, hide_index=True, use_container_width=True)

    pending = df[df["Status"] == "PENDING"]
    if role != "Admin" or pending.empty:
        return
    st.markdown("#### Approval")
    picks = st.multiselect("Select requests", pending["ID"].tolist(),
                           format_func=lambda i: "#{ID} | {SKU} | {Product} | {Lot} | {Warehouse}".format(
                               **pending[pending["ID"] == i].iloc[0].to_dict()))
    reason = st.text_input("Rejection reason (required for rejection)")
    a, b = st.columns(2)
    yes = a.button("Approve", type="primary", use_container_width=True, disabled=not picks)
    no = b.button("Reject", use_container_width=True, disabled=not picks)
    if no and not reason.strip():
        st.error("Enter a rejection reason.")
    elif yes or no:
        done = 0
        for rid in map(int, picks):
            try:
                if yes:
                    approve(db_path, rid, user, calc_rate)
                else:
                    reject(db_path, rid, user, reason.strip())
                done += 1
            except Exception as e:
                st.error(f"#{rid}: {e}")
        if done == len(picks):
            st.session_state["pr_msg"] = f"{done} request(s) {'approved' if yes else 'rejected'}."
            st.rerun()
