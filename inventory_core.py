"""Transactional variant/lot inventory for SHAFAY TEX (SQLite edition).

A balance belongs to exactly one (warehouse, product, variant, lot) tuple.
Pending transfers never post stock. All writes use BEGIN IMMEDIATE to re-check
balances under the SQLite writer lock.
"""
import db_config as sqlite3
from datetime import date


def connect(path):
    c = sqlite3.connect(path, timeout=30)
    c.execute('PRAGMA foreign_keys=ON')
    c.execute('PRAGMA busy_timeout=30000')
    return c


def schema(path):
    c = connect(path)
    try:
        c.execute('''CREATE TABLE IF NOT EXISTS product_variants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL REFERENCES products(id),
            variant_code TEXT NOT NULL COLLATE NOCASE,
            active INTEGER NOT NULL DEFAULT 1,
            UNIQUE(product_id, variant_code)
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS inventory_lots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            warehouse_id INTEGER NOT NULL REFERENCES warehouses(id),
            product_id INTEGER NOT NULL REFERENCES products(id),
            variant_id INTEGER NOT NULL REFERENCES product_variants(id),
            lot_number TEXT NOT NULL COLLATE NOCASE,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(warehouse_id, variant_id, lot_number)
        )''')
        for table, columns in {
            'stock_transactions': [('variant_id','INTEGER'), ('lot_id','INTEGER')],
            'stock_adjustments': [('variant_id','INTEGER'), ('lot_id','INTEGER')],
            'stock_transfers': [
                ('variant_id','INTEGER'), ('from_lot_id','INTEGER'), ('to_lot_id','INTEGER'),
                ('status',"TEXT NOT NULL DEFAULT 'APPROVED'"),
                ('requested_by','TEXT'), ('requested_at','TEXT'),
                ('reviewed_by','TEXT'), ('reviewed_at','TEXT'), ('review_notes','TEXT')
            ],
            'customers': [('ntn','TEXT'),('stn','TEXT')],
            'suppliers': [('ntn','TEXT'),('stn','TEXT')],
            'warehouse_products': [('active','INTEGER NOT NULL DEFAULT 1')],
        }.items():
            existing = {r[1] for r in c.execute(f'PRAGMA table_info({table})')}
            for col, typ in columns:
                if col not in existing:
                    c.execute(f'ALTER TABLE {table} ADD COLUMN {col} {typ}')
        c.execute('CREATE UNIQUE INDEX IF NOT EXISTS ux_variant_ci ON product_variants(product_id, lower(variant_code))')
        c.execute('CREATE UNIQUE INDEX IF NOT EXISTS ux_lot_ci ON inventory_lots(warehouse_id, variant_id, lower(lot_number))')
        c.execute('CREATE INDEX IF NOT EXISTS ix_tx_lot ON stock_transactions(lot_id,warehouse_id,tx_type)')
        c.execute('CREATE INDEX IF NOT EXISTS ix_lot_product ON inventory_lots(warehouse_id,product_id,variant_id)')
        c.execute('CREATE INDEX IF NOT EXISTS ix_transfer_status ON stock_transfers(status,from_warehouse_id)')
        c.commit()
    finally:
        c.close()


def _audit(c, actor, action, details):
    c.execute("INSERT INTO audit_log(log_time,username,action,details) VALUES (datetime('now','localtime'),?,?,?)",
              (actor,action,details))


def _ref_used(c, reference):
    return c.execute('''SELECT 1 FROM (
        SELECT reference_no FROM stock_transactions
        UNION ALL SELECT reference_no FROM stock_transfers
        UNION ALL SELECT reference_no FROM stock_adjustments
    ) WHERE UPPER(TRIM(COALESCE(reference_no,'')))=UPPER(?) LIMIT 1''', (reference,)).fetchone() is not None


def _balance(c, lot_id):
    row = c.execute('''SELECT COALESCE(SUM(CASE WHEN tx_type='IN' THEN quantity
                                               WHEN tx_type='OUT' THEN -quantity ELSE 0 END),0)
                       FROM stock_transactions WHERE lot_id=?''',(lot_id,)).fetchone()
    return float(row[0] or 0)


def lot_balance(path, lot_id):
    c = connect(path)
    try: return _balance(c,lot_id)
    finally: c.close()


def _validated_variant(c, product_id, variant_id):
    row=c.execute('SELECT id FROM product_variants WHERE id=? AND product_id=? AND active=1',
                  (variant_id,product_id)).fetchone()
    if row is None: raise ValueError('Selected variant does not belong to the selected product.')


def _validated_product_warehouse(c, product_id, warehouse_id):
    row=c.execute('''SELECT 1 FROM warehouse_products WHERE product_id=? AND warehouse_id=? AND active=1''',
                  (product_id,warehouse_id)).fetchone()
    if row is None: raise ValueError('Product is not assigned to this warehouse.')


def _get_or_create_lot(c, warehouse_id, product_id, variant_id, lot_number):
    number=str(lot_number or '').strip().upper()
    if not number: raise ValueError('Lot Number is required.')
    _validated_variant(c,product_id,variant_id)
    row=c.execute('''SELECT id,product_id FROM inventory_lots
        WHERE warehouse_id=? AND variant_id=? AND lot_number=? COLLATE NOCASE''',
        (warehouse_id,variant_id,number)).fetchone()
    if row:
        if row[1]!=product_id: raise ValueError('Lot/Product mismatch.')
        return int(row[0])
    cur=c.execute('''INSERT INTO inventory_lots(warehouse_id,product_id,variant_id,lot_number)
        VALUES (?,?,?,?)''',(warehouse_id,product_id,variant_id,number))
    return cur.lastrowid


def _lot_checked(c, warehouse_id, product_id, variant_id, lot_id):
    row=c.execute('''SELECT id,lot_number FROM inventory_lots
        WHERE id=? AND warehouse_id=? AND product_id=? AND variant_id=?''',
        (lot_id,warehouse_id,product_id,variant_id)).fetchone()
    if row is None: raise ValueError('Lot does not match selected warehouse/product/variant.')
    return str(row[1])


def _post(c, wh, product, variant, lot, kind, qty, unit, party, ref, remarks, day):
    c.execute('''INSERT INTO stock_transactions
        (tx_date,warehouse_id,product_id,variant_id,lot_id,tx_type,quantity,unit,
         source_or_issued_to,reference_no,remarks)
        VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
        (day,wh,product,variant,lot,kind,qty,unit,party,ref,remarks))


def movement(path, *, warehouse_id, product_id, variant_id, lot_number=None, lot_id=None,
             kind, quantity, unit, party, reference, remarks='', day=None, actor='system'):
    quantity=float(quantity)
    reference=str(reference or '').strip()
    if quantity<=0: raise ValueError('Quantity must be positive.')
    # Lot Number is the stock identifier; reference_no is retained internally for legacy compatibility.
    if kind not in ('IN','OUT'): raise ValueError('Invalid movement.')
    c=connect(path)
    try:
        c.execute('BEGIN IMMEDIATE')
        _validated_product_warehouse(c,product_id,warehouse_id)
        _validated_variant(c,product_id,variant_id)
        if kind=='IN':
            if lot_id is not None:
                _lot_checked(c,warehouse_id,product_id,variant_id,lot_id)
            else:
                lot_id=_get_or_create_lot(c,warehouse_id,product_id,variant_id,lot_number)
        else:
            if lot_id is None: raise ValueError('Select an existing lot for Stock Out.')
            _lot_checked(c,warehouse_id,product_id,variant_id,lot_id)
            if _balance(c,lot_id)+1e-8 < quantity:
                raise ValueError(f'Insufficient stock in selected lot. Available: {_balance(c,lot_id):g}.')
        _post(c,warehouse_id,product_id,variant_id,lot_id,kind,quantity,unit,party,
              reference,remarks,day or date.today().isoformat())
        _audit(c,actor,'Stock '+kind,f'Warehouse {warehouse_id}; product {product_id}; variant {variant_id}; lot {lot_id}; qty {quantity:g}; ref {reference}')
        c.commit()
        return lot_id
    except Exception:
        c.rollback(); raise
    finally: c.close()


def request_transfer(path, *, from_warehouse_id, to_warehouse_id, product_id, variant_id,
                     lot_id, quantity, unit, reference, remarks='', actor='system'):
    quantity=float(quantity)
    reference=str(reference or '').strip()
    if from_warehouse_id==to_warehouse_id: raise ValueError('Source and destination must differ.')
    if quantity<=0: raise ValueError('Quantity must be positive.')
    # Lot Number is the stock identifier; reference_no is retained internally for legacy compatibility.
    c=connect(path)
    try:
        c.execute('BEGIN IMMEDIATE')
        _validated_product_warehouse(c,product_id,from_warehouse_id)
        _validated_variant(c,product_id,variant_id)
        _lot_checked(c,from_warehouse_id,product_id,variant_id,lot_id)
        if _balance(c,lot_id)+1e-8 < quantity: raise ValueError('Insufficient stock in selected source lot.')
        cur=c.execute('''INSERT INTO stock_transfers
            (tx_date,from_warehouse_id,to_warehouse_id,product_id,variant_id,from_lot_id,
             quantity,unit,reference_no,remarks,status,requested_by,requested_at)
             VALUES (?,?,?,?,?,?,?,?,?,?,'PENDING',?,datetime('now','localtime'))''',
             (date.today().isoformat(),from_warehouse_id,to_warehouse_id,product_id,variant_id,
              lot_id,quantity,unit,reference,remarks,actor))
        _audit(c,actor,'Transfer Requested',f'Transfer #{cur.lastrowid}; ref {reference}')
        c.commit()
        return cur.lastrowid
    except Exception:
        c.rollback(); raise
    finally: c.close()


def review_transfer(path, transfer_id, *, approve, actor, reason=''):
    c=connect(path)
    try:
        c.execute('BEGIN IMMEDIATE')
        row=c.execute('''SELECT from_warehouse_id,to_warehouse_id,product_id,variant_id,from_lot_id,
                                quantity,unit,reference_no,remarks,status
                         FROM stock_transfers WHERE id=?''',(transfer_id,)).fetchone()
        if not row: raise ValueError('Transfer request not found.')
        src,dst,pid,vid,src_lot,qty,unit,ref,remarks,status=row
        if status!='PENDING': raise ValueError('This request has already been reviewed.')
        if approve:
            _lot_checked(c,src,pid,vid,src_lot)
            if _balance(c,src_lot)+1e-8 < qty: raise ValueError('Insufficient source-lot stock at approval time.')
            lot_no=c.execute('SELECT lot_number FROM inventory_lots WHERE id=?',(src_lot,)).fetchone()[0]
            # Automatically associate the same product with the destination warehouse.
            c.execute('''INSERT OR IGNORE INTO warehouse_products(warehouse_id,product_id,active)
                         VALUES (?,?,1)''',(dst,pid))
            c.execute('UPDATE warehouse_products SET active=1 WHERE warehouse_id=? AND product_id=?',(dst,pid))
            dst_lot=_get_or_create_lot(c,dst,pid,vid,lot_no)
            day=date.today().isoformat()
            _post(c,src,pid,vid,src_lot,'OUT',qty,unit,f'Transfer to warehouse {dst}',ref,remarks,day)
            _post(c,dst,pid,vid,dst_lot,'IN',qty,unit,f'Transfer from warehouse {src}',ref,remarks,day)
            c.execute('''UPDATE stock_transfers SET status='APPROVED',to_lot_id=?,reviewed_by=?,
                         reviewed_at=datetime('now','localtime') WHERE id=?''',(dst_lot,actor,transfer_id))
            _audit(c,actor,'Transfer Approved',f'Transfer #{transfer_id}; {qty:g} {unit}; lot {lot_no}')
        else:
            if not str(reason).strip(): raise ValueError('Rejection reason is required.')
            c.execute('''UPDATE stock_transfers SET status='REJECTED',reviewed_by=?,
                         reviewed_at=datetime('now','localtime'),review_notes=? WHERE id=?''',
                      (actor,str(reason).strip(),transfer_id))
            _audit(c,actor,'Transfer Rejected',f'Transfer #{transfer_id}; reason {reason}')
        c.commit()
    except Exception:
        c.rollback(); raise
    finally: c.close()


def adjustment(path, *, warehouse_id, product_id, variant_id, lot_id, delta, unit,
               reason, reference, remarks='', actor='system', day=None):
    delta=float(delta)
    reference=str(reference or '').strip()
    if abs(delta)<1e-8: raise ValueError('Adjustment quantity cannot be zero.')
    # Lot Number is the stock identifier; reference_no is retained internally for legacy compatibility.
    c=connect(path)
    try:
        c.execute('BEGIN IMMEDIATE')
        _validated_product_warehouse(c,product_id,warehouse_id)
        _validated_variant(c,product_id,variant_id)
        _lot_checked(c,warehouse_id,product_id,variant_id,lot_id)
        if delta<0 and _balance(c,lot_id)+1e-8 < abs(delta):
            raise ValueError('Adjustment exceeds available stock in this lot.')
        kind='IN' if delta>0 else 'OUT'
        day=day or date.today().isoformat()
        _post(c,warehouse_id,product_id,variant_id,lot_id,kind,abs(delta),unit,
              'Adjustment: '+reason,reference,remarks,day)
        c.execute('''INSERT INTO stock_adjustments
            (tx_date,warehouse_id,product_id,variant_id,lot_id,adjustment_qty,unit,reason,reference_no,remarks)
            VALUES (?,?,?,?,?,?,?,?,?,?)''',
            (day,warehouse_id,product_id,variant_id,lot_id,delta,unit,reason,reference,remarks))
        _audit(c,actor,'Stock Adjustment',f'Lot {lot_id}; delta {delta:g}; reason {reason}')
        c.commit()
    except Exception:
        c.rollback(); raise
    finally: c.close()
