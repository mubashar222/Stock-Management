"""Smoke tests for lot isolation and approval; runs against temporary DB copy."""
import tempfile, shutil, sqlite3, os
import inventory_core as inv

source=os.path.join(os.path.dirname(__file__),'stock_management.db')
with tempfile.TemporaryDirectory() as d:
    p=os.path.join(d,'test.db'); shutil.copy2(source,p)
    c=sqlite3.connect(p)
    wh=c.execute('SELECT id FROM warehouses ORDER BY id').fetchall()
    a,b=wh[0][0],wh[1][0]
    pid=c.execute("INSERT INTO products(name,sku,product_type,unit,min_stock) VALUES ('LPG','LPG','IMPORT','KG',0)").lastrowid
    v1=c.execute("INSERT INTO product_variants(product_id,variant_code) VALUES (?,'L10')",(pid,)).lastrowid
    v2=c.execute("INSERT INTO product_variants(product_id,variant_code) VALUES (?,'L20')",(pid,)).lastrowid
    c.execute('INSERT INTO warehouse_products(warehouse_id,product_id,active) VALUES (?,?,1)',(a,pid))
    c.commit();c.close()
    kw=dict(warehouse_id=a,product_id=pid,unit='KG',party='Test Supplier',actor='warehouse')
    lot=inv.movement(p,variant_id=v1,lot_number='LOT-001',kind='IN',quantity=100,reference='IN1',**kw)
    lot_again=inv.movement(p,variant_id=v1,lot_number='lot-001',kind='IN',quantity=150,reference='IN2',**kw)
    assert lot==lot_again and inv.lot_balance(p,lot)==250
    other=inv.movement(p,variant_id=v2,lot_number='LOT-001',kind='IN',quantity=40,reference='IN3',**kw)
    assert other!=lot and inv.lot_balance(p,other)==40
    try:
        inv.movement(p,variant_id=v2,lot_id=lot,kind='OUT',quantity=1,reference='BAD1',**kw)
        raise AssertionError('variant mixing allowed')
    except ValueError: pass
    inv.movement(p,variant_id=v1,lot_id=lot,kind='OUT',quantity=250,reference='OUT1',**kw)
    assert inv.lot_balance(p,lot)==0
    try:
        inv.movement(p,variant_id=v1,lot_id=lot,kind='OUT',quantity=1,reference='BAD2',**kw)
        raise AssertionError('negative lot allowed')
    except ValueError: pass
    c=sqlite3.connect(p)
    assert c.execute('SELECT COUNT(*) FROM inventory_lots WHERE id=?',(lot,)).fetchone()[0]==1
    c.close()
    req=inv.request_transfer(p,from_warehouse_id=a,to_warehouse_id=b,product_id=pid,variant_id=v2,lot_id=other,quantity=10,unit='KG',reference='TR1',actor='warehouse')
    assert inv.lot_balance(p,other)==40
    inv.review_transfer(p,req,approve=True,actor='admin')
    assert inv.lot_balance(p,other)==30
    c=sqlite3.connect(p)
    dest=c.execute('SELECT id FROM inventory_lots WHERE warehouse_id=? AND variant_id=? AND lot_number=?',(b,v2,'LOT-001')).fetchone()[0]
    assert inv.lot_balance(p,dest)==10
    assert c.execute('SELECT status FROM stock_transfers WHERE id=?',(req,)).fetchone()[0]=='APPROVED'
    c.close()
    try:
        inv.review_transfer(p,req,approve=True,actor='admin')
        raise AssertionError('double approval allowed')
    except ValueError: pass
    rejected=inv.request_transfer(p,from_warehouse_id=a,to_warehouse_id=b,product_id=pid,variant_id=v2,lot_id=other,quantity=5,unit='KG',reference='TR2',actor='warehouse')
    inv.review_transfer(p,rejected,approve=False,actor='admin',reason='Not required')
    assert inv.lot_balance(p,other)==30
    inv.adjustment(p,warehouse_id=a,product_id=pid,variant_id=v2,lot_id=other,delta=-5,unit='KG',reason='Damaged',reference='ADJ1',actor='admin')
    assert inv.lot_balance(p,other)==25
    print('PASS: repeated lot receipts, variant isolation, zero-stock lot retention, nonnegative Stock Out, approval-only transfer, double-approval prevention, rejection, adjustment')
