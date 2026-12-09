from flask import Flask, render_template, request, jsonify, send_file
import sqlite3, os, io, csv, json, datetime
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

APP_DIR=os.path.dirname(os.path.abspath(__file__))
DB=os.path.join(APP_DIR,"inventory.db")
app=Flask(__name__)

def db():
    c=sqlite3.connect(DB)
    c.row_factory=sqlite3.Row
    return c

def init_db():
    with db() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS products(
          id INTEGER PRIMARY KEY AUTOINCREMENT, sku TEXT NOT NULL, name TEXT,
          category TEXT, location TEXT, batch TEXT, expiry TEXT, uom TEXT,
          unit_cost REAL DEFAULT 0, quantity REAL DEFAULT 0, barcode TEXT DEFAULT '',
          updated_at TEXT, UNIQUE(sku, location, batch))""")
        c.execute("""CREATE TABLE IF NOT EXISTS imports(
          id INTEGER PRIMARY KEY AUTOINCREMENT, filename TEXT, imported_at TEXT,
          rows_seen INTEGER, rows_updated INTEGER, rows_added INTEGER, blank_qty INTEGER)""")
        c.execute("""CREATE TABLE IF NOT EXISTS import_rows(
          id INTEGER PRIMARY KEY AUTOINCREMENT, import_id INTEGER, sku TEXT, old_qty REAL,
          new_qty REAL, action TEXT, FOREIGN KEY(import_id) REFERENCES imports(id))""")

def clean(v):
    if v is None: return ""
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime("%Y-%m-%d")
    return str(v).strip()

def num(v):
    if v is None or str(v).strip()=="": return None
    try: return float(str(v).replace(",",""))
    except: return None

def find_header(ws, wanted):
    for r in range(1, min(ws.max_row,30)+1):
        vals=[clean(ws.cell(r,col).value).lower() for col in range(1,ws.max_column+1)]
        if all(x.lower() in vals for x in wanted):
            return r, {v:i+1 for i,v in enumerate(vals) if v}
    return None, {}

@app.route("/")
def home(): return render_template("index.html")

@app.route("/api/products")
def products():
    with db() as c:
        rows=c.execute("SELECT * FROM products ORDER BY name,sku,location").fetchall()
    return jsonify([dict(x) for x in rows])

@app.route("/api/import",methods=["POST"])
def import_file():
    f=request.files.get("file")
    if not f: return jsonify(error="Choose an Excel or CSV file."),400
    filename=f.filename or "import"
    raw=f.read()
    records=[]
    try:
        if filename.lower().endswith(".csv"):
            text=raw.decode("utf-8-sig")
            rows=list(csv.reader(io.StringIO(text)))
            header_idx=None
            for i,row in enumerate(rows[:30]):
                low=[x.strip().lower() for x in row]
                if "sku code" in low and "physical qty" in low:
                    header_idx=i; headers={x.strip().lower():j for j,x in enumerate(row)}; break
            if header_idx is None: raise ValueError("CSV must contain SKU Code and Physical Qty columns.")
            for row in rows[header_idx+1:]:
                def g(k): return row[headers[k]] if headers.get(k,-1)<len(row) and headers.get(k,-1)>=0 else ""
                records.append((g("sku code"),g("item description"),g("category"),g("outlet / location"),g("batch / lot"),g("expiry date"),g("uom"),g("unit cost (rm)"),g("physical qty")))
        elif filename.lower().endswith((".xlsx",".xlsm")):
            wb=load_workbook(io.BytesIO(raw),data_only=True,read_only=True)
            ws=wb["Stock Take Register"] if "Stock Take Register" in wb.sheetnames else wb[wb.sheetnames[0]]
            header=None; H={}
            for r in range(1,min(ws.max_row,30)+1):
                vals=[clean(ws.cell(r,col).value).lower() for col in range(1,ws.max_column+1)]
                if "sku code" in vals and "physical qty" in vals:
                    header=r; H={v:i+1 for i,v in enumerate(vals) if v}; break
            if not header: raise ValueError("Could not find the Stock Take Register header row (SKU Code / Physical Qty).")
            def cell(row,key):
                col=H.get(key,-1)
                return ws.cell(row,col).value if col>0 else ""
            for r in range(header+1,ws.max_row+1):
                records.append((cell(r,"sku code"),cell(r,"item description"),cell(r,"category"),cell(r,"outlet / location"),cell(r,"batch / lot"),cell(r,"expiry date"),cell(r,"uom"),cell(r,"unit cost (rm)"),cell(r,"physical qty")))
        else: raise ValueError("Supported formats: .xlsx, .xlsm and .csv")
    except Exception as e: return jsonify(error=str(e)),400

    preview=[]
    for rec in records:
        sku=clean(rec[0])
        if not sku: continue
        q=num(rec[8])
        preview.append({"sku":sku,"name":clean(rec[1]),"category":clean(rec[2]),"location":clean(rec[3]),"batch":clean(rec[4]),"expiry":clean(rec[5]),"uom":clean(rec[6]),"unit_cost":num(rec[7]) or 0,"quantity":q})
    if not preview: return jsonify(error="No SKU records found."),400
    # Preview is required before commit; store parsed rows in a short-lived in-memory token.
    token=str(abs(hash((filename,len(preview),datetime.datetime.now().isoformat()))))
    PENDING[token]=(filename,preview)
    return jsonify(token=token,filename=filename,rows=len(preview),blank_qty=sum(x["quantity"] is None for x in preview),
      preview=preview[:12],note="Blank Physical Qty values will be skipped. Existing products absent from the file will remain unchanged.")

PENDING={}
@app.route("/api/import/confirm",methods=["POST"])
def confirm_import():
    data=request.get_json(force=True); token=data.get("token")
    if token not in PENDING: return jsonify(error="Import preview expired. Please upload again."),400
    filename,rows=PENDING.pop(token)
    now=datetime.datetime.now().isoformat(timespec="seconds")
    added=updated=blank=0
    with db() as c:
        cur=c.execute("INSERT INTO imports(filename,imported_at,rows_seen,rows_updated,rows_added,blank_qty) VALUES(?,?,?,?,?,?)",(filename,now,len(rows),0,0,0))
        iid=cur.lastrowid
        for x in rows:
            if x["quantity"] is None:
                blank+=1; continue
            key=(x["sku"],x["location"],x["batch"])
            old=c.execute("SELECT id,quantity FROM products WHERE sku=? AND location=? AND batch=?",key).fetchone()
            if old:
                c.execute("""UPDATE products SET name=?,category=?,expiry=?,uom=?,unit_cost=?,quantity=?,updated_at=?
                  WHERE id=?""",(x["name"],x["category"],x["expiry"],x["uom"],x["unit_cost"],x["quantity"],now,old["id"]))
                updated+=1; action="updated"; oldq=old["quantity"]
            else:
                c.execute("""INSERT INTO products(sku,name,category,location,batch,expiry,uom,unit_cost,quantity,updated_at)
                  VALUES(?,?,?,?,?,?,?,?,?,?)""",(x["sku"],x["name"],x["category"],x["location"],x["batch"],x["expiry"],x["uom"],x["unit_cost"],x["quantity"],now))
                added+=1; action="added"; oldq=None
            c.execute("INSERT INTO import_rows(import_id,sku,old_qty,new_qty,action) VALUES(?,?,?,?,?)",(iid,x["sku"],oldq,x["quantity"],action))
        c.execute("UPDATE imports SET rows_updated=?,rows_added=?,blank_qty=? WHERE id=?",(updated,added,blank,iid))
    return jsonify(success=True,added=added,updated=updated,blank=blank)

@app.route("/api/barcode",methods=["POST"])
def barcode():
    d=request.get_json(force=True); code=clean(d.get("barcode"))
    if not code: return jsonify(error="Enter a barcode."),400
    with db() as c:
        rows=c.execute("SELECT * FROM products WHERE barcode=? OR sku=? ORDER BY location,batch",(code,code)).fetchall()
    return jsonify([dict(x) for x in rows])

@app.route("/api/barcode/link",methods=["POST"])
def link_barcode():
    d=request.get_json(force=True); pid=d.get("id"); code=clean(d.get("barcode"))
    if not pid or not code: return jsonify(error="Product and barcode are required."),400
    with db() as c: c.execute("UPDATE products SET barcode=?,updated_at=? WHERE id=?",(code,datetime.datetime.now().isoformat(timespec="seconds"),pid))
    return jsonify(success=True)

@app.route("/api/quantity",methods=["POST"])
def quantity():
    d=request.get_json(force=True); pid=d.get("id"); mode=d.get("mode"); amount=num(d.get("amount"))
    if amount is None or amount<0: return jsonify(error="Enter a valid non-negative quantity."),400
    with db() as c:
        row=c.execute("SELECT quantity FROM products WHERE id=?",(pid,)).fetchone()
        if not row: return jsonify(error="Product not found."),404
        q=amount if mode=="set" else row["quantity"]+amount if mode=="in" else max(0,row["quantity"]-amount)
        c.execute("UPDATE products SET quantity=?,updated_at=? WHERE id=?",(q,datetime.datetime.now().isoformat(timespec="seconds"),pid))
    return jsonify(success=True,quantity=q)

@app.route("/api/reports")
def reports():
    with db() as c:
        total=c.execute("SELECT COUNT(*) n,COALESCE(SUM(quantity),0) qty,COALESCE(SUM(quantity*unit_cost),0) value FROM products").fetchone()
        imports=[dict(x) for x in c.execute("SELECT * FROM imports ORDER BY id DESC LIMIT 30")]
    return jsonify(total=dict(total),imports=imports)

@app.route("/api/export/<kind>")
def export(kind):
    with db() as c: rows=[dict(x) for x in c.execute("SELECT sku,name,category,location,batch,expiry,uom,unit_cost,quantity,barcode FROM products ORDER BY sku,location,batch")]
    headers=["SKU Code","Item Description","Category","Outlet / Location","Batch / Lot","Expiry Date","UOM","Unit Cost (RM)","Physical Qty","Barcode"]
    if kind=="csv":
        out=io.StringIO(); w=csv.writer(out); w.writerow(headers)
        for r in rows: w.writerow([r[k] for k in ["sku","name","category","location","batch","expiry","uom","unit_cost","quantity","barcode"]])
        mem=io.BytesIO(out.getvalue().encode("utf-8-sig")); return send_file(mem,mimetype="text/csv",as_attachment=True,download_name="inventory_export.csv")
    wb=Workbook(); ws=wb.active; ws.title="Inventory"; ws.append(headers)
    for r in rows: ws.append([r[k] for k in ["sku","name","category","location","batch","expiry","uom","unit_cost","quantity","barcode"]])
    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width=min(36,max(12,max(len(str(c.value or "")) for c in col)+2))
    mem=io.BytesIO(); wb.save(mem); mem.seek(0)
    return send_file(mem,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",as_attachment=True,download_name="inventory_export.xlsx")

@app.route("/api/all")
def all_data():
    with db() as c:
        p=[dict(x) for x in c.execute("SELECT * FROM products ORDER BY sku")]
        i=[dict(x) for x in c.execute("SELECT * FROM imports ORDER BY id DESC")]
    return jsonify(products=p,imports=i)

if __name__=="__main__":
    init_db()
    print("Offline Inventory is running at http://127.0.0.1:5000")
    app.run(host="0.0.0.0",port=5000,debug=False)
