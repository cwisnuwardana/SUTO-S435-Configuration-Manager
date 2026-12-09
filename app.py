import os, json, secrets
from datetime import datetime
from io import BytesIO
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

app=Flask(__name__)
app.config["SECRET_KEY"]=os.environ.get("SECRET_KEY",secrets.token_hex(32))
app.config["SQLALCHEMY_DATABASE_URI"]=os.environ.get("DATABASE_URL","sqlite:///s435_manager.db").replace("postgres://","postgresql://",1)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"]=False
db=SQLAlchemy(app)
login=LoginManager(app); login.login_view="signin"

# S435 parameters transcribed from the supplied S435 menu reference.
SECTIONS={
"Basic Setup":[("Tag","0–9999"),("Fluid Type","Steam | Liquid | Gas"),("Flow Span","0–9000000"),("Flow Unit","t/h | L/h | NL/h | NL/min | m³/h | Nm³/h | kg/h"),("Languange","Not specified"),("Backlight","Always ON | Always Off | 15S | 30S | 1min | 2min | 3min | 5min")],
"Output Setup":[("Ouput Mode","Current+Pulse | Current+Freq | Current | Freq | Pulse"),("PinOut Fun","485 | PO"),("Comm Address","0–1247"),("Band Rate","300 | 600 | 1200 | 2400 | 4800 | 9600 | 19200 | 38400 | 57600 | 115200"),("Frame Delay","0–100"),("HARTAddress","0–63"),("PVLoop","Enable | Disable")],
"User Setup":[("Fluid Density","0–99999"),("Size","15 | 20 | 25 | 32 | 40 | 50 | 65 | 80 | 100 | 125 | 150 | 200 | 250 | 300"),("K Fact","5–59999"),("Filt Time","1–6"),("Filt Type","F1 Filter | K1 Filter"),("SFOC Value","0–3000"),("SFPC Value","0–3000"),("LowFlow Cutoff","0–5"),("Total Value","Not specified"),("Analog Test","0–24"),("PO Test","0–5000"),("AO Hi Sat","20–26.6"),("AO Losat","20–26.6"),("User Password","Restricted – do not store here"),("HT PWT","Disable | Enable")],
"Compense":[("Compense Mode","No | Gas_MTSP | Gas_STMP | Gas_STSP | Gas_MTMP | Super_MTSP | Super_STMP | Super_STSP | Super_MTMP | Satur_MT | Satur_MP | Satur_ST | Satur_SP"),("RTD Sel","PT100 | PT1000"),("Sensor Type","SensorGau | TransCurGau | SensorAbs | TansCurABS | TransVolGau | TransVolAbs"),("PressMax","0–1000000"),("Pressure Unit","Mpa | Pa | Kpa"),("PressCutOff","0–100"),("AtmSet","0–1000000")],
"Sensor Setup":[("One key set","Enter"),("AMP Range","1 | 2 | 3 | 4 | 5 | 7 | 10 | 15 | 20 | 30 | 45 | 66 | 87 | 130 | 258"),("CutoffFilt","1–30"),("Voltage min","−5000–5000"),("Voltage max","−5000–5000"),("TP Show","ShowTShowP | ShowTHideP | HideTShowP | HideTHideS"),("Ouput Freq","Not specified")],
"Diagnosis Setup":[("CompSetPress","−99999 … 99999"),("CompSetTemp","−273.15 … 9999"),("Sense Delta","0–6000"),("NoiseCutoff","0–6000"),("FFTCutoff","0–1000000000"),("MeaFreMode","Mode 1 | Mode 2"),("Noise Freq","0–9999"),("Factory Code2","0–99999 | 0")],
"Trans Setup":[("WireMode","APL | APLTP | II | IIHART | IITP | IIHARTTP | III | IIIHART | III485 | IIITP | IIIHARTTP | III485TP"),("Body Mater","SS304 | SS316"),("Temp Rng","Standard | Extend"),("Press Rat","1.6 | 2.5 | 4.0 | 6.3 | Class 150 | Class 300 | Other"),("Trans Code","0–4000000000"),("AnaloqZero","0–65535"),("AnalogFull","0–65535"),("CalRTDZero","Enter"),("CalRTDZero2","0–32767"),("CalPRESSZero2","0–32767"),("CalRTDFull","0–32767"),("CarRTDFull2","0–32767"),("CalPRESSZero","0–32767"),("CalPRESSZero2 (2nd entry)","0–32767"),("CalPRESSFull","0–32767"),("CalPRESSFull2","0–32767"),("OneKeyClear","Disable"),("Show Logo","Not specified"),("RestoreALLDef","Not specified")],
"OptionParame":[(f"Freq{i:02d}Atten","0–3") for i in range(1,11)],
"LinerFact":[("Line Crc Ena","Enable | Disable"),("Linier CRC1","0–10000"),("LinierFact1","0–10000"),("Linier CRC2","0–10000"),("LinierFact2","0–10000"),("Linier CRC3","0–10000"),("LinierFact3","0–10000"),("Linier CRC4","0–10000"),("LinierFact4","0–10000")],
"Engineer Mode":[("Run State","Not specified"),("Var List","Not specified"),("LCD Test","Not specified"),("Light Radio","0–9"),("Key Test","Not specified"),("Log","Not specified"),("MainBootLoader","OK / ESC"),("DSPBootLoader","OK / ESC")]
}
PARAMS=[(s,n,r) for s,items in SECTIONS.items() for n,r in items]

class User(UserMixin,db.Model):
 id=db.Column(db.Integer,primary_key=True); username=db.Column(db.String(80),unique=True,nullable=False); pw=db.Column(db.String(255),nullable=False); role=db.Column(db.String(20),default="technician")
 def setpw(self,p): self.pw=generate_password_hash(p)
 def checkpw(self,p): return check_password_hash(self.pw,p)
class Unit(db.Model):
 id=db.Column(db.Integer,primary_key=True); serial=db.Column(db.String(100),unique=True,nullable=False); customer=db.Column(db.String(160)); site=db.Column(db.String(160)); location=db.Column(db.String(160)); notes=db.Column(db.Text); created_by=db.Column(db.String(80)); created_at=db.Column(db.DateTime,default=datetime.utcnow)
class Record(db.Model):
 id=db.Column(db.Integer,primary_key=True); unit_id=db.Column(db.Integer,db.ForeignKey("unit.id"),nullable=False); stage=db.Column(db.String(40)); values=db.Column(db.Text,nullable=False); notes=db.Column(db.Text); by=db.Column(db.String(80)); created_at=db.Column(db.DateTime,default=datetime.utcnow); unit=db.relationship("Unit",backref="records")
@login.user_loader
def load(uid): return db.session.get(User,int(uid))
@app.context_processor
def inject(): return {"sections":SECTIONS,"param_count":len(PARAMS)}
@app.route("/login",methods=["GET","POST"])
def signin():
 if request.method=="POST":
  u=User.query.filter_by(username=request.form["username"].strip()).first()
  if u and u.checkpw(request.form["password"]): login_user(u); return redirect(url_for("home"))
  flash("Login gagal. Periksa username/password.")
 return render_template("login.html")
@app.route("/logout")
@login_required
def signout(): logout_user(); return redirect(url_for("signin"))
@app.route("/")
@login_required
def home():
 return render_template("home.html",units=Unit.query.order_by(Unit.created_at.desc()).all(),unit_count=Unit.query.count(),record_count=Record.query.count())
@app.route("/units/new",methods=["GET","POST"])
@login_required
def new_unit():
 if request.method=="POST":
  serial=request.form["serial"].strip()
  if Unit.query.filter_by(serial=serial).first(): flash("Serial number sudah terdaftar.")
  else:
   u=Unit(serial=serial,customer=request.form.get("customer"),site=request.form.get("site"),location=request.form.get("location"),notes=request.form.get("notes"),created_by=current_user.username)
   db.session.add(u); db.session.commit(); return redirect(url_for("unit_detail",uid=u.id))
 return render_template("unit_form.html")
@app.route("/units/<int:uid>")
@login_required
def unit_detail(uid):
 u=db.get_or_404(Unit,uid); return render_template("unit.html",u=u,records=Record.query.filter_by(unit_id=uid).order_by(Record.created_at.desc()).all())
@app.route("/units/<int:uid>/entry",methods=["GET","POST"])
@login_required
def entry(uid):
 u=db.get_or_404(Unit,uid)
 if request.method=="POST":
  vals={f"{s} / {n}":request.form.get(f"p{i}","").strip() for i,(s,n,r) in enumerate(PARAMS)}
  rec=Record(unit_id=uid,stage=request.form.get("stage","Initial"),values=json.dumps(vals,ensure_ascii=False),notes=request.form.get("notes",""),by=current_user.username)
  db.session.add(rec); db.session.commit(); flash("Parameter tersimpan."); return redirect(url_for("unit_detail",uid=uid))
 return render_template("entry.html",u=u,params=PARAMS)
@app.route("/records/<int:rid>")
@login_required
def record_detail(rid):
 r=db.get_or_404(Record,rid); return render_template("record.html",r=r,vals=json.loads(r.values))
@app.route("/records/<int:rid>/compare")
@login_required
def compare(rid):
 a=db.get_or_404(Record,rid); b=Record.query.filter(Record.unit_id==a.unit_id,Record.id!=a.id).order_by(Record.created_at.desc()).first()
 if not b: flash("Belum ada record kedua untuk dibandingkan."); return redirect(url_for("unit_detail",uid=a.unit_id))
 av=json.loads(a.values); bv=json.loads(b.values)
 rows=[(k,bv.get(k,""),av.get(k,""),"Changed" if bv.get(k,"")!=av.get(k,"") else "Same") for k in av]
 return render_template("compare.html",a=a,b=b,rows=rows)
@app.route("/export")
@login_required
def export():
 wb=Workbook(); ws=wb.active; ws.title="S435 Units"; ws.append(["Serial","Customer","Site","Location","Registered By","Registered At"])
 for u in Unit.query.all(): ws.append([u.serial,u.customer,u.site,u.location,u.created_by,u.created_at.strftime("%Y-%m-%d %H:%M")])
 sh=wb.create_sheet("Parameter Records"); sh.append(["Serial","Stage","Section / Parameter","Value","Notes","Recorded By","Recorded At"])
 for r in Record.query.order_by(Record.created_at.desc()).all():
  for k,v in json.loads(r.values).items(): sh.append([r.unit.serial,r.stage,k,v,r.notes,r.by,r.created_at.strftime("%Y-%m-%d %H:%M")])
 for s in wb.worksheets:
  s.freeze_panes="A2"; s.auto_filter.ref=s.dimensions
  for c in s[1]: c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="168A55")
  for col in s.columns: s.column_dimensions[get_column_letter(col[0].column)].width=min(42,max(13,max(len(str(c.value or "")) for c in col)+2))
 out=BytesIO(); wb.save(out); out.seek(0)
 return send_file(out,as_attachment=True,download_name="SUTO_S435_Configuration_Data.xlsx")
with app.app_context():
 db.create_all()
 if not User.query.filter_by(username=os.environ.get("ADMIN_USERNAME","admin")).first():
  u=User(username=os.environ.get("ADMIN_USERNAME","admin"),role="admin"); u.setpw(os.environ.get("ADMIN_PASSWORD","ChangeThis-Immediately-123")); db.session.add(u); db.session.commit()
if __name__=="__main__": app.run(host="0.0.0.0",port=int(os.environ.get("PORT",5000)))
