import os
import json
import hashlib
import hmac
from datetime import datetime
from io import BytesIO

import streamlit as st
from sqlalchemy import create_engine, String, Integer, Text, DateTime, ForeignKey, select, desc
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship, sessionmaker
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="SUTO S435 Configuration Manager", page_icon="assets/s435_icon.png", layout="wide")

SECTIONS = {'Basic Setup': [('Tag', '0–9999'), ('Fluid Type', 'Steam | Liquid | Gas'), ('Flow Span', '0–9000000'), ('Flow Unit', 't/h | L/h | NL/h | NL/min | m³/h | Nm³/h | kg/h'), ('Languange', 'Not specified'), ('Backlight', 'Always ON | Always Off | 15S | 30S | 1min | 2min | 3min | 5min')], 'Output Setup': [('Ouput Mode', 'Current+Pulse | Current+Freq | Current | Freq | Pulse'), ('PinOut Fun', '485 | PO'), ('Comm Address', '0–1247'), ('Band Rate', '300 | 600 | 1200 | 2400 | 4800 | 9600 | 19200 | 38400 | 57600 | 115200'), ('Frame Delay', '0–100'), ('HARTAddress', '0–63'), ('PVLoop', 'Enable | Disable')], 'User Setup': [('Fluid Density', '0–99999'), ('Size', '15 | 20 | 25 | 32 | 40 | 50 | 65 | 80 | 100 | 125 | 150 | 200 | 250 | 300'), ('K Fact', '5–59999'), ('Filt Time', '1–6'), ('Filt Type', 'F1 Filter | K1 Filter'), ('SFOC Value', '0–3000'), ('SFPC Value', '0–3000'), ('LowFlow Cutoff', '0–5'), ('Total Value', 'Not specified'), ('Analog Test', '0–24'), ('PO Test', '0–5000'), ('AO Hi Sat', '20–26.6'), ('AO Losat', '20–26.6'), ('User Password', 'Restricted – do not store here'), ('HT PWT', 'Disable | Enable')], 'Compense': [('Compense Mode', 'No | Gas_MTSP | Gas_STMP | Gas_STSP | Gas_MTMP | Super_MTSP | Super_STMP | Super_STSP | Super_MTMP | Satur_MT | Satur_MP | Satur_ST | Satur_SP'), ('RTD Sel', 'PT100 | PT1000'), ('Sensor Type', 'SensorGau | TransCurGau | SensorAbs | TansCurABS | TransVolGau | TransVolAbs'), ('PressMax', '0–1000000'), ('Pressure Unit', 'Mpa | Pa | Kpa'), ('PressCutOff', '0–100'), ('AtmSet', '0–1000000')], 'Sensor Setup': [('One key set', 'Enter'), ('AMP Range', '1 | 2 | 3 | 4 | 5 | 7 | 10 | 15 | 20 | 30 | 45 | 66 | 87 | 130 | 258'), ('CutoffFilt', '1–30'), ('Voltage min', '−5000–5000'), ('Voltage max', '−5000–5000'), ('TP Show', 'ShowTShowP | ShowTHideP | HideTShowP | HideTHideS'), ('Ouput Freq', 'Not specified')], 'Diagnosis Setup': [('CompSetPress', '−99999 … 99999'), ('CompSetTemp', '−273.15 … 9999'), ('Sense Delta', '0–6000'), ('NoiseCutoff', '0–6000'), ('FFTCutoff', '0–1000000000'), ('MeaFreMode', 'Mode 1 | Mode 2'), ('Noise Freq', '0–9999'), ('Factory Code2', '0–99999 | 0')], 'Trans Setup': [('WireMode', 'APL | APLTP | II | IIHART | IITP | IIHARTTP | III | IIIHART | III485 | IIITP | IIIHARTTP | III485TP'), ('Body Mater', 'SS304 | SS316'), ('Temp Rng', 'Standard | Extend'), ('Press Rat', '1.6 | 2.5 | 4.0 | 6.3 | Class 150 | Class 300 | Other'), ('Trans Code', '0–4000000000'), ('AnaloqZero', '0–65535'), ('AnalogFull', '0–65535'), ('CalRTDZero', 'Enter'), ('CalRTDZero2', '0–32767'), ('CalPRESSZero2', '0–32767'), ('CalRTDFull', 'Enter'), ('CarRTDFull2', '0–32767'), ('CalPRESSZero', 'Enter'), ('CalPRESSZero2 (2nd entry)', '0–32767'), ('CalPRESSFull', 'Enter'), ('CalPRESSFull2', '0–32767'), ('OneKeyClear', 'Disable'), ('Show Logo', 'Not specified'), ('RestoreALLDef', 'Not specified')], 'OptionParame': [('Freq01Atten', '0–3'), ('Freq02Atten', '0–3'), ('Freq03Atten', '0–3'), ('Freq04Atten', '0–3'), ('Freq05Atten', '0–3'), ('Freq06Atten', '0–3'), ('Freq07Atten', '0–3'), ('Freq08Atten', '0–3'), ('Freq09Atten', '0–3'), ('Freq10Atten', '0–3')], 'LinerFact': [('Line Crc Ena', 'Enable | Disable'), ('Linier CRC1', '0–10000'), ('LinierFact1', '0–10000'), ('Linier CRC2', '0–10000'), ('LinierFact2', '0–10000'), ('Linier CRC3', '0–10000'), ('LinierFact3', '0–10000'), ('Linier CRC4', '0–10000'), ('LinierFact4', '0–10000')], 'Engineer Mode': [('Run State', 'Done / Not Done'), ('Var List', 'Done / Not Done'), ('LCD Test', 'Done / Not Done'), ('Light Radio', '0–9'), ('Key Test', 'Done / Not Done'), ('Log', 'Done / Not Done'), ('MainBootLoader', 'OK / ESC'), ('DSPBootLoader', 'OK / ESC')]}

# Curated field behavior and ordering requested for the S435 Configuration Manager.
for _section, _items in SECTIONS.items():
    _updated = []
    for _name, _options in _items:
        if _section == "Basic Setup" and _name == "Languange":
            _options = "English"
        elif _section == "User Setup" and _name == "LowFlow Cutoff":
            _options = "1 | 2 | 3 | 4 | 5"
        elif _section == "User Setup" and _name == "Fluid Density":
            _options = "Steam density (enter value)"
        elif _section == "Trans Setup" and _name == "OneKeyClear":
            _options = "Enable | Disable"
        elif _section == "Trans Setup" and _name == "Show Logo":
            _options = "Show Logo | Hide Logo"
        elif _section == "Trans Setup" and _name == "RestoreALLDef":
            _options = "Enter"
        elif _section == "OptionParame" and _name.startswith("Freq") and _name.endswith("Atten"):
            _options = "1 | 2 | 3"
        elif _section == "Engineer Mode" and _name in {"Run State", "Var List", "LCD Test", "Key Test", "Log"}:
            _options = "Not Done | Done"         
        elif _section == "Engineer Mode" and _name in {"MainBootLoader", "DSPBootLoader"}:
            _options = "OK | ESC"
        elif _section == "Engineer Mode" and _name == "Light Radio":
            _options = "1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9"
        _updated.append((_name, _options))
    SECTIONS[_section] = _updated

# Keep the calibration fields in the requested sequence.
_trans_order = [
    "WireMode", "Body Mater", "Temp Rng", "Press Rat", "Trans Code",
    "AnaloqZero", "AnalogFull", "CalRTDZero", "CalRTDZero2", "CalRTDFull",
    "CarRTDFull2", "CalPRESSZero", "CalPRESSZero2", "CalPRESSFull",
    "CalPRESSFull2", "OneKeyClear", "Show Logo", "RestoreALLDef"
]
_trans_items = dict(SECTIONS["Trans Setup"])
SECTIONS["Trans Setup"] = [(_name, _trans_items[_name]) for _name in _trans_order]

PARAMS = [(section, name, options) for section, items in SECTIONS.items() for name, options in items]

def get_setting(name, default=None):
    value = os.environ.get(name)
    if value:
        return value
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default

def database_url():
    url = get_setting("DATABASE_URL", "sqlite:///s435_manager.db")
    url = url.replace("postgres://", "postgresql://", 1)
    if url.startswith("postgresql://"):
        url = url.replace("postgresql://", "postgresql+psycopg://", 1)
    return url

@st.cache_resource
def get_engine():
    url = database_url()
    kwargs = {"connect_args": {"check_same_thread": False}} if url.startswith("sqlite") else {}
    return create_engine(url, pool_pre_ping=True, **kwargs)

class Base(DeclarativeBase):
    pass

class User(Base):
    __tablename__ = "s435_users"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    username: Mapped[str] = mapped_column(String(80), unique=True, nullable=False)
    password_hash: Mapped[str] = mapped_column(String(255), nullable=False)
    role: Mapped[str] = mapped_column(String(20), default="technician")

class Unit(Base):
    __tablename__ = "s435_units"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    serial: Mapped[str] = mapped_column(String(100), unique=True, nullable=False)
    customer: Mapped[str] = mapped_column(String(160), default="")
    site: Mapped[str] = mapped_column(String(160), default="")
    location: Mapped[str] = mapped_column(String(160), default="")
    notes: Mapped[str] = mapped_column(Text, default="")
    created_by: Mapped[str] = mapped_column(String(80), default="")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    records: Mapped[list["Record"]] = relationship(back_populates="unit", cascade="all, delete-orphan")

class Record(Base):
    __tablename__ = "s435_records"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    unit_id: Mapped[int] = mapped_column(ForeignKey("s435_units.id"), nullable=False)
    stage: Mapped[str] = mapped_column(String(40), default="Initial")
    values_json: Mapped[str] = mapped_column(Text, nullable=False)
    notes: Mapped[str] = mapped_column(Text, default="")
    recorded_by: Mapped[str] = mapped_column(String(80), default="")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    unit: Mapped[Unit] = relationship(back_populates="records")

engine = get_engine()
Base.metadata.create_all(engine)
SessionLocal = sessionmaker(bind=engine, expire_on_commit=False)

def hash_password(password):
    salt = os.urandom(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 310000)
    return salt.hex() + "$" + digest.hex()

def verify_password(password, stored):
    try:
        salt_hex, digest_hex = stored.split("$", 1)
        digest = hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt_hex), 310000)
        return hmac.compare_digest(digest.hex(), digest_hex)
    except Exception:
        return False

def initialize_admin():
    with SessionLocal() as db:
        if db.scalar(select(User.id).limit(1)) is None:
            username = get_setting("ADMIN_USERNAME", "admin")
            password = get_setting("ADMIN_PASSWORD", "ChangeThis-Immediately-123")
            db.add(User(username=username, password_hash=hash_password(password), role="admin"))
            db.commit()

initialize_admin()

def login_screen():
    st.title("SUTO S435 Configuration Manager")
    st.caption("Instrument setup • Parameter records • History • Comparison • Excel export")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary", use_container_width=True)
    if submitted:
        with SessionLocal() as db:
            user = db.scalar(select(User).where(User.username == username.strip()))
            if user and verify_password(password, user.password_hash):
                st.session_state["user"] = {"username": user.username, "role": user.role}
                st.rerun()
            else:
                st.error("Login gagal. Periksa username dan password.")

def make_export():
    wb = Workbook()
    ws = wb.active
    ws.title = "S435 Units"
    ws.append(["Serial", "Customer", "Site", "Location", "Registered By", "Registered At"])
    with SessionLocal() as db:
        units = db.scalars(select(Unit).order_by(desc(Unit.created_at))).all()
        for unit in units:
            ws.append([unit.serial, unit.customer, unit.site, unit.location, unit.created_by, unit.created_at.strftime("%Y-%m-%d %H:%M")])
        sh = wb.create_sheet("Parameter Records")
        sh.append(["Serial", "Stage", "Section / Parameter", "Value", "Notes", "Recorded By", "Recorded At"])
        records = db.scalars(select(Record).order_by(desc(Record.created_at))).all()
        for record in records:
            unit = db.get(Unit, record.unit_id)
            for key, value in json.loads(record.values_json).items():
                sh.append([unit.serial if unit else "", record.stage, key, value, record.notes, record.recorded_by, record.created_at.strftime("%Y-%m-%d %H:%M")])
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="168A55")
        for col in sheet.columns:
            sheet.column_dimensions[get_column_letter(col[0].column)].width = min(42, max(13, max(len(str(c.value or "")) for c in col) + 2))
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()

if "user" not in st.session_state:
    login_screen()
    st.stop()

user = st.session_state["user"]
with st.sidebar:
    st.image("assets/suto_logo.png", use_container_width=True)
    st.image("assets/s435_icon.png", width=92)
    st.markdown("### S435 Configuration Manager")
    st.caption("SUTO iTEC Indonesia")
    st.write(f"Signed in: **{user['username']}**")
    page = st.radio("Navigation", ["Dashboard", "Register Unit", "Edit Unit", "Parameter Entry", "History & Compare", "Export", "Change Password"])
    if st.button("Logout", use_container_width=True):
        del st.session_state["user"]
        st.rerun()
    st.divider()
    st.caption("Developed by **SUTO iTEC Indonesia**")
    st.caption("Internal application • Not an official manufacturer software")

st.title("SUTO S435 Configuration Manager")
st.caption("Be Smart • Measure It • Deliver Results")
st.caption("Developed by SUTO iTEC Indonesia")

if page == "Change Password":
    st.subheader("Change Password")
    st.caption("Ganti password akun yang sedang digunakan.")
    with st.form("change_password_form"):
        current_password = st.text_input("Current Password", type="password")
        new_password = st.text_input("New Password", type="password")
        confirm_password = st.text_input("Confirm New Password", type="password")
        submitted = st.form_submit_button("Save New Password", type="primary")
    if submitted:
        if not current_password or not new_password or not confirm_password:
            st.error("Semua kolom wajib diisi.")
        elif new_password != confirm_password:
            st.error("New Password dan Confirm New Password tidak sama.")
        elif len(new_password) < 8:
            st.error("Password baru minimal 8 karakter.")
        else:
            with SessionLocal() as db:
                account = db.scalar(select(User).where(User.username == user["username"]))
                if not account or not verify_password(current_password, account.password_hash):
                    st.error("Current Password salah.")
                else:
                    account.password_hash = hash_password(new_password)
                    db.commit()
                    st.success("Password berhasil diperbarui. Gunakan password baru saat login berikutnya.")

elif page == "Dashboard":
    with SessionLocal() as db:
        units = db.scalars(select(Unit).order_by(desc(Unit.created_at))).all()
        unit_count = db.scalar(select(Unit.id).count()) if False else len(units)
        record_count = len(db.scalars(select(Record)).all())
    a, b, c = st.columns(3)
    a.metric("Registered Units", unit_count)
    b.metric("Parameter Records", record_count)
    c.metric("Parameters Available", len(PARAMS))
    st.subheader("Recently Registered Units")
    if units:
        st.dataframe([{"Serial": x.serial, "Customer": x.customer, "Site": x.site, "Location": x.location, "Registered": x.created_at.strftime("%Y-%m-%d %H:%M")} for x in units[:20]], use_container_width=True, hide_index=True)
    else:
        st.info("Belum ada unit terdaftar. Mulai dari Register Unit.")

elif page == "Register Unit":
    st.subheader("Register New S435 Unit")
    with st.form("new_unit"):
        serial = st.text_input("Serial Number *")
        customer = st.text_input("Customer")
        site = st.text_input("Site / Plant")
        location = st.text_input("Installation Location")
        notes = st.text_area("Notes")
        submitted = st.form_submit_button("Save Unit", type="primary")
    if submitted:
        if not serial.strip():
            st.error("Serial Number wajib diisi.")
        else:
            with SessionLocal() as db:
                exists = db.scalar(select(Unit).where(Unit.serial == serial.strip()))
                if exists:
                    st.error("Serial number sudah terdaftar.")
                else:
                    db.add(Unit(serial=serial.strip(), customer=customer.strip(), site=site.strip(), location=location.strip(), notes=notes.strip(), created_by=user["username"]))
                    db.commit()
                    st.success("Unit berhasil didaftarkan.")

elif page == "Edit Unit":
    st.subheader("Edit Registered S435 Unit")
    st.caption("Perbaiki serial number atau detail unit. Histori konfigurasi tetap terhubung ke unit yang sama.")
    with SessionLocal() as db:
        units = db.scalars(select(Unit).order_by(Unit.serial)).all()
        unit_options = {f"{u.serial} — {u.customer or 'No customer'}": u.id for u in units}
    if not unit_options:
        st.info("Belum ada unit yang bisa diedit.")
    else:
        selected_label = st.selectbox("Select Unit to Edit", list(unit_options))
        with SessionLocal() as db:
            selected_unit = db.get(Unit, unit_options[selected_label])
            current = {
                "serial": selected_unit.serial,
                "customer": selected_unit.customer or "",
                "site": selected_unit.site or "",
                "location": selected_unit.location or "",
                "notes": selected_unit.notes or "",
            }
        with st.form("edit_unit_form"):
            edited_serial = st.text_input("Serial Number *", value=current["serial"])
            edited_customer = st.text_input("Customer", value=current["customer"])
            edited_site = st.text_input("Site / Plant", value=current["site"])
            edited_location = st.text_input("Installation Location", value=current["location"])
            edited_notes = st.text_area("Notes", value=current["notes"])
            save_edit = st.form_submit_button("Save Unit Changes", type="primary")
        if save_edit:
            if not edited_serial.strip():
                st.error("Serial Number wajib diisi.")
            else:
                with SessionLocal() as db:
                    unit_to_edit = db.get(Unit, unit_options[selected_label])
                    duplicate = db.scalar(select(Unit).where(Unit.serial == edited_serial.strip(), Unit.id != unit_to_edit.id))
                    if duplicate:
                        st.error("Serial number tersebut sudah digunakan oleh unit lain.")
                    else:
                        unit_to_edit.serial = edited_serial.strip()
                        unit_to_edit.customer = edited_customer.strip()
                        unit_to_edit.site = edited_site.strip()
                        unit_to_edit.location = edited_location.strip()
                        unit_to_edit.notes = edited_notes.strip()
                        db.commit()
                        st.success("Data unit berhasil diperbarui. Histori konfigurasi tetap aman.")

elif page == "Parameter Entry":
    st.subheader("S435 Parameter Entry")
    with SessionLocal() as db:
        units = db.scalars(select(Unit).order_by(Unit.serial)).all()
        unit_options = {f"{u.serial} — {u.customer or 'No customer'}": u.id for u in units}
    if not unit_options:
        st.warning("Daftarkan unit terlebih dahulu.")
    else:
        selected_label = st.selectbox("Select S435 Unit", list(unit_options))
        stage = st.selectbox("Configuration Stage", ["Initial", "After Installation", "Maintenance", "Troubleshooting", "Final"])
        notes = st.text_area("Record Notes")
        with st.form("parameter_form"):
            values = {}
            for section, items in SECTIONS.items():
                with st.expander(f"{section} ({len(items)} parameters)", expanded=False):
                    for name, options in items:
                        key = f"{section} / {name}"
                        widget_key = f"param_{section}_{name}"
                        option_text = str(options).strip()

                        # Fixed-choice parameters use dropdowns; fixed text commands are displayed read-only.
                        if section == "Basic Setup" and name == "Languange":
                            values[key] = "English"
                            st.text_input(name, value="English", disabled=True, key=widget_key)
                        elif section == "Basic Setup" and name == "Fluid Type":
                            choices = ["Steam", "Liquid", "Gas"]
                            values[key] = st.selectbox(name, choices, index=0, key=widget_key)
                        elif section == "User Setup" and name == "Fluid Density":
                            values[key] = st.text_input(
                                name, key=widget_key,
                                help="Untuk steam, masukkan density sesuai kondisi tekanan dan temperatur. Tidak ada satu nilai density steam yang berlaku untuk semua kondisi."
                            )
                        elif option_text == "Enter":
                            values[key] = "Enter"
                            st.text_input(name, value="Enter", disabled=True, key=widget_key)
                        elif " | " in option_text:
                            choices = [item.strip() for item in option_text.split("|")]
                            values[key] = st.selectbox(
                                name,
                                choices,
                                key=widget_key,
                                help=f"Available options: {option_text}",
                            )
                        elif option_text in {"Disable"}:
                            values[key] = st.selectbox(name, [option_text], key=widget_key)
                        elif section == "Engineer Mode" and name in {"Run State", "Var List", "LCD Test", "Key Test", "Log"}:
                            values[key] = st.selectbox(name, ["Not Done", "Done"], key=widget_key)
                        else:
                            values[key] = st.text_input(
                                name,
                                key=widget_key,
                                help=f"Reference: {option_text}",
                            )
            submitted = st.form_submit_button("Save Parameter Record", type="primary", use_container_width=True)
        if submitted:
            with SessionLocal() as db:
                record = Record(unit_id=unit_options[selected_label], stage=stage, values_json=json.dumps(values, ensure_ascii=False), notes=notes, recorded_by=user["username"])
                db.add(record)
                db.commit()
            st.success("Parameter record berhasil disimpan.")

elif page == "History & Compare":
    st.subheader("Configuration History")
    with SessionLocal() as db:
        units = db.scalars(select(Unit).order_by(Unit.serial)).all()
        unit_options = {f"{u.serial} — {u.customer or 'No customer'}": u.id for u in units}
        if not unit_options:
            st.info("Belum ada unit.")
        else:
            selected_label = st.selectbox("Select Unit", list(unit_options))
            records = db.scalars(select(Record).where(Record.unit_id == unit_options[selected_label]).order_by(desc(Record.created_at))).all()
            if not records:
                st.info("Belum ada parameter record untuk unit ini.")
            else:
                st.dataframe([{"Record ID": r.id, "Stage": r.stage, "Date": r.created_at.strftime("%Y-%m-%d %H:%M"), "By": r.recorded_by, "Notes": r.notes} for r in records], use_container_width=True, hide_index=True)
                record_labels = {f"ID {r.id} | {r.stage} | {r.created_at:%Y-%m-%d %H:%M}": r for r in records}
                chosen = st.selectbox("View Record", list(record_labels))
                selected_record = record_labels[chosen]
                st.json(json.loads(selected_record.values_json), expanded=False)
                if len(records) >= 2:
                    st.markdown("#### Compare Two Records")
                    left = st.selectbox("Older / Baseline record", list(record_labels), index=1 if len(records)>1 else 0, key="compare_left")
                    right = st.selectbox("Newer / Compare record", list(record_labels), index=0, key="compare_right")
                    if left != right:
                        old_values = json.loads(record_labels[left].values_json)
                        new_values = json.loads(record_labels[right].values_json)
                        rows = []
                        for key in old_values:
                            old, new = old_values.get(key, ""), new_values.get(key, "")
                            rows.append({"Section / Parameter": key, "Baseline": old, "Compared": new, "Status": "Changed" if old != new else "Same"})
                        st.dataframe(rows, use_container_width=True, hide_index=True)

elif page == "Export":
    st.subheader("Export Configuration Data")
    st.write("Download daftar unit dan seluruh parameter records dalam satu workbook Excel.")
    st.download_button("Download Excel", data=make_export(), file_name="SUTO_S435_Configuration_Data.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

st.divider()
st.caption(f"Logged in as {user['username']} • {len(PARAMS)} S435 parameters")
