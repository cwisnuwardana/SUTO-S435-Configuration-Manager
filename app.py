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

SECTIONS = {'Basic Setup': [('Tag', '0–9999'), ('Fluid Type', 'Steam | Liquid | Gas'), ('Flow Span', '0–9000000'), ('Flow Unit', 't/h | L/h | NL/h | NL/min | m³/h | Nm³/h | kg/h'), ('Languange', 'Not specified'), ('Backlight', 'Always ON | Always Off | 15S | 30S | 1min | 2min | 3min | 5min')], 'Output Setup': [('Ouput Mode', 'Current+Pulse | Current+Freq | Current | Freq | Pulse'), ('PinOut Fun', '485 | PO'), ('Comm Address', '0–1247'), ('Band Rate', '300 | 600 | 1200 | 2400 | 4800 | 9600 | 19200 | 38400 | 57600 | 115200'), ('Frame Delay', '0–100'), ('HARTAddress', '0–63'), ('PVLoop', 'Enable | Disable')], 'User Setup': [('Fluid Density', '0–99999'), ('Size', '15 | 20 | 25 | 32 | 40 | 50 | 65 | 80 | 100 | 125 | 150 | 200 | 250 | 300'), ('K Fact', '5–59999'), ('Filt Time', '1–6'), ('Filt Type', 'F1 Filter | K1 Filter'), ('SFOC Value', '0–3000'), ('SFPC Value', '0–3000'), ('LowFlow Cutoff', '0–5'), ('Total Value', 'Not specified'), ('Analog Test', '0–24'), ('PO Test', '0–5000'), ('AO Hi 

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
    db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "s435_manager.db")
    url = get_setting("DATABASE_URL", "sqlite:///" + db_path.replace("\\", "/"))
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
