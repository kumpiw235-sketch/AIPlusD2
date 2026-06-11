import os
import io
import re
import json
import datetime

import holidays
import docx
import pandas as pd
import streamlit as st
import google.generativeai as genai
from PIL import Image
from docxtpl import DocxTemplate
from bahttext import bahttext
from docx.shared import Cm, Pt
from docx.oxml.ns import qn

# ==========================================
# 0. ค่าคงที่ (Constants) — แก้ที่เดียวใช้ทั้งระบบ
# ==========================================
MODEL_NAME = "gemini-3.1-flash-lite"      # ✅ รุ่น GA (เปลี่ยนจาก -preview ที่ถูกปิดไปแล้ว)
TEMPLATE_PATH = "templat patsadu.docx"    # ⚠️ ต้องตรงกับชื่อไฟล์เทมเพลตจริงในโฟลเดอร์เดียวกับโปรแกรม
MAX_FILES = 10
VAT_RATE = 0.07
WHT_RATE = 0.01
WHT_THRESHOLD = 500

# ข้อมูลโรงเรียน (ค่าตั้งต้น) — ใช้เป็นค่าเริ่มต้น และเป็นค่าสำรองเมื่อ AI อ่านไม่ได้
SCHOOL_DEFAULTS = {
    "school_name": "โรงเรียนหินตลาดศรีสง่าวิทยา",
    "director_name": "นายอภิมุข ลี้พงษ์กุล",
    "sign_position": "ผู้อำนวยการโรงเรียนหินตลาดศรีสง่าวิทยา",
    "patsadu_head": "นางสาวศลิษา พลเขต",
    "patsadu_officer": "นางสาวโสภา กุลากุล",
    "finance_officer": "นางอมรรัตน์ ทิพย์พรมมา",
    "school_tax_id": "0994000476451",
    "school_address": "145 หมู่ 2 ตำบลโนนสะอาด อำเภอศรีบุญเรือง จังหวัดหนองบัวลำภู",
}

TEACHER_LIST = [
    "-", "นายเชาว์ แดขุนทด", "นางสาวกนกภรณ์ พัฒนาศูนย์", "นางสาวชมชนก ชัยปัญญา",
    "นายณัฐพล กันพล ", "นางธัญญารัตน์ หมื่นภักดี", "นายธีระพงษ์ คำพระธิก", "นางนงนุช บัวงาม",
    "นางสาวรัชดาวรรณ นาเมฆ", "นางรัชนก คำพระธิก ", "นายวชิระวิชญ์ หินซุยอัครภา",
    "นางสาวศลิษา พลเขต", "นางสาวสายฝน เจริญ", "นางสาวสุภาวดี เหลาบับภา", "นางสาวโสภา กุลากุล",
    "นางอมรรัตน์ ทิพย์พรมมา", "นางสาวอุดมลักษณ์ ประพงษ์", "นายพิพัฒน์ ทิพย์พรมมา",
]
DEPT_LIST = ["ไม่ระบุ", "งานบริหารวิชาการ", "งานบริหารงานทั่วไป", "งานบริหารงานงบประมาณ", "งานบริหารงานบุคคล"]

# ใช้ตอนแกะวันที่ (ตัวย่อ 12 + ตัวเต็ม 12 คู่กัน เลยใช้ (i % 12) + 1)
THAI_MONTHS_PARSE = [
    "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
    "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]
# ใช้ตอนแปลงวันที่เป็นข้อความไทย (index 0 เว้นว่างเพื่อให้ index ตรงกับเลขเดือน)
THAI_MONTHS_FULL = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]


# ==========================================
# 0.1 ฟังก์ชันช่วยทั่วไป (Helpers)
# ==========================================
def to_bool(value):
    """แปลงค่าที่อาจเป็นสตริง 'True'/'False' ให้เป็น bool จริง (กันบั๊กสตริง 'False' ที่เป็น truthy)"""
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ("true", "1", "yes", "ใช่")


def is_meaningful(value):
    """เช็กว่าค่าที่ AI ส่งมา 'ใช้ได้จริง' หรือไม่ (ไม่ว่าง ไม่ใช่ none/null)"""
    return bool(value) and str(value).strip().lower() not in ("none", "null", "undefined", "")


def no_none(value):
    return "" if str(value).strip().lower() in ("none", "null", "undefined") else str(value)


def fmt_n(x):
    try:
        num = float(x)
        return f"{num:,.0f}" if num.is_integer() else f"{num:,.2f}"
    except (ValueError, TypeError):
        return str(x)


def sanitize_filename(name):
    """กรองอักขระต้องห้ามออกจากชื่อไฟล์ ป้องกัน save ไม่สำเร็จเมื่อชื่อร้านมี / \\ : * ? เป็นต้น"""
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", str(name)).strip()
    return cleaned or "ไม่ระบุ"


@st.cache_resource
def get_thai_holidays():
    """สร้างออบเจ็กต์วันหยุดไทยครั้งเดียวแล้ว cache ไว้ (เดิมสร้างใหม่ทุกครั้งที่เรียก work_day)"""
    return holidays.Thailand()


def work_day(d, days, fw=True):
    """เลื่อนวันที่ไปข้างหน้า/ข้างหลังตามจำนวนวันทำการ (ข้ามเสาร์-อาทิตย์และวันหยุดราชการ)"""
    hol = get_thai_holidays()
    step = datetime.timedelta(days=1 if fw else -1)
    while days > 0:
        d += step
        if d.weekday() < 5 and d not in hol:
            days -= 1
    return d


def thai_date(d):
    return f"วันที่ {d.day} เดือน {THAI_MONTHS_FULL[d.month]} พ.ศ. {d.year + 543}"


def parse_thai_date(raw_text, fallback):
    """อ่านวันที่ภาษาไทยจากข้อความที่ AI แกะมา ถ้าอ่านไม่ได้ให้คืนค่า fallback"""
    if raw_text in ("ไม่มี", ""):
        return fallback

    month_idx = next(((i % 12) + 1 for i, m in enumerate(THAI_MONTHS_PARSE) if m in raw_text), 0)
    nums = re.findall(r"\d+", raw_text)
    try:
        if month_idx > 0 and len(nums) >= 2:
            y_raw = int(nums[-1])
            y = y_raw + 2500 if y_raw < 100 else y_raw
            y -= 543 if y > 2500 else 0
            day = int(nums[0])
            if 1 <= day <= 31:
                return datetime.date(y, month_idx, day)
        elif len(nums) >= 3:
            n1, n2, n3 = int(nums[0]), int(nums[1]), int(nums[2])
            if n1 > 1000:
                y, m, d = n1, n2, n3
            elif n3 > 1000:
                y, m, d = n3, n2, n1
            else:
                y, m, d = n3 + 2500, n2, n1
            y -= 543 if y > 2500 else 0
            if 1 <= m <= 12 and 1 <= d <= 31:
                return datetime.date(y, m, d)
    except (ValueError, TypeError):
        pass
    return fallback


def read_word(file_data):
    """ดึงข้อความจากไฟล์ Word (.docx) ทั้งย่อหน้าและตาราง"""
    document = docx.Document(file_data)
    paragraphs = "\n".join(p.text for p in document.paragraphs if p.text.strip())
    tables = "\n".join(
        " | ".join(c.text.strip() for c in row.cells if c.text.strip())
        for table in document.tables for row in table.rows
    )
    return paragraphs + ("\n" + tables if tables else "")


def read_excel(file_data):
    """ดึงข้อมูลจากไฟล์ Excel (สูงสุด 50 แถวแรก)"""
    df = pd.read_excel(file_data, engine="openpyxl")
    df = df.dropna(how="all", axis=1).dropna(how="all", axis=0)
    return df.head(50).to_string(index=False)


def get_gemini_model(api_key):
    genai.configure(api_key=api_key)
    # บังคับให้โมเดลตอบกลับเป็น JSON ที่ถูกต้องเสมอ (กัน json.loads พังจาก markdown/ลูกน้ำเกิน)
    return genai.GenerativeModel(
        MODEL_NAME,
        generation_config={"response_mime_type": "application/json"},
    )


def extract_json(text):
    """ดึงก้อน JSON ก้อนแรกจากข้อความที่ AI ตอบกลับ คืน dict หรือ None"""
    match = re.search(r"\{[\s\S]*\}", text)
    return json.loads(match.group(0)) if match else None


def compose_project_activity(model, items, reason):
    """🆕 ให้ AI แต่ง 'ชื่อโครงการ' และ 'ชื่อกิจกรรม' จากรายการพัสดุปัจจุบัน เมื่อไม่มีข้อมูลส่งเข้ามา"""
    item_names = ", ".join(
        str(i.get("name", "")).strip() for i in items if str(i.get("name", "")).strip()
    )
    prompt = (
        "คุณเป็นเจ้าหน้าที่พัสดุโรงเรียน ช่วยตั้ง 'ชื่อโครงการ' และ 'ชื่อกิจกรรม' "
        "ให้เหมาะสมกับการจัดซื้อจัดจ้างต่อไปนี้ โดยใช้ภาษาราชการที่กระชับ สื่อความหมายชัดเจน "
        "และสอดคล้องกับงานของโรงเรียน\n"
        f"รายการพัสดุ: {item_names or 'ไม่ระบุ'}\n"
        f"เหตุผล/บริบท: {reason or 'ไม่ระบุ'}\n"
        'ตอบกลับเป็น JSON เท่านั้น ห้ามมีคำอธิบายอื่น รูปแบบ: '
        '{"project_name": "...", "activity_name": "..."}'
    )
    response = model.generate_content(prompt)
    return extract_json(response.text) or {}


def build_fine_rate(doc_type):
    """ข้อความอัตราค่าปรับกรณีส่งมอบล่าช้า ตามประเภทงาน (จุด 3)"""
    if doc_type == "จัดจ้าง":
        return "ค่าปรับร้อยละ 0.10 ของราคางานจ้างทั้งหมด ต่อวัน แต่ไม่ต่ำกว่าวันละ 100 บาท"
    return "ค่าปรับร้อยละ 0.20 ของราคาพัสดุที่ยังไม่ได้รับมอบ ต่อวัน"


def build_procurement_method(doc_type):
    """ข้อความวิธีจัดซื้อจัดจ้าง + อ้างอิงระเบียบ (จุด 6) — กรณีวงเงินไม่เกิน 500,000 บาท"""
    word = "จัดจ้าง" if doc_type == "จัดจ้าง" else "จัดซื้อ"
    return (
        f"ดำเนินการ{word}โดยวิธีเฉพาะเจาะจง ตามพระราชบัญญัติการจัดซื้อจัดจ้างและการบริหารพัสดุภาครัฐ "
        "พ.ศ. 2560 มาตรา 56 วรรคหนึ่ง (2) (ข) ประกอบระเบียบกระทรวงการคลังว่าด้วยการจัดซื้อจัดจ้างและ"
        "การบริหารพัสดุภาครัฐ พ.ศ. 2560 ข้อ 79 เนื่องจากการจัดซื้อจัดจ้างครั้งนี้มีวงเงินไม่เกิน 500,000 บาท"
    )


def check_duty_conflicts(director, head, officer, inspectors):
    """ตรวจการแบ่งแยกหน้าที่ (จุด 5): กรรมการตรวจรับต้องไม่ซ้ำกับผู้อนุมัติ/เจ้าหน้าที่พัสดุ และไม่ซ้ำกันเอง"""
    def norm(x):
        return (x or "").strip()

    role_people = [("ผู้อนุมัติ (ผอ.)", norm(director)),
                   ("หัวหน้าเจ้าหน้าที่พัสดุ", norm(head)),
                   ("เจ้าหน้าที่พัสดุ", norm(officer))]
    insp_labels = ["ประธานกรรมการตรวจรับ", "กรรมการตรวจรับ", "กรรมการและเลขานุการ"]
    insp = [norm(n) for n in inspectors]
    conflicts = []
    for label, name in zip(insp_labels, insp):
        if not name or name == "-":
            continue
        for rlabel, rname in role_people:
            if rname and rname != "-" and name == rname:
                conflicts.append(f"'{name}' เป็นทั้ง {label} และ {rlabel} ไม่ได้ (ขัดหลักการแบ่งแยกหน้าที่ตามระเบียบพัสดุ)")
    for i in range(len(insp)):
        for j in range(i + 1, len(insp)):
            if insp[i] and insp[i] != "-" and insp[i] == insp[j]:
                conflicts.append(f"'{insp[i]}' ถูกระบุเป็นกรรมการตรวจรับซ้ำกัน 2 ตำแหน่ง")
    return list(dict.fromkeys(conflicts))  # ลบข้อความซ้ำ


# ชื่อแอตทริบิวต์ฟอนต์ใน <w:rFonts>
_FONT_FACE_ATTRS = ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs")
_FONT_THEME_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")


def _force_rfonts(rfonts, font_name):
    """ตั้งฟอนต์ทุกชุดใน <w:rFonts> และลบการอ้างอิงธีม (asciiTheme ฯลฯ) ออก
    ⭐ สำคัญมาก: ถ้าไม่ลบ *Theme ออก Word จะใช้ฟอนต์จาก 'ธีม' แทนฟอนต์ที่เราตั้งตรง
    ทำให้ผลลัพธ์ไม่เป็น TH Sarabun New แม้จะตั้ง ascii/cs ไว้แล้ว"""
    for attr in _FONT_THEME_ATTRS:
        rfonts.attrib.pop(qn(attr), None)
    for attr in _FONT_FACE_ATTRS:
        rfonts.set(qn(attr), font_name)


def set_run_font(run, font_name="TH Sarabun New"):
    """บังคับฟอนต์ของ run ให้เป็น font_name ครบทุกชุด รวม w:cs (ภาษาไทยเป็น complex script)"""
    run.font.name = font_name
    rpr = run._element.rPr
    if rpr is None:
        return
    rfonts = rpr.rFonts if rpr.rFonts is not None else rpr.get_or_add_rFonts()
    _force_rfonts(rfonts, font_name)


def force_styles_and_defaults(document, font_name="TH Sarabun New"):
    """ตั้งฟอนต์ให้ค่าเริ่มต้นของเอกสาร (docDefaults) และทุกสไตล์ พร้อมลบการอ้างอิงธีม
    ครอบคลุมข้อความที่อิงฟอนต์จากสไตล์/ค่าเริ่มต้น ไม่ใช่แค่ที่ตั้งตรงที่ run"""
    try:
        styles_el = document.styles.element
        for rfonts in styles_el.iter(qn("w:rFonts")):
            _force_rfonts(rfonts, font_name)
    except Exception:
        pass


def _iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p
            for nested in cell.tables:
                yield from _iter_table_paragraphs(nested)


def iter_all_paragraphs(document):
    """ไล่ทุกย่อหน้าในเอกสาร: เนื้อหา, ตาราง (รวมตารางซ้อน), หัวกระดาษและท้ายกระดาษ"""
    for p in document.paragraphs:
        yield p
    for table in document.tables:
        yield from _iter_table_paragraphs(table)
    for section in document.sections:
        for hf in (section.header, section.footer,
                   section.first_page_header, section.first_page_footer,
                   section.even_page_header, section.even_page_footer):
            for p in hf.paragraphs:
                yield p
            for table in hf.tables:
                yield from _iter_table_paragraphs(table)


def apply_font_all(document, font_name="TH Sarabun New"):
    """บังคับทั้งเอกสารให้ใช้ฟอนต์เดียว (คงขนาดฟอนต์เดิมไว้) ไม่ว่าเทมเพลตจะตั้งฟอนต์อะไรมา
    แก้ปัญหาเอกสารที่ render จากเทมเพลตไม่แสดงเป็น TH Sarabun New โดยเฉพาะข้อความภาษาไทย"""
    force_styles_and_defaults(document, font_name)
    for paragraph in iter_all_paragraphs(document):
        for run in paragraph.runs:
            try:
                set_run_font(run, font_name)
            except Exception:
                pass


# ==========================================
# 1. ตั้งค่าหน้าจอ UI & CSS
# ==========================================
st.set_page_config(page_title="AIplusDระบบทำเอกสารพัสดุ", page_icon="📅", layout="wide")
st.markdown("""<style>
/* ===== โทนสีรวม: นุ่ม สบายตา (Soft Professional) ไม่ใช้พื้นหลังม่วงจัด ===== */
.stApp { background: linear-gradient(160deg, #eef2f7 0%, #e7ecf3 100%) !important; }

/* ช่องกรอกข้อมูล: ขาวสะอาด ขอบนุ่ม */
.stTextInput input, .stSelectbox select, .stTextArea textarea, .stDateInput input, .stDataEditor {
  background: #ffffff !important; color: #2b3a4a !important; border-radius: 10px !important;
  border: 1px solid #dfe5ec !important; padding: 10px !important; box-shadow: 0 1px 3px rgba(0,0,0,0.04);
}

/* แถบหัวข้อแต่ละขั้นตอน — สีประจำขั้นตอน (โทนกลาง ไม่แสบตา) */
.header-zone { padding: 15px 25px; border-radius: 12px; margin-bottom: 22px; color: #fff !important; font-weight: 600; box-shadow: 0 4px 14px rgba(0,0,0,0.08); }
.header-zone h3 { margin: 0 !important; color: #fff !important; font-size: 1.25rem !important; }
.header-blue   { background: linear-gradient(135deg, #4a76a8 0%, #6791bd 100%); }   /* ขั้นตอน 1: นำเข้า (น้ำเงิน) */
.header-orange { background: linear-gradient(135deg, #bb8636 0%, #d2a258 100%); }   /* ขั้นตอน 2: ตรวจสอบ (เหลืองอำพัน) */
.header-green  { background: linear-gradient(135deg, #559068 0%, #74b385 100%); }   /* ขั้นตอน 3: สร้าง (เขียว) */

/* ปุ่มทั่วไป: โทนอ่อนสะอาดตา */
.stButton>button { border-radius: 11px; padding: 13px 28px; font-weight: 700; transition: all 0.25s; background: #ffffff; color: #2b3a4a; border: 1px solid #d4dbe4; }
.stButton>button:hover { transform: translateY(-1px); box-shadow: 0 5px 14px rgba(60,80,110,0.12); border-color: #9db4cf; background: #f7f9fc; }
/* ปุ่มหลัก (Primary): สีกระทำหลัก */
.stButton button[kind="primary"], button[data-testid="baseButton-primary"], [data-testid="stBaseButton-primary"] {
  background: #3f6896 !important; color: #ffffff !important; border: none !important;
}
.stButton button[kind="primary"]:hover, button[data-testid="baseButton-primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
  background: #355a83 !important; box-shadow: 0 6px 16px rgba(63,104,150,0.28) !important;
}

/* เมนูนำทาง 3 ขั้นตอน — สีประจำแต่ละขั้นชัดเจน */
div[role="radiogroup"] { gap: 6px; background: rgba(255,255,255,0.6); padding: 6px 8px; border-radius: 12px; margin-bottom: 12px; }
div[role="radiogroup"] label { padding: 8px 16px; border-radius: 9px 9px 0 0; font-weight: 700; color: #46586b; transition: all 0.2s; border-bottom: 3px solid transparent; }
div[role="radiogroup"] label:hover { background: rgba(0,0,0,0.03); }
div[role="radiogroup"] label:has(input:checked) { box-shadow: 0 2px 7px rgba(0,0,0,0.10); }
div[role="radiogroup"] label:nth-of-type(1) { border-bottom-color: #4a76a8; }
div[role="radiogroup"] label:nth-of-type(2) { border-bottom-color: #bb8636; }
div[role="radiogroup"] label:nth-of-type(3) { border-bottom-color: #559068; }
div[role="radiogroup"] label:nth-of-type(1):has(input:checked) { background: #4a76a8; color: #ffffff; }
div[role="radiogroup"] label:nth-of-type(2):has(input:checked) { background: #bb8636; color: #ffffff; }
div[role="radiogroup"] label:nth-of-type(3):has(input:checked) { background: #559068; color: #ffffff; }

/* ช่องอัปโหลด (ขั้นตอน 1 = น้ำเงิน) */
[data-testid="stFileUploaderDropzone"] { background: #ffffff !important; border: 2.5px dashed #87a6c9 !important; border-radius: 16px !important; padding: 32px 24px !important; transition: all 0.25s; }
[data-testid="stFileUploaderDropzone"]:hover { border-color: #4a76a8 !important; background: #f5f8fc !important; box-shadow: 0 8px 22px rgba(74,118,168,0.15); }
</style>""", unsafe_allow_html=True)

# ----- เตรียม session_state -----
DEFAULT_STATE = {
    "data": {"doc_type": "จัดซื้อ", "shop_name": "", "items": []},
    "file_queue": [],
    "cam_key": 0,
    "uploader_key": 0,
    "success_msg": "",
    "doc_bytes": None,
    "doc_filename": "",
    "camera_on": False,
    "form": None,
}
for k, v in DEFAULT_STATE.items():
    if k not in st.session_state:
        st.session_state[k] = v

# นำค่าข้อมูลโรงเรียนที่ AI อ่านได้จากรอบก่อน (ถ้ามี) มาเติมช่อง — ต้องทำก่อนสร้าง widget
if "pending_school" in st.session_state:
    for field, val in st.session_state.pending_school.items():
        st.session_state[field] = val
    del st.session_state["pending_school"]

# ตั้งค่าเริ่มต้นข้อมูลโรงเรียนครั้งแรกเท่านั้น หลังจากนี้ค่าจะคงอยู่ (รวมถึงค่าที่ผู้ใช้แก้เอง)
for field, default in SCHOOL_DEFAULTS.items():
    if field not in st.session_state:
        st.session_state[field] = default

# ----- หัวเรื่อง + คู่มือย่อ -----
st.write('<p style="font-size:36px; font-weight:bold; color:#2C3E50; margin-bottom:5px; text-shadow: 1px 1px 3px rgba(255,255,255,0.7);">📅 AIplusD</p>', unsafe_allow_html=True)
st.write('<p style="color:#4a4a4a; font-size:18px; font-weight:500;">AIplusD ระบบทำเอกสารพัสดุ สะดวก รวดเร็ว และเป็นระเบียบตามระเบียบพัสดุ</p>', unsafe_allow_html=True)

if st.session_state.get("success_msg"):
    st.success(st.session_state.success_msg)
    st.session_state.success_msg = ""

st.markdown(
    '<div style="background:rgba(255,255,255,0.85);padding:10px 18px;border-radius:10px;border-left:5px solid #4a76a8;margin-bottom:10px;">'
    '<b>วิธีใช้งาน 3 ขั้นตอน:</b> &nbsp;1️⃣ <b>นำเข้าเอกสาร</b> อัปโหลดบิลแล้วให้ AI แกะข้อมูล &nbsp;→&nbsp; '
    '2️⃣ <b>ตรวจสอบข้อมูล</b> แก้ไขให้ถูกต้อง &nbsp;→&nbsp; 3️⃣ <b>สร้างเอกสาร</b> กดสร้างและดาวน์โหลด</div>',
    unsafe_allow_html=True,
)

# ----- Sidebar: ตั้งค่าระบบ -----
with st.sidebar:
    st.markdown("### ⚙️ ตั้งค่าระบบ")
    with st.expander("🏢 ข้อมูลโรงเรียน (ตั้งครั้งเดียว)", expanded=False):
        st.caption("ค่าเหล่านี้จะคงอยู่เสมอ หาก AI อ่านจากเอกสารไม่ได้ ระบบจะใช้ค่าที่ตั้งไว้นี้")
        sys_school = st.text_input("ชื่อโรงเรียน", key="school_name")
        sys_director = st.text_input("ผู้อำนวยการโรงเรียน", key="director_name")
        sys_sign_pos = st.text_input("ตำแหน่งผู้ลงนาม", key="sign_position")
        sys_patsadu_head = st.text_input("หัวหน้าเจ้าหน้าที่", key="patsadu_head")
        sys_patsadu = st.text_input("เจ้าหน้าที่พัสดุ", key="patsadu_officer")
        sys_finance = st.text_input("เจ้าหน้าที่การเงิน", key="finance_officer")
        sys_tax = st.text_input("เลขผู้เสียภาษี", key="school_tax_id")
        sys_address = st.text_area("ที่อยู่โรงเรียน", key="school_address")
        if st.button("↺ คืนค่าเริ่มต้นข้อมูลโรงเรียน", use_container_width=True):
            st.session_state.pending_school = dict(SCHOOL_DEFAULTS)
            st.rerun()
    st.markdown("---")
    api_key = st.text_input("🔑 ใส่ Gemini API Key:", type="password")
    if api_key:
        st.success("เชื่อมต่อ API Key แล้ว ✓")
    else:
        st.warning("ยังไม่ได้ใส่ API Key")

# ==========================================
# 2. เมนูนำทาง 3 ขั้นตอน
#    ใช้ radio เก็บสถานะใน session_state แทน st.tabs (ซึ่งจะลืมแท็บที่เปิดอยู่ทุกครั้งที่รีรัน
#    ทำให้เด้งกลับไปแท็บแรกเมื่อกดติ๊ก/แก้ค่า)
# ==========================================
NAV_OPTIONS = ["1️⃣ 📤 นำเข้าเอกสาร", "2️⃣ 📝 ตรวจสอบข้อมูล", "3️⃣ 🖨️ สร้างเอกสาร"]

# คำสั่งย้ายหน้าจากการทำงานก่อนหน้า (เช่น หลังแกะข้อมูล) ต้องตั้งค่าก่อนสร้าง widget
if "goto_nav" in st.session_state:
    st.session_state.nav = st.session_state.pop("goto_nav")
if "nav" not in st.session_state:
    st.session_state.nav = NAV_OPTIONS[0]

nav = st.radio("ขั้นตอนการทำงาน", NAV_OPTIONS, key="nav", horizontal=True, label_visibility="collapsed")

# ------------------------------------------
# ขั้นตอน 1: นำเข้าเอกสาร + ให้ AI แกะข้อมูล
# ------------------------------------------
files_to_send_ai, text_from_docs = [], []

if nav == NAV_OPTIONS[0]:
    st.markdown('<div class="header-zone header-blue"><h3>📤 นำเข้าข้อมูลพัสดุ</h3></div>', unsafe_allow_html=True)

    # ----- โซนอัปโหลด (เด่นชัด เต็มความกว้าง) -----
    st.markdown(
        '<div style="text-align:center;font-size:20px;font-weight:800;color:#15406b;margin-bottom:2px;">'
        '📤 อัปโหลดเอกสารของคุณที่นี่</div>'
        '<div style="text-align:center;color:#4a4a4a;font-size:14px;margin-bottom:12px;">'
        'รองรับ &nbsp;🖼️ รูปภาพ &nbsp;·&nbsp; 📄 PDF &nbsp;·&nbsp; 📝 Word &nbsp;·&nbsp; 📊 Excel'
        '&nbsp;&nbsp;|&nbsp;&nbsp; สูงสุด 10 ไฟล์ &nbsp;&nbsp;|&nbsp;&nbsp; ลากไฟล์มาวาง หรือคลิกเลือกไฟล์</div>',
        unsafe_allow_html=True,
    )

    uploaded_files = st.file_uploader(
        "อัปโหลดไฟล์",
        type=["png", "jpg", "jpeg", "pdf", "doc", "docx", "xlsx", "xls"],
        accept_multiple_files=True,
        key=f"uploader_{st.session_state.uploader_key}",
        label_visibility="collapsed",
    )
    if uploaded_files:
        added_new = False
        existing_names = [f[0] for f in st.session_state.file_queue]
        for file in uploaded_files:
            source_name = f"ไฟล์: {file.name}"
            if source_name not in existing_names and len(st.session_state.file_queue) < MAX_FILES:
                st.session_state.file_queue.append((source_name, file))
                added_new = True
        if added_new:
            st.session_state.uploader_key += 1
            st.rerun()

    # ----- ตัวเลือกเสริม: ถ่ายด้วยกล้อง -----
    st.markdown('<div style="text-align:center;color:#7a7a7a;font-weight:600;margin:12px 0 6px;">— หรือถ่ายรูปบิลด้วยกล้อง —</div>', unsafe_allow_html=True)
    cam_l, cam_c, cam_r = st.columns([1, 2, 1])
    with cam_c:
        if not st.session_state.camera_on:
            if st.button("📷 เปิดกล้องถ่ายบิล", use_container_width=True):
                st.session_state.camera_on = True
                st.rerun()
        else:
            camera_photo = st.camera_input("ถ่ายรูปบิล ", key=f"camera_{st.session_state.cam_key}")
            if st.button("✖️ ปิดกล้อง", use_container_width=True):
                st.session_state.camera_on = False
                st.rerun()
            if camera_photo:
                if len(st.session_state.file_queue) < MAX_FILES:
                    st.session_state.file_queue.append((f"กล้อง: รูปที่ {len(st.session_state.file_queue) + 1}", camera_photo))
                    st.session_state.cam_key += 1
                    st.rerun()
                else:
                    st.warning(f"⚠️ คิวไฟล์เต็ม {MAX_FILES} ไฟล์แล้วครับ!")

    all_temp_files = st.session_state.file_queue

    if not all_temp_files:
        st.info("📥 ยังไม่มีไฟล์ในคิว — ถ่ายรูปบิลหรืออัปโหลดไฟล์เพื่อเริ่มต้นได้เลยครับ")
    else:
        st.markdown("---")
        col_dash_title, col_dash_btn = st.columns([3, 1])
        col_dash_title.markdown(f"<div style='font-size:14px;font-weight:700;color:#1e3a5f;padding-top:8px;'>📋 ไฟล์ที่เตรียมส่งให้ AI (พร้อมส่ง {len(all_temp_files)} ไฟล์)</div>", unsafe_allow_html=True)
        if col_dash_btn.button("🗑️ ล้างคิวทั้งหมด", use_container_width=True):
            st.session_state.file_queue = []
            st.session_state.cam_key += 1
            st.session_state.uploader_key += 1
            st.rerun()

        st.markdown('<div style="background-color:rgba(240,253,244,0.9);padding:6px 12px;border-radius:8px;border:1px solid #bbf7d0;margin-bottom:8px;"><p style="margin:0;color:#166534;font-size:12px;"><b>📑 รายการไฟล์ในคิว (กด ❌ เพื่อลบทีละไฟล์):</b></p></div>', unsafe_allow_html=True)

        for idx, (source, file_data) in enumerate(st.session_state.file_queue):
            file_name = file_data.name.lower() if hasattr(file_data, "name") else ""
            icon = "📁"

            if file_name.endswith((".png", ".jpg", ".jpeg")) or "กล้อง" in source:
                icon = "🖼️"
                try:
                    file_data.seek(0)  # รีเซ็ตตัวชี้ไฟล์ก่อนอ่านซ้ำ กันรูปอ่านไม่ออกตอนรีรัน
                    files_to_send_ai.append(Image.open(file_data))
                except Exception:
                    st.warning(f"⚠️ เปิดรูปภาพไม่สำเร็จ ({source})")
            elif file_name.endswith(".pdf"):
                icon = "📄"
                file_data.seek(0)
                files_to_send_ai.append({"mime_type": "application/pdf", "data": file_data.getvalue()})
            elif file_name.endswith((".docx", ".doc")):
                icon = "📝"
                try:
                    file_data.seek(0)
                    text = read_word(file_data)
                    if text.strip():
                        text_from_docs.append(f"--- ข้อมูลจากไฟล์ Word ({file_data.name}) ---\n{text}")
                except Exception:
                    st.warning(f"⚠️ อ่านไฟล์ Word ไม่สำเร็จ ({file_name}) — หากเป็น .doc รุ่นเก่า กรุณาบันทึกเป็น .docx ก่อนครับ")
            elif file_name.endswith((".xlsx", ".xls")):
                icon = "📊"
                try:
                    file_data.seek(0)
                    text_from_docs.append(f"--- ข้อมูลจาก Excel ({file_data.name}) ---\n{read_excel(file_data)}")
                except Exception as e:
                    st.warning(f"⚠️ ข้ามการอ่าน Excel ({file_name}) เนื่องจากไฟล์ซับซ้อนเกินไป: {e}")

            col_text, col_del = st.columns([9, 1])
            col_text.markdown(
                f"<div style='color: #15803d; font-size: 12px; padding-top: 7px; text-shadow: 0px 0px 2px #fff;'>✅ {icon} <b>{source}</b></div>",
                unsafe_allow_html=True,
            )
            if col_del.button("❌ ลบ", key=f"del_btn_{idx}"):
                st.session_state.file_queue.pop(idx)
                st.rerun()

        st.markdown("---")

        if st.button("🤖 ให้ AI แกะข้อมูลจากเอกสารทั้งหมด", type="primary", use_container_width=True):
            if not api_key:
                st.error("⚠️ กรุณาใส่ API Key ที่เมนูซ้ายมือก่อนครับ")
            else:
                try:
                    with st.spinner("AI กำลังวิเคราะห์ข้อมูลจากเอกสารทุกประเภท... 🪄"):
                        model = get_gemini_model(api_key)

                        additional_text = ""
                        if text_from_docs:
                            additional_text = "\n\n🚨 ข้อมูลเพิ่มเติมจากไฟล์ Word/Excel:\n" + "\n\n".join(text_from_docs)

                        prompt = f"""จงอ่านข้อมูลและสรุปเป็น JSON เท่านั้น 🚨 กฎรายชื่อ: หาชื่อที่ใกล้เคียงที่สุดจากโพยนี้ [{", ".join(TEACHER_LIST)}] มาใส่ inspector_1, 2, 3 โครงสร้าง: {{"school_name": "...", "director_name": "...", "sign_position": "...", "patsadu_head": "...", "patsadu_officer": "...", "finance_officer": "...", "school_tax_id": "...", "school_address": "...", "doc_type": "ระบุ 'จัดซื้อ' หรือ 'จัดจ้าง' เท่านั้น", "withholding_tax_suggest": "True/False", "receipt_type": "...", "document_date": "...", "item_title": "...", "shop_name": "...", "seller_name": "...", "vendor_no": "...", "vendor_moo": "...", "vendor_subdistrict": "...", "vendor_district": "...", "vendor_province": "...", "vendor_phone": "...", "vendor_tax_id": "...", "bank_name": "...", "bank_branch": "...", "bank_account": "...", "project_name": "ถ้าพบชื่อโครงการในเอกสารให้ใส่ตามจริง ถ้าไม่พบให้ช่วยแต่งชื่อโครงการที่เหมาะสมจากรายการพัสดุและบริบท เป็นภาษาราชการที่กระชับ ห้ามเว้นว่าง", "activity_name": "ถ้าพบชื่อกิจกรรมในเอกสารให้ใส่ตามจริง ถ้าไม่พบให้ช่วยแต่งชื่อกิจกรรมที่สอดคล้องกับโครงการและรายการพัสดุ ห้ามเว้นว่าง", "department": "...", "purchase_reason": "วิเคราะห์จากรายการวัสดุและชื่อโครงการ แล้วแต่งประโยค 'เหตุผลความจำเป็น' เป็นภาษาราชการที่สละสลวย รัดกุม ความยาว 2-3 บรรทัด (ไม่ต้องมีคำขึ้นต้น/ลงท้าย)", "inspector_1": "...", "inspector_2": "...", "inspector_3": "...", "items": [{{"name": "...", "qty": 1, "unit": "...", "price": 100, "total": 100}}]}}{additional_text}"""

                        response = model.generate_content([prompt] + files_to_send_ai)
                        extracted_data = extract_json(response.text)

                        if extracted_data:
                            # ข้อมูลโรงเรียน: อัปเดตเฉพาะค่าที่ AI อ่านได้จริง ที่เหลือคงค่าเดิมไว้
                            pending = {}
                            for field in SCHOOL_DEFAULTS:
                                val = extracted_data.pop(field, None)
                                if is_meaningful(val):
                                    pending[field] = str(val).strip()
                            if pending:
                                st.session_state.pending_school = pending

                            # ข้อมูลอื่น ๆ (ผู้ขาย, รายการ, วันที่ ฯลฯ) อัปเดตตามปกติ
                            st.session_state.data.update(extracted_data)
                            st.session_state.success_msg = (
                                f"✨ AI วิเคราะห์ข้อมูลสำเร็จ! (ประเภท: การ{extracted_data.get('doc_type', 'จัดซื้อ')}) "
                                f"— ตรวจสอบและแก้ไขข้อมูลได้ในหน้านี้"
                            )
                            st.session_state.goto_nav = NAV_OPTIONS[1]  # ย้ายไปหน้าตรวจสอบข้อมูลอัตโนมัติ
                            st.rerun()
                        else:
                            st.error("❌ AI ตอบกลับมาผิดรูปแบบ ไม่พบข้อมูล JSON")
                except Exception as e:
                    msg = str(e).lower()
                    if "429" in msg or "quota" in msg:
                        st.error("⏳ **ระบบแจ้งเตือน: โควต้า API เต็ม หรือส่งข้อมูลเอกสารขนาดใหญ่เกินไปครับ**")
                    else:
                        st.error(f"❌ เกิดข้อผิดพลาดจาก API: {e}")

# ------------------------------------------
# ขั้นตอน 2: ตรวจสอบ & แก้ไขข้อมูล
# ------------------------------------------
elif nav == NAV_OPTIONS[1]:
    col_left, col_right = st.columns([1, 2], gap="large")

    # ---------- ฝั่งซ้าย: วันที่ & ไทม์ไลน์ ----------
    with col_left:
        st.markdown('<div class="header-zone header-orange"><h3>🗓️ AI จัดไทม์ไลน์ 9 ขั้นตอน</h3></div>', unsafe_allow_html=True)

        ai_receipt_type = str(st.session_state.data.get("receipt_type", "ไม่ระบุ")).strip()
        if ai_receipt_type not in ("ไม่ระบุ", ""):
            st.info(f"📄 **AI พบหัวกระดาษเป็น:** '{ai_receipt_type}'")

        raw_date_text = str(st.session_state.data.get("document_date", "ไม่มี")).strip()
        st.caption(f"🔍 *(AI อ่านข้อความวันที่ได้: '{raw_date_text}')*")

        ai_base_date = parse_thai_date(raw_date_text, datetime.date.today())

        st.markdown("#### 🎯 ยืนยันวันที่เบิกจ่ายเงิน")
        st.caption("*(หาก AI อ่านวันที่ผิด แก้ตรงนี้ ระบบจะคำนวณใหม่)*")
        manual_base_date = st.date_input("📅 วันที่เบิกจ่ายเงิน:", value=ai_base_date, format="DD/MM/YYYY")

        # AI เดาจุดยึดให้ แต่ผู้ใช้เลือกเองได้
        if any(w in ai_receipt_type for w in ["เสร็จรับเงิน", "เงินสด", "กำกับภาษี", "ส่งของ", "ส่งมอบงาน", "หักภาษี"]):
            default_step_index = 2
        elif "เสนอราคา" in ai_receipt_type:
            default_step_index = 0
        else:
            default_step_index = 2

        anchor_options = ["วันที่ใบเสนอราคา (ขั้น 2)", "วันที่ส่งมอบของ (ขั้น 7)", "กำหนดวันเบิกจ่ายเงิน"]
        date_anchor_type = st.selectbox("🔧 จุดยึดการคำนวณวันที่ (AI เลือกให้ ปรับได้)", anchor_options, index=default_step_index)

        st.markdown("#### ⏳ สรุป 9 ขั้นตอนการทำงาน (AI วิเคราะห์ให้ ✨)")
        if date_anchor_type == "กำหนดวันเบิกจ่ายเงิน":
            pay_d_base = manual_base_date
            d_ins = work_day(pay_d_base, 1, False)
            d_dev = work_day(d_ins, 1, False)
            d_po = work_day(d_dev, 2, False)
            d_ann = work_day(d_po, 2, False)
            d_app = work_day(d_ann, 2, False)
            d_ord = work_day(d_app, 2, False)
            d_quo = work_day(d_ord, 2, False)
            d_req = work_day(d_quo, 2, False)
        elif date_anchor_type == "วันที่ส่งมอบของ (ขั้น 7)":
            d_dev = manual_base_date
            d_po = work_day(d_dev, 2, False)
            d_ann = work_day(d_po, 2, False)
            d_app = work_day(d_ann, 2, False)
            d_ord = work_day(d_app, 2, False)
            d_quo = work_day(d_ord, 2, False)
            d_req = work_day(d_quo, 2, False)
            d_ins = work_day(d_dev, 1)
            pay_d_base = work_day(d_ins, 1)
        else:
            d_quo = manual_base_date
            d_req = work_day(d_quo, 2, False)
            d_ord = work_day(d_quo, 2)
            d_app = work_day(d_ord, 2)
            d_ann = work_day(d_app, 2)
            d_po = work_day(d_ann, 2)
            d_dev = work_day(d_po, 7)
            d_ins = work_day(d_dev, 1)
            pay_d_base = work_day(d_ins, 1)

        req_d = st.date_input("1. วันที่รายงานขอซื้อ/ขอจ้าง", d_req, format="DD/MM/YYYY")
        quo_d = st.date_input("2. วันที่ใบเสนอราคา", d_quo, format="DD/MM/YYYY")
        ord_d = st.date_input("3. วันที่คำสั่งแต่งตั้ง", d_ord, format="DD/MM/YYYY")
        app_d = st.date_input("4. วันที่พิจารณาเห็นชอบ", d_app, format="DD/MM/YYYY")
        ann_d = st.date_input("5. วันที่ประกาศผู้ชนะ", d_ann, format="DD/MM/YYYY")
        po_d = st.date_input("6. วันที่ใบสั่งซื้อ/สั่งจ้าง", d_po, format="DD/MM/YYYY")
        dev_d = st.date_input("7. วันที่ส่งมอบงาน/ของ", d_dev, format="DD/MM/YYYY")
        ins_d = st.date_input("8. วันที่ตรวจรับพัสดุ", d_ins, format="DD/MM/YYYY")
        pay_d = st.date_input("9. กำหนดวันเบิกจ่ายเงิน", pay_d_base, format="DD/MM/YYYY")

    # ---------- ฝั่งขวา: ผู้ขาย & โครงการ ----------
    with col_right:
        st.markdown('<div class="header-zone header-orange"><h3>📝 ข้อมูลผู้ขายและโครงการ</h3></div>', unsafe_allow_html=True)

        ai_doc_type = str(st.session_state.data.get("doc_type", "จัดซื้อ")).strip()
        doc_type_index = 0 if "ซื้อ" in ai_doc_type else 1
        doc_type = st.radio("ประเภทการจัดหา:", ["จัดซื้อ", "จัดจ้าง"], index=doc_type_index, horizontal=True)

        if doc_type == "จัดซื้อ":
            w_buy, w_vendor, w_po, w_delivery = "ซื้อ", "ผู้ขาย", "ใบสั่งซื้อ", "ใบส่งของ"
        else:
            w_buy, w_vendor, w_po, w_delivery = "จ้าง", "ผู้รับจ้าง", "ใบสั่งจ้าง", "ใบส่งมอบงาน"

        st.markdown("##### 🏪 ข้อมูลผู้ขาย / ผู้รับจ้าง")
        col_v1, col_v2 = st.columns(2)
        f_shop = col_v1.text_input("ชื่อร้านค้า", st.session_state.data.get("shop_name", ""))
        f_seller = col_v2.text_input("ชื่อบุคคล", st.session_state.data.get("seller_name", ""))

        addr1, addr2, addr3 = st.columns(3)
        f_no = addr1.text_input("เลขที่", st.session_state.data.get("vendor_no", ""))
        f_subdistrict = addr1.text_input("ตำบล", st.session_state.data.get("vendor_subdistrict", ""))
        f_moo = addr2.text_input("หมู่ที่", st.session_state.data.get("vendor_moo", ""))
        f_district = addr2.text_input("อำเภอ", st.session_state.data.get("vendor_district", ""))
        f_province = addr3.text_input("จังหวัด", st.session_state.data.get("vendor_province", ""))
        f_phone = addr3.text_input("เบอร์โทร", st.session_state.data.get("vendor_phone", ""))
        f_tax = st.text_input("เลขผู้เสียภาษี", st.session_state.data.get("vendor_tax_id", ""))

        with st.expander("🏦 ข้อมูลบัญชีธนาคาร (ถ้ามี)", expanded=False):
            cb1, cb2, cb3 = st.columns(3)
            f_bank_name = cb1.text_input("ธนาคาร", no_none(st.session_state.data.get("bank_name", "")))
            f_bank_branch = cb2.text_input("สาขา", no_none(st.session_state.data.get("bank_branch", "")))
            f_bank_account = cb3.text_input("เลขบัญชี", no_none(st.session_state.data.get("bank_account", "")))

        st.markdown("##### 📦 รายการพัสดุ")
        f_item_title = st.text_input("ชื่อรายการขอซื้อ/จ้าง", st.session_state.data.get("item_title", ""))

        default_items = st.session_state.data.get("items", [{"name": "", "qty": 1, "unit": "", "price": 0, "total": 0}])
        items_df = pd.DataFrame(default_items)
        # ทำให้แน่ใจว่ามีคอลัมน์ครบและคำนวณ 'รวมเงิน' ให้ก่อนแสดง (เผื่อ AI ส่ง total มาไม่ตรง)
        for _col, _default in [("name", ""), ("qty", 0), ("unit", ""), ("price", 0), ("total", 0)]:
            if _col not in items_df.columns:
                items_df[_col] = _default
        items_df["qty"] = pd.to_numeric(items_df["qty"], errors="coerce").fillna(0)
        items_df["price"] = pd.to_numeric(items_df["price"], errors="coerce").fillna(0)
        items_df["total"] = items_df["qty"] * items_df["price"]

        edited_df = st.data_editor(
            items_df[["name", "qty", "unit", "price", "total"]],
            column_config={
                "name": st.column_config.TextColumn("รายการ", width="large"),
                "qty": st.column_config.NumberColumn("จำนวน", width="small"),
                "unit": st.column_config.TextColumn("หน่วย", width="small"),
                "price": st.column_config.NumberColumn("ราคา/หน่วย"),
                "total": st.column_config.NumberColumn("รวมเงิน (คำนวณอัตโนมัติ)", disabled=True),
            },
            num_rows="dynamic",
            use_container_width=True,
        )

        # คำนวณ 'รวมเงิน' ใหม่หลังผู้ใช้แก้ไข เพื่อให้ยอดรวม/VAT/หัก ณ ที่จ่าย และเอกสารถูกต้องเสมอ
        if not edited_df.empty:
            edited_df["qty"] = pd.to_numeric(edited_df["qty"], errors="coerce").fillna(0)
            edited_df["price"] = pd.to_numeric(edited_df["price"], errors="coerce").fillna(0)
            edited_df["total"] = edited_df["qty"] * edited_df["price"]
            raw_total = edited_df["total"].sum()
        else:
            raw_total = 0.0
        # บันทึกค่าที่คำนวณแล้วกลับเข้า state เพื่อให้คอลัมน์ 'รวมเงิน' อัปเดตตามในการคลิกถัดไป
        st.session_state.data["items"] = edited_df.to_dict("records")

        col_tax1, col_tax2 = st.columns(2)
        has_vat = col_tax1.checkbox("รวม VAT 7% ในตัว", value=False)
        wht_default = (doc_type == "จัดจ้าง" and raw_total >= WHT_THRESHOLD) or to_bool(st.session_state.data.get("withholding_tax_suggest", False))
        has_wht = col_tax2.checkbox("หักภาษี ณ ที่จ่าย 1%", value=wht_default)

        before_vat = raw_total / (1 + VAT_RATE) if has_vat else raw_total
        vat_amount = raw_total - before_vat
        wht_amount = before_vat * WHT_RATE if has_wht else 0.0
        net_payable = raw_total - wht_amount

        st.info(
            f"**📊 สรุปยอดเงิน:** ก่อนภาษี: {fmt_n(before_vat)} บ. | VAT: {fmt_n(vat_amount)} บ. | "
            f"**หัก 1%: {fmt_n(wht_amount)} บ.** | **สุทธิ: {fmt_n(net_payable)} บาท ({bahttext(net_payable)})**"
        )

        # 🆕 ข้อมูลตามระเบียบพัสดุ (จุด 1 แหล่งเงิน/หมวด/แผนงาน, จุด 4 ราคากลาง, จุด 3 ค่าปรับ, จุด 6 วิธีจัดซื้อจัดจ้าง)
        st.markdown("##### 📋 ข้อมูลตามระเบียบพัสดุ")
        with st.expander("แหล่งเงิน · หมวดรายจ่าย · ราคากลาง · วิธีจัดซื้อจัดจ้าง · ค่าปรับ", expanded=True):
            rc1, rc2 = st.columns(2)
            f_fund = rc1.selectbox("แหล่งเงิน", ["เงินอุดหนุนรายหัว", "เงินโครงการเรียนฟรี 15 ปี", "เงินรายได้สถานศึกษา", "เงินบริจาค", "เงินอุดหนุนอื่น ๆ"])
            f_expense = rc2.selectbox("หมวดรายจ่าย", ["ค่าวัสดุ", "ค่าครุภัณฑ์", "ค่าใช้สอย", "ค่าตอบแทน", "ค่าสาธารณูปโภค"])
            f_plan = rc1.selectbox("แผนงาน/ผลผลิต", ["ผู้จบการศึกษาภาคบังคับ", "ผู้จบการศึกษาก่อนประถมศึกษา", "ผู้จบการศึกษามัธยมศึกษาตอนปลาย", "อื่น ๆ"])
            f_price_ref = rc2.selectbox("ที่มาของราคากลาง", ["สืบราคาจากท้องตลาด", "ราคามาตรฐานพาณิชย์จังหวัด", "บัญชีราคามาตรฐานครุภัณฑ์", "ราคาที่เคยซื้อครั้งหลังสุด"])
            if net_payable > 500000:
                st.warning("⚠️ วงเงินเกิน 500,000 บาท วิธีเฉพาะเจาะจงตามวงเงินอาจไม่ครอบคลุม โปรดตรวจสอบวิธีจัดซื้อจัดจ้างกับเจ้าหน้าที่พัสดุ")
            f_procurement = st.text_area("วิธีจัดซื้อจัดจ้าง + อ้างอิงระเบียบ (ระบบเติมให้ แก้ไขได้)", build_procurement_method(doc_type), height=90)
            f_fine_rate = st.text_input("อัตราค่าปรับกรณีส่งมอบล่าช้า (ระบบเติมตามประเภทงาน แก้ไขได้)", build_fine_rate(doc_type))

        st.markdown("##### 📁 โครงการและรายละเอียด")
        c3, c4 = st.columns(2)
        f_project = c3.text_input("ชื่อโครงการ", st.session_state.data.get("project_name", ""))
        f_activity = c3.text_input("ชื่อกิจกรรม", st.session_state.data.get("activity_name", ""))

        ai_dept = st.session_state.data.get("department", "")
        f_dept = c4.selectbox("กลุ่มงาน", DEPT_LIST, index=DEPT_LIST.index(ai_dept) if ai_dept in DEPT_LIST else 1)

        d_opts = ["7 วัน", "15 วัน", "30 วัน", "พิมพ์ระบุเอง..."]
        d_sel = c4.selectbox("เลือกกำหนดส่งมอบ", d_opts, index=0)
        f_delivery_days = c4.text_input("กำหนดส่งมอบ (แก้ไขได้)", "7 วัน") if d_sel == "พิมพ์ระบุเอง..." else d_sel

        # 🆕 ปุ่มให้ AI ช่วยแต่งชื่อโครงการ/กิจกรรม เมื่อไม่มีข้อมูล
        if st.button("✨ ให้ AI ช่วยแต่งชื่อโครงการ/กิจกรรม", use_container_width=True):
            if not api_key:
                st.warning("⚠️ กรุณาใส่ Gemini API Key ที่เมนูซ้ายมือก่อนครับ")
            else:
                try:
                    with st.spinner("AI กำลังช่วยคิดชื่อโครงการและกิจกรรม... ✍️"):
                        items_now = edited_df.to_dict("records")
                        model = get_gemini_model(api_key)
                        result = compose_project_activity(model, items_now, st.session_state.data.get("purchase_reason", ""))
                        if result:
                            if result.get("project_name"):
                                st.session_state.data["project_name"] = result["project_name"]
                            if result.get("activity_name"):
                                st.session_state.data["activity_name"] = result["activity_name"]
                            st.session_state.success_msg = "✨ AI แต่งชื่อโครงการและกิจกรรมให้แล้ว! (แก้ไขเพิ่มได้ในช่องด้านบน)"
                            st.rerun()
                        else:
                            st.error("❌ AI ตอบกลับมาผิดรูปแบบ ลองใหม่อีกครั้งครับ")
                except Exception as e:
                    msg = str(e).lower()
                    if "429" in msg or "quota" in msg:
                        st.error("⏳ โควต้า API เต็ม กรุณาลองใหม่ภายหลังครับ")
                    else:
                        st.error(f"❌ เกิดข้อผิดพลาด: {e}")

        f_reason = st.text_area("เหตุผลความจำเป็น (AI แต่งให้อัตโนมัติ สามารถแก้ไขได้)", st.session_state.data.get("purchase_reason", ""), height=100)

        st.markdown("##### 👥 รายชื่อกรรมการ")
        t_opts = TEACHER_LIST + ["พิมพ์ระบุเอง..."]

        def get_t_idx(name):
            return TEACHER_LIST.index(name) if name in TEACHER_LIST else 0

        c5, c6, c7 = st.columns(3)

        ai_i1 = st.session_state.data.get("inspector_1", "")
        sel_1 = c5.selectbox("เลือกประธาน", t_opts, index=get_t_idx(ai_i1))
        f_inspector_1 = c5.text_input("ชื่อประธาน (แก้ไขได้)", ai_i1) if sel_1 == "พิมพ์ระบุเอง..." else sel_1

        ai_i2 = st.session_state.data.get("inspector_2", "")
        sel_2 = c6.selectbox("เลือกกรรมการ", t_opts, index=get_t_idx(ai_i2))
        f_inspector_2 = c6.text_input("ชื่อกรรมการ (แก้ไขได้)", ai_i2) if sel_2 == "พิมพ์ระบุเอง..." else sel_2

        ai_i3 = st.session_state.data.get("inspector_3", "")
        sel_3 = c7.selectbox("เลือกกรรมการ/เลขา", t_opts, index=get_t_idx(ai_i3))
        f_inspector_3 = c7.text_input("ชื่อกรรมการ/เลขา (แก้ไขได้)", ai_i3) if sel_3 == "พิมพ์ระบุเอง..." else sel_3

        # 🆕 ตรวจการแบ่งแยกหน้าที่ (จุด 5): กรรมการตรวจรับห้ามซ้ำกับ ผอ./เจ้าหน้าที่พัสดุ และห้ามซ้ำกันเอง
        duty_conflicts = check_duty_conflicts(sys_director, sys_patsadu_head, sys_patsadu,
                                              [f_inspector_1, f_inspector_2, f_inspector_3])
        if duty_conflicts:
            for _c in duty_conflicts:
                st.error("⚠️ " + _c)
            st.warning("กรุณาแก้ไขรายชื่อให้ไม่ซ้ำซ้อนก่อนไปสร้างเอกสาร (จะถูกบล็อกไม่ให้สร้างจนกว่าจะแก้)")

    # 🆕 รวบรวมค่าทั้งหมดของหน้านี้เก็บไว้ใน session_state เพื่อให้หน้า 'สร้างเอกสาร' นำไปใช้ได้
    #     (เพราะแต่ละหน้าถูก render แยกกัน ตัวแปรในหน้านี้จะไม่มีอยู่ตอนอยู่หน้าสร้างเอกสาร)
    _items_list = edited_df.to_dict("records")
    st.session_state.form = {
        "render": {
            "school_name": sys_school, "director_name": sys_director, "sign_position": sys_sign_pos, "patsadu_head": sys_patsadu_head, "patsadu_officer": sys_patsadu, "finance_officer": sys_finance, "school_tax_id": sys_tax, "school_address": sys_address,
            "buy_or_hire": w_buy, "vendor_type": w_vendor, "po_name": w_po, "delivery_name": w_delivery, "total_item_count": str(len(_items_list)),
            "vendor_name": f_shop, "seller_name": f_seller, "vendor_no": f_no, "vendor_moo": f_moo, "vendor_subdistrict": f_subdistrict, "vendor_district": f_district, "vendor_province": f_province, "vendor_phone": f_phone, "vendor_tax_id": f_tax,
            "bank_name": f_bank_name, "bank_branch": f_bank_branch, "bank_account": f_bank_account,
            "item_title": f_item_title,
            "project_name": f_project, "activity_name": f_activity, "department": f_dept, "purchase_reason": f_reason, "delivery_days": f_delivery_days,
            "inspector_1": f_inspector_1, "inspector_2": f_inspector_2, "inspector_3": f_inspector_3,
            "price_before_vat": fmt_n(before_vat), "vat_amount": fmt_n(vat_amount), "budget_amount": fmt_n(raw_total), "budget_amount_text": bahttext(raw_total),
            "withholding_tax_amount": fmt_n(wht_amount) if wht_amount > 0 else "-",
            "withholding_tax_text": bahttext(wht_amount) if wht_amount > 0 else "-",
            "fine_amount": "-",
            "net_payable_amount": fmt_n(net_payable), "net_payable_amount_text": bahttext(net_payable),
            # 🆕 จุด 1, 3, 4, 6
            "fund_source": f_fund, "expense_category": f_expense, "budget_plan": f_plan,
            "price_reference": f_price_ref, "procurement_method": f_procurement, "fine_rate": f_fine_rate,
            "request_date": thai_date(req_d), "quote_date": thai_date(quo_d), "order_date": thai_date(ord_d), "approval_date": thai_date(app_d), "announce_date": thai_date(ann_d), "po_date": thai_date(po_d), "delivery_date": thai_date(dev_d), "inspect_date": thai_date(ins_d), "pay_date": thai_date(pay_d),
        },
        "items_list": _items_list,
        "doc_type": doc_type,
        "shop": f_shop,
        "net_payable": net_payable,
        "duty_conflicts": duty_conflicts,
    }

# ------------------------------------------
# ขั้นตอน 3: สร้างเอกสาร
# ------------------------------------------
else:
    st.markdown('<div class="header-zone header-green"><h3>🖨️ สร้างเอกสารพัสดุครบชุด</h3></div>', unsafe_allow_html=True)
    _form = st.session_state.get("form")
    if not _form:
        st.info("ℹ️ กรุณาไปที่ขั้นตอน '2️⃣ 📝 ตรวจสอบข้อมูล' เพื่อตรวจสอบข้อมูลก่อน แล้วจึงกลับมาสร้างเอกสารครับ")
        st.stop()

    # 🆕 บล็อกการสร้างเอกสารเมื่อกรรมการตรวจรับซ้ำกับ ผอ./พัสดุ หรือซ้ำกันเอง (จุด 5)
    _conflicts = _form.get("duty_conflicts") or []
    if _conflicts:
        for _c in _conflicts:
            st.error("⚠️ " + _c)
        st.warning("พบรายชื่อที่ขัดหลักการแบ่งแยกหน้าที่ตามระเบียบพัสดุ กรุณากลับไปแก้ที่ขั้นตอน '2️⃣ ตรวจสอบข้อมูล' ก่อนสร้างเอกสารครับ")
        st.stop()
    st.markdown(f"พร้อมสร้างเอกสารประเภท **การ{_form['doc_type']}** สำหรับ **{_form['shop'] or 'ผู้ขาย (ยังไม่ระบุ)'}** — ยอดสุทธิ **{fmt_n(_form['net_payable'])} บาท**")
    st.caption("หากต้องการแก้ไข กลับไปที่ขั้นตอน '2️⃣ 📝 ตรวจสอบข้อมูล' ได้")

    if st.button("🖨️ สร้างเอกสารพัสดุครบชุด (12 หน้า)", type="primary", use_container_width=True):
        if not os.path.exists(TEMPLATE_PATH):
            st.error(f"❌ ไม่พบไฟล์เทมเพลต '{TEMPLATE_PATH}' กรุณาวางไฟล์เทมเพลตไว้ในโฟลเดอร์เดียวกับโปรแกรมครับ")
        else:
            try:
                items_list = _form["items_list"]
                doc = DocxTemplate(TEMPLATE_PATH)

                # ใช้ค่าโรงเรียนล่าสุดจากแถบซ้าย (เผื่อมีการแก้ไขระหว่างทาง) ทับลงใน context
                render_ctx = dict(_form["render"])
                render_ctx.update({
                    "school_name": sys_school, "director_name": sys_director, "sign_position": sys_sign_pos,
                    "patsadu_head": sys_patsadu_head, "patsadu_officer": sys_patsadu, "finance_officer": sys_finance,
                    "school_tax_id": sys_tax, "school_address": sys_address,
                })
                doc.render(render_ctx)

                # เติมรายการพัสดุลงในตารางทุกตารางที่เป็นตารางรายการ (หัวตารางคอลัมน์ที่ 2 = 'รายการ', คอลัมน์ >= 6)
                # ใช้วิธีนี้แทนแท็ก {%tr%} ของ docxtpl เพื่อความเสถียร (กันปัญหา jinja จับคู่ for/endfor ไม่ได้)
                items_list = _form["items_list"]
                tables_filled = 0
                for table in doc.docx.tables:
                    try:
                        if len(table.rows) > 0 and len(table.columns) >= 6 and "รายการ" in table.cell(0, 1).text:
                            fs = 14 if len(items_list) <= 8 else 12
                            for i, item in enumerate(items_list, 1):
                                row = table.add_row()
                                values = [
                                    str(i), str(item.get("name", "")), fmt_n(item.get("qty", "")),
                                    str(item.get("unit", "")), fmt_n(item.get("price", 0)), fmt_n(item.get("total", 0)),
                                ]
                                aligns = [1, 0, 1, 1, 2, 2]  # 0=ซ้าย 1=กลาง 2=ขวา
                                for cell_idx, val in enumerate(values):
                                    cell = row.cells[cell_idx]
                                    cell.text = val
                                    for p in cell.paragraphs:
                                        p.alignment = aligns[cell_idx]
                                        p.paragraph_format.space_before = Pt(0)
                                        p.paragraph_format.space_after = Pt(0)
                                        p.paragraph_format.line_spacing = 1.0
                                        for r in p.runs:
                                            set_run_font(r, "TH Sarabun New")
                                            r.font.size = Pt(fs)
                            tables_filled += 1
                    except Exception as table_err:
                        st.warning(f"⚠️ พบปัญหาขณะแทรกรายการลงตาราง: {table_err}")
                if tables_filled == 0:
                    st.warning("⚠️ หาตารางรายการพัสดุในเทมเพลตไม่พบ จึงไม่ได้แทรกรายการสินค้า (ตรวจสอบหัวตารางต้องมีคำว่า 'รายการ')")

                # บังคับฟอนต์ทั้งเอกสารให้เป็น TH Sarabun New (รวม w:cs สำหรับภาษาไทย)
                apply_font_all(doc.docx, "TH Sarabun New")

                safe_shop = sanitize_filename(_form["shop"]) if str(_form["shop"]).strip() else "ไม่ระบุร้าน"
                out_file = f"เอกสารพัสดุ_{safe_shop}.docx"

                # บันทึกลงหน่วยความจำ (ไม่เขียนลงดิสก์เซิร์ฟเวอร์) — กันไฟล์ชนกันเมื่อมีหลายคนใช้พร้อมกัน
                # และทำให้ปัญหา PermissionError ตอนเซฟหายไปเลย
                buffer = io.BytesIO()
                doc.save(buffer)
                st.session_state.doc_bytes = buffer.getvalue()
                st.session_state.doc_filename = out_file
                st.success(f"✅ สร้างเอกสารประเภท 'การ{_form['doc_type']}' สำเร็จ! กดปุ่มด้านล่างเพื่อดาวน์โหลด")
            except PermissionError:
                st.error("❌ อ่านไฟล์เทมเพลตไม่ได้ เพราะไฟล์ 'templat patsadu.docx' กำลังเปิดค้างอยู่ใน Word กรุณาปิดไฟล์เทมเพลตก่อน แล้วลองสร้างใหม่อีกครั้งครับ")
            except Exception as e:
                st.error(f"❌ เกิดข้อผิดพลาด: {e}")

    # ปุ่มดาวน์โหลดอยู่นอกบล็อกสร้างเอกสาร จึงไม่หายเมื่อหน้าจอรีรัน
    if st.session_state.get("doc_bytes"):
        st.download_button(
            "📥 ดาวน์โหลดไฟล์ Word",
            st.session_state.doc_bytes,
            file_name=st.session_state.doc_filename,
            use_container_width=True,
        )
        st.markdown("---")
        st.caption("สร้างและดาวน์โหลดบิลนี้เรียบร้อยแล้ว เริ่มทำบิลใบใหม่ได้เลย (ข้อมูลโรงเรียนจะยังคงอยู่)")
        if st.button("🆕 เริ่มบิลใหม่ (ล้างข้อมูลบิลปัจจุบัน)", use_container_width=True):
            # ลบเฉพาะข้อมูลของบิลปัจจุบัน แล้วปล่อยให้ระบบสร้างค่าเริ่มต้นใหม่ (ข้อมูลโรงเรียนไม่ถูกแตะ)
            for _k in ["file_queue", "doc_bytes", "doc_filename", "form", "data"]:
                st.session_state.pop(_k, None)
            st.session_state.cam_key = st.session_state.get("cam_key", 0) + 1
            st.session_state.uploader_key = st.session_state.get("uploader_key", 0) + 1
            st.session_state.camera_on = False
            st.session_state.goto_nav = NAV_OPTIONS[0]  # กลับไปหน้านำเข้าเอกสาร
            st.rerun()
