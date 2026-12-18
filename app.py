import csv
import io
import json
import os
import re
from datetime import date
import streamlit as st
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import matplotlib.font_manager as fm
from pypdf import PdfReader
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from indic_transliteration import sanscript
from indic_transliteration.sanscript import transliterate


def hinglish_to_hindi(text: str) -> str:
    if not text:
        return ""
    return transliterate(text, sanscript.ITRANS, sanscript.DEVANAGARI)


# ------------------ PAGE CONFIG ------------------
st.set_page_config(
    page_title="Uttarakhand Sale Deed Drafting System",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ------------------ PREMIUM CSS ------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Noto+Sans+Devanagari:wght@400;500;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', 'Noto Sans Devanagari', sans-serif;
}

#MainMenu, footer, .stAppDeployButton { display: none !important; }
header { background: transparent !important; }

.block-container {
    padding-top: 1.5rem;
    padding-bottom: 3rem;
    max-width: 1280px;
}

.app-header {
    background: linear-gradient(135deg, #0B1D35 0%, #1B365D 65%, #234876 100%);
    padding: 1.6rem 2rem;
    border-radius: 14px;
    color: white;
    margin-bottom: 1.5rem;
    box-shadow: 0 10px 24px rgba(11, 29, 53, 0.16);
    border-left: 6px solid #D4AF37;
}
.app-header h1 {
    margin: 0;
    font-size: 1.75rem;
    font-weight: 700;
    color: #FFFFFF;
}
.app-header p {
    margin: 0.35rem 0 0 0;
    font-size: 0.95rem;
    color: #CBD5E1;
}

div[data-testid="stExpander"] {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
    margin-bottom: 0.85rem;
}

div[data-testid="stMetric"] {
    background-color: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-top: 3px solid #1B365D;
    padding: 0.85rem 1rem;
    border-radius: 10px;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.03);
}
div[data-testid="stMetric"] label {
    font-size: 0.82rem;
    color: #475569;
    font-weight: 600;
}
div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
    font-size: 1.3rem;
    color: #0F2744;
    font-weight: 700;
}

div[data-testid="stTextInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stDateInput"] input,
div[data-testid="stTextArea"] textarea,
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {
    border-radius: 8px;
    border-color: #CBD5E1;
    background-color: #FFFFFF;
}

section[data-testid="stSidebar"] {
    background-color: #F8FAFC;
    border-right: 1px solid #E2E8F0;
}

button[data-baseweb="tab"] {
    font-size: 0.92rem;
    font-weight: 500;
    padding: 0.6rem 1rem;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: #1B365D !important;
    border-bottom: 3px solid #1B365D !important;
    font-weight: 700;
}

div.stButton > button, div.stDownloadButton > button {
    background: linear-gradient(135deg, #1B365D 0%, #274C82 100%);
    color: #FFFFFF !important;
    border: none;
    border-radius: 8px;
    padding: 0.6rem 1.2rem;
    font-weight: 600;
    transition: all 0.2s ease;
}
div.stButton > button:hover, div.stDownloadButton > button:hover {
    background: linear-gradient(135deg, #0F2544 0%, #1B365D 100%);
    transform: translateY(-1px);
    box-shadow: 0 6px 14px rgba(27, 54, 93, 0.22);
}

.paper-preview {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-top: 5px solid #1B365D;
    border-radius: 10px;
    padding: 1.8rem 2rem;
    font-family: 'Noto Sans Devanagari', serif;
    line-height: 1.85;
    color: #1E293B;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.06);
}
.paper-preview h3 {
    text-align: center;
    color: #0F2744;
    margin-top: 0;
    border-bottom: 1px solid #E2E8F0;
    padding-bottom: 0.5rem;
}
.section-badge {
    display: inline-block;
    background-color: #E2E8F0;
    color: #0F2744;
    font-size: 0.78rem;
    font-weight: 700;
    padding: 0.2rem 0.65rem;
    border-radius: 999px;
    margin-bottom: 0.5rem;
}
</style>

<div class="app-header">
    <h1>⚖️ Uttarakhand Sale Deed Drafting System</h1>
    <p>विक्रय पत्र एवं बैनामा निर्माण प्रणाली &nbsp;•&nbsp; Sub-Registrar, Dehradun Standard Format</p>
</div>
""", unsafe_allow_html=True)

FONT_NAME = "Noto Sans Devanagari"
KRUTI_FONT = "Kruti Dev 010"


# ------------------ FONT & LINGUISTIC HELPERS ------------------
def configure_devanagari_font():
    candidates = [
        "/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansDevanagari-Regular.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            fm.fontManager.addfont(path)
            prop = fm.FontProperties(fname=path)
            plt.rcParams["font.family"] = prop.get_name()
            plt.rcParams["font.sans-serif"] = [prop.get_name()]
            break
    plt.rcParams["axes.unicode_minus"] = False


configure_devanagari_font()


_HINDI_ONES = {
    0: "शून्य", 1: "एक", 2: "दो", 3: "तीन", 4: "चार", 5: "पाँच",
    6: "छह", 7: "सात", 8: "आठ", 9: "नौ", 10: "दस",
    11: "ग्यारह", 12: "बारह", 13: "तेरह", 14: "चौदह", 15: "पंद्रह",
    16: "सोलह", 17: "सत्रह", 18: "अठारह", 19: "उन्नीस", 20: "बीस",
    21: "इक्कीस", 22: "बाईस", 23: "तेईस", 24: "चौबीस", 25: "पच्चीस",
    26: "छब्बीस", 27: "सत्ताईस", 28: "अट्ठाईस", 29: "उनतीस", 30: "तीस",
    31: "इकतीस", 32: "बत्तीस", 33: "तैंतीस", 34: "चौंतीस", 35: "पैंतीस",
    36: "छत्तीस", 37: "सैंतीस", 38: "अड़तीस", 39: "उनतालीस", 40: "चालीस",
    41: "इकतालीस", 42: "बयालीस", 43: "तैंतालीस", 44: "चवालीस", 45: "पैंतालीस",
    46: "छियालीस", 47: "सैंतालीस", 48: "अड़तालीस", 49: "उनचास", 50: "पचास",
    51: "इक्यावन", 52: "बावन", 53: "तिरपन", 54: "चौवन", 55: "पचपन",
    56: "छप्पन", 57: "सत्तावन", 58: "अट्ठावन", 59: "उनसठ", 60: "साठ",
    61: "इकसठ", 62: "बासठ", 63: "त्रेसठ", 64: "चौंसठ", 65: "पैंसठ",
    66: "छियासठ", 67: "सड़सठ", 68: "अड़सठ", 69: "उनहत्तर", 70: "सत्तर",
    71: "इकहत्तर", 72: "बहत्तर", 73: "तिहत्तर", 74: "चौहत्तर", 75: "पचहत्तर",
    76: "छिहत्तर", 77: "सतहत्तर", 78: "अठहत्तर", 79: "उनासी", 80: "अस्सी",
    81: "इक्यासी", 82: "बयासी", 83: "तिरासी", 84: "चौरासी", 85: "पचासी",
    86: "छियासी", 87: "सतासी", 88: "अट्ठासी", 89: "नवासी", 90: "नब्बे",
    91: "इक्यानवे", 92: "बानवे", 93: "तिरानवे", 94: "चौरानवे", 95: "पचानवे",
    96: "छियानवे", 97: "सत्तानवे", 98: "अट्ठानवे", 99: "निन्यानवे",
}


def _two_digit_hindi(n):
    return _HINDI_ONES.get(int(n), str(n))


def number_to_hindi_words(amount):
    num = int(round(float(amount)))
    if num <= 0:
        return "शून्य रुपये मात्र"
    parts = []
    crore = num // 10000000
    num %= 10000000
    lakh = num // 100000
    num %= 100000
    thousand = num // 1000
    num %= 1000
    hundred = num // 100
    rem = num % 100

    if crore:
        parts.append(f"{_two_digit_hindi(crore)} करोड़")
    if lakh:
        parts.append(f"{_two_digit_hindi(lakh)} लाख")
    if thousand:
        parts.append(f"{_two_digit_hindi(thousand)} हजार")
    if hundred:
        parts.append(f"{_two_digit_hindi(hundred)} सौ")
    if rem:
        parts.append(_two_digit_hindi(rem))

    return "रुपये " + " ".join(parts) + " मात्र"


def unicode_to_krutidev(text: str) -> str:
    """Unicode Devanagari to Kruti Dev 010 converter."""
    if not text:
        return ""
    replacements = [
        ("क्ष", "{k"), ("त्र", "=k"), ("ज्ञ", "K"), ("श्र", "J"),
        ("रू", ":"), ("र", "j"),
        ("ा", "k"), ("ि", "f"), ("ी", "h"), ("ु", "q"), ("ू", "w"),
        ("े", "s"), ("ै", "S"), ("ो", "ks"), ("ौ", "kS"), ("ं", "a"),
        ("ः", "%"), ("ँ", "¡"), ("्", "~"), ("़", "+"), ("।", "A"),
        ("क", "d"), ("ख", "[k"), ("ग", "x"), ("घ", "?k"), ("ङ", "³"),
        ("च", "p"), ("छ", "N"), ("ज", "t"), ("झ", ">"), ("ञ", "¥"),
        ("ट", "V"), ("ठ", "B"), ("ड", "M"), ("ढ", "<"), ("ण", ".k"),
        ("त", "r"), ("थ", "Fk"), ("द", "n"), ("ध", "/k"), ("न", "u"),
        ("प", "i"), ("फ", "Q"), ("ब", "c"), ("भ", "Hk"), ("म", "e"),
        ("य", ";"), ("ल", "y"), ("व", "o"), ("श", "'k"), ("ष", "\"k"),
        ("स", "l"), ("ह", "g"),
        ("अ", "v"), ("आ", "vk"), ("इ", "b"), ("ई", "bZ"), ("उ", "m"), ("ऊ", "Å"),
        ("ए", ",s"), ("ऐ", ",S"), ("ओ", "vks"), ("औ", "vkS"),
        ("०", "0"), ("१", "1"), ("२", "2"), ("३", "3"), ("४", "4"),
        ("५", "5"), ("६", "6"), ("७", "7"), ("८", "8"), ("९", "9"),
    ]
    out = re.sub(r"([क-हक्षत्रज्ञश्र])ि", r"f\1", text)
    for k, v in replacements:
        out = out.replace(k, v)
    return out


def set_run_font(run, size=11, bold=False, font_name=FONT_NAME):
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)
    run.font.size = Pt(size)
    run.bold = bold


def add_smart_runs(paragraph, text, size=11, bold=False, use_krutidev=False):
    """
    If use_krutidev=True, splits Hindi (Devanagari) and English/numbers so that
    PAN, Aadhaar, IFSC, UTR, and e-Stamp codes stay in clean English font while
    Hindi segments render cleanly in Kruti Dev 010.
    """
    if not text:
        return
    if not use_krutidev:
        r = paragraph.add_run(text)
        set_run_font(r, size=size, bold=bold, font_name=FONT_NAME)
        return

    # Split into runs of Devanagari vs non-Devanagari (keeping punctuation/spaces attached nicely)
    tokens = re.split(r"([\u0900-\u097F]+)", text)
    for tok in tokens:
        if not tok:
            continue
        if re.search(r"[\u0900-\u097F]", tok):
            r = paragraph.add_run(unicode_to_krutidev(tok))
            set_run_font(r, size=size + 2, bold=bold, font_name=KRUTI_FONT)
        else:
            r = paragraph.add_run(tok)
            set_run_font(r, size=size, bold=bold, font_name="Calibri")


def add_para(doc, text="", size=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=6, use_krutidev=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    if text:
        add_smart_runs(p, text, size=size, bold=bold, use_krutidev=use_krutidev)
    return p


def set_page_border(section):
    """Adds a clean Sub-Registrar style page border matching KAIRA SALE DEED.pdf."""
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        '  <w:top w:val="single" w:sz="6" w:space="18" w:color="000000"/>'
        '  <w:left w:val="single" w:sz="6" w:space="18" w:color="000000"/>'
        '  <w:bottom w:val="single" w:sz="6" w:space="18" w:color="000000"/>'
        '  <w:right w:val="single" w:sz="6" w:space="18" w:color="000000"/>'
        '</w:pgBorders>'
    )
    sectPr.append(pgBorders)


@st.cache_data
def extract_pdf_pages(pdf_path):
    reader = PdfReader(pdf_path)
    return [page.extract_text() or "" for page in reader.pages]


def get_property_type_clause(prop_type: str, area_sqm: float, mauza: str) -> str:
    if "कृषि" in prop_type or "Agricultural" in prop_type:
        return (
            f"यह कि, विक्रीत कृषि भूमि मौजा {mauza} में स्थित है तथा उत्तराखण्ड भू-अधिनियम 2003 की धारा 154(4) एवं "
            f"सम्बन्धित राजस्व नियमों के प्रावधानों के अनुरूप है; क्रेता के पास कुल धारित कृषि भूमि निर्धारित सीमा के भीतर है।"
        )
    if "व्यावसायिक" in prop_type or "Commercial" in prop_type:
        return (
            f"यह कि, विक्रीत सम्पत्ति व्यावसायिक उपयोग/प्रयोजनार्थ अन्तरित की जा रही है तथा इस पर लागू नगर निगम/विकास प्राधिकरण "
            f"एवं वाणिज्यिक कर/शुल्क के नियमों का पालन क्रेता द्वारा किया जाएगा।"
        )
    if "Flat" in prop_type or "Apartment" in prop_type:
        return (
            f"यह कि, विक्रीत यूनिट/फ्लैट के साथ आनुपातिक अविभाजित भू-भाग (Undivided Share of Land) तथा सामान्य सुविधाओं "
            f"(Common Areas & Easements) का अधिकार भी क्रेता को अन्तरित किया गया है।"
        )
    return (
        f"यह कि, विक्रीत भूमि आवासीय प्रयोजनार्थ अन्तरित की जा रही है तथा क्रेता को इस पर आवासीय भवन निर्माण व उपभोग "
        f"का पूर्ण वैधानिक अधिकार प्राप्त होगा।"
    )


def generate_site_map(length_ft, width_ft, north, south, east, west, buyer_label, seller_label):
    fig, ax = plt.subplots(figsize=(7, 4.5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.5)
    ax.axis("off")

    rect = patches.Rectangle((2.2, 2.0), 5.6, 2.4, linewidth=2.2, edgecolor="#0F2744", facecolor="#F8FAFC")
    ax.add_patch(rect)

    ax.text(5.0, 3.2, "विक्रीत\nभूमि", ha="center", va="center", fontsize=14, fontweight="bold", color="#0F2744")
    ax.text(5.0, 4.15, f"{length_ft} फुट", ha="center", va="center", fontsize=10)
    ax.text(5.0, 2.25, f"{length_ft} फुट", ha="center", va="center", fontsize=10)
    ax.text(2.45, 3.2, f"{width_ft} फुट", ha="center", va="center", fontsize=10, rotation=90)
    ax.text(7.55, 3.2, f"{width_ft} फुट", ha="center", va="center", fontsize=10, rotation=90)

    ax.text(5.0, 5.1, north or "उत्तर सीमा", ha="center", va="center", fontsize=10)
    ax.text(5.0, 1.35, south or "दक्षिण सीमा", ha="center", va="center", fontsize=10)
    ax.text(8.4, 3.2, east or "पूर्व सीमा", ha="center", va="center", fontsize=10, rotation=90)
    ax.text(1.55, 3.2, west or "पश्चिम सीमा", ha="center", va="center", fontsize=10, rotation=90)

    ax.annotate("N", xy=(0.75, 4.7), xytext=(0.75, 3.8),
                arrowprops=dict(arrowstyle="->", lw=1.8, color="#0F2744"),
                ha="center", va="bottom", fontsize=11, fontweight="bold", color="#0F2744")
    ax.text(0.75, 3.55, "Not to Scale", ha="center", va="top", fontsize=7.5)

    ax.text(5.0, 0.7, f"{seller_label} द्वारा {buyer_label} को विक्रय की जा रही है।", ha="center", fontsize=9)
    ax.text(5.0, 0.3, f"मानचित्र में दर्शित माप: {length_ft} फुट × {width_ft} फुट", ha="center", fontsize=8.5)

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf


def build_deed_text_and_docx(data, use_krutidev=False):
    n_s = len(data["sellers"])
    n_b = len(data["buyers"])
    seller_term = "विक्रेता" if n_s == 1 else "विक्रेतागण"
    buyer_term = "क्रेता" if n_b == 1 else "क्रेतागण"
    consideration_words = number_to_hindi_words(data["consideration"])
    market_words = number_to_hindi_words(data["market_val"])
    prop_clause = get_property_type_clause(data["prop_type"], data["area_sqm"], data["mauza"])

    sellers_str = ", ".join(
        f"({i+1}) {s['name']} पुत्र/पत्नी {s['rel']}, निवासी {s['addr']} PAN: {s['pan']}"
        for i, s in enumerate(data["sellers"])
    )
    buyers_str = ", ".join(
        f"({i+1}) {b['name']} पुत्र/पत्नी {b['rel']}, निवासी {b['addr']} Aadhaar: {b['aadhaar']}, PAN: {b['pan']}"
        + (f", Army No: {b['army']}" if b.get("army") else "")
        for i, b in enumerate(data["buyers"])
    )

    doc = Document()
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)
        set_page_border(section)

    # --- PAGE 1: SUMMARY TABLE (विक्रय पत्र हेतु वांछित विवरण) ---
    add_para(doc, "विक्रय पत्र हेतु वांछित विवरण", size=15, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10, use_krutidev=use_krutidev)

    summary_rows = [
        ("1. मालियत विक्रय पत्र", f"रु. {data['consideration']:,.0f}/- ({consideration_words})"),
        ("2. बाजारी मूल्य जिस पर स्टाम्प दिया गया है", f"रु. {data['market_val']:,.0f}/- ({market_words})"),
        ("3. स्टाम्प शुल्क एवं सहमति शुल्क", f"रु. {data['stamp_duty']:,.0f}/- ({data['stamp_rate']:.2f}%)"
            + (f" (छूट उपरान्त: रु. {data['stamp_after_rebate']:,.0f}/-)" if data['rebate_pct'] > 0 else "")),
        ("4. पंजीकरण शुल्क (अनुमानित)", f"रु. {data['reg_fee']:,.0f}/- ({data['reg_rate']:.2f}%)"),
        ("5. आवास विकास शुल्क", data["awas_vikas"]),
        ("6. सर्किल रेट", f"रु. {data['circle_rate_sqm']:,.0f}/- प्रति वर्गमीटर की दर से ({data['area_sqm']} वर्गमीटर) = रु. {data['market_val']:,.0f}/- ({data['circle_ref']})"),
        ("7. मुख्य क्षेत्र / मौजा", data["mauza"]),
        ("8. सम्पत्ति", f"भूमि खसरा नं. {data['khasra']}, खाता संख्या {data['khata']} ({data['fasli']}), रकबा {data['area_sqm']} वर्गमीटर स्थित मौजा {data['mauza']}, परगना {data['pargana']}, तहसील {data['tehsil']}, जिला {data['district']}"),
        ("9. सम्पत्ति का प्रकार", data["prop_type"]),
        ("10. मुख्य मार्ग से दूरी", data["road_dist"]),
        (f"11. {seller_term} का नाम व पता", sellers_str),
        (f"12. {buyer_term} का नाम व पता", buyers_str),
        ("13. ई-स्टाम्प संख्या", data["estamp_no"]),
    ]

    t = doc.add_table(rows=len(summary_rows), cols=2)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (k, v) in enumerate(summary_rows):
        c0, c1 = t.rows[idx].cells
        c0.width = Inches(2.5)
        c1.width = Inches(4.0)
        add_smart_runs(c0.paragraphs[0], k, size=10, bold=True, use_krutidev=use_krutidev)
        add_smart_runs(c1.paragraphs[0], v, size=10, bold=False, use_krutidev=use_krutidev)

    doc.add_page_break()

    # --- PAGE 2+: DEED BODY ---
    p1 = f"यह विक्रय-विलेख आज दिनांक {data['exec_date']} को स्थान {data['exec_place']} ({data['sub_registrar']}) में निम्नलिखित पक्षकारों के मध्य निष्पादित किया जाता है:—"
    p2 = f"{sellers_str}\n(जिनको कि इस विक्रय-विलेख में \"{seller_term}\" के रूप में आगे सम्बोधित किया गया है)"
    p3 = f"{buyers_str}\n(जिनको कि इस विक्रय-विलेख में \"{buyer_term}\" के रूप में आगे सम्बोधित किया गया है)"
    p4 = (
        f"और जो कि {seller_term} अपनी उपरोक्त वर्णित भूमि का भाग, खसरा नं. {data['khasra']}, कुल रकबा {data['area_sqft']} वर्गफुट अर्थात् {data['area_sqm']} वर्गमीटर (लगभग {data['area_sqyd']} वर्गगज), "
        f"जिसका पूर्ण व स्पष्ट विवरण इस विलेख के अन्त में वर्णित अनुसूची व मानचित्र में दिया गया है, के एकमात्र स्वामी, काबिज व अध्यासी हैं। "
        f"विक्रीत भूमि हर प्रकार के भार, बन्धन, न्यायालय, बैंक, सहकारी समिति अथवा अन्य किसी वित्तीय संस्था के बन्धक, ऋण, प्रतिभूति आदि से मुक्त स्वच्छ अन्तरण योग्य स्वामित्व की भूमि है।"
    )
    p5 = (
        f"अतः उपरोक्त {seller_term} ने कुल वास्तविक विक्रय प्रतिफल रु. {data['consideration']:,.0f}/- ({consideration_words}) की एवज में विक्रीत भूमि {buyer_term} को पूर्ण रूप से समस्त स्वामित्व अधिकारों एवं सुखाधिकारों सहित विक्रीत एवं अन्तरित कर दी है, "
        f"जिसका पूर्ण भुगतान निम्नानुसार प्राप्त/देय किया गया है:—"
    )

    add_para(doc, "विक्रय-विलेख", size=17, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, use_krutidev=use_krutidev)
    add_para(doc, p1, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, p2, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, f"---------------- प्रथम पक्ष / {seller_term}", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, use_krutidev=use_krutidev)
    add_para(doc, "एवं", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, use_krutidev=use_krutidev)
    add_para(doc, p3, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, f"---------------- द्वितीय पक्ष / {buyer_term}", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, use_krutidev=use_krutidev)

    add_para(doc, "स्वामित्व श्रृंखला (Chain of Title):", size=11, bold=True, space_after=2, use_krutidev=use_krutidev)
    add_para(doc, data["chain_of_title"], size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, p4, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, p5, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, data["payment_breakdown"], size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)
    add_para(doc, prop_clause, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=5, use_krutidev=use_krutidev)

    clauses = [
        f"1. यह कि, {seller_term} ने {buyer_term} को स्थल पर ले जाकर, विक्रीत भूमि से अपना अध्यासन हटाकर, रिक्त एवं वास्तविक अध्यासन {buyer_term} को सौंप दिया है।",
        f"2. यह कि, {buyer_term} को यह अधिकार होगा कि वह अपनी स्वेच्छानुसार विक्रीत भूमि का उपयोग, उपभोग, निर्माण, परिवर्तन-परिवर्धन व विक्रय आदि करे।",
        f"3. यह कि, यदि {seller_term} के किसी स्वामित्व दोष के कारण {buyer_term} को कोई क्षति होती है, तो {buyer_term} को उसकी पूर्ति {seller_term} की अन्य चल-अचल सम्पत्ति से करने का अधिकार होगा।",
        f"4. यह कि, आज की तिथि से पूर्व का सभी कर व भार {seller_term} का तथा आज की तिथि के पश्चात् {buyer_term} का होगा। स्टाम्प व पंजीकरण व्यय {buyer_term} द्वारा वहन किए गए हैं।",
        f"5. यह कि, {seller_term} नामांतरण / दाखिल-खारिज की कार्यवाही में पूर्ण सहयोग प्रदान करेंगे।",
        f"6. यह कि, इस विलेख में प्रयुक्त '{seller_term}' व '{buyer_term}' शब्दों में उनके विधिक प्रतिनिधि, उत्तराधिकारी एवं समनुदेशिती भी सम्मिलित होंगे।",
    ]
    for cl in clauses:
        add_para(doc, cl, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=4, use_krutidev=use_krutidev)

    add_para(doc, "वांछित विवरण एवं वैधानिक घोषणाएँ (उत्तराखण्ड पंजीकरण नियमानुसार)", size=12, bold=True, space_after=6, use_krutidev=use_krutidev)
    declarations = [
        "1. यह कि, इस अन्तरण के लिए पक्षकारों के मध्य कोई पंजीकृत संविदा सम्पादित नहीं हुई है।",
        f"2. यह कि, विक्रीत भूमि {data['road_dist']} स्थित है।",
        "3. यह कि, विक्रीत भूमि औद्योगिक क्षेत्र / सीलिंग के अन्तर्गत नहीं आती है।",
        f"4. यह कि, {buyer_term} के नाम क्रय की जा रही भूमि को मिलाकर उत्तराखण्ड राज्य में 250 वर्गमीटर से अधिक भूमि नहीं है (उत्तराखण्ड भू-अधिनियम 2003 की धारा 154(4) के अन्तर्गत)।",
        f"5. यह कि, सर्किल रेट रु. {data['circle_rate_sqm']:,.0f}/- प्रति वर्गमीटर से मूल्यांकन रु. {data['market_val']:,.0f}/- ({market_words}) बनता है, जबकि सौदा रु. {data['consideration']:,.0f}/- ({consideration_words}) में तय हुआ है।",
        f"6. यह कि, विक्रीत भूमि में निर्माण/पेड़ स्थिति: {data['tree_const']}।",
        "7. यह कि, विक्रीत भूमि की बाबत पूर्व में कोई विक्रय अनुबन्ध अथवा बन्धक पत्र किसी अन्य पक्ष के हित में निष्पादित नहीं किया गया है।",
        f"8. यह कि, विक्रीत भूमि की नगर क्षेत्र स्थिति: {data['area_jurisdiction']}।",
        "9. यह कि, विक्रीत भूमि किसी धार्मिक संस्था अथवा ट्रस्ट की नहीं है और न ही किसी न्यायालय में वाद लम्बित है।",
        "10. यह कि, विक्रीत भूमि टी.एच.डी.सी. परियोजना से सम्बन्धित नहीं है।",
        f"11. यह कि, विक्रीत भूमि का अक्षांश एवं देशान्तर (Latitude & Longitude): {data['lat_lon']}।",
        f"12. यह कि, {buyer_term} व {seller_term} विदेशी नागरिक नहीं हैं एवं भारतीय नागरिक हैं।",
        f"13. यह कि, {buyer_term} एवं {seller_term} ने एक-दूसरे की शिनाख्त कर अपनी-अपनी फोटो स्वयं सत्यापित की हैं।",
        f"14. यह कि, अनुसूचित जाति/जनजाति स्थिति: {data['sc_st_status']}।",
        "15. यह कि, विक्रीत भूमि RERA Act, 2016 के अन्तर्गत Real Estate Project Land नहीं है।",
        "16. यह कि, विक्रीत भूमि किसी बैंक या वित्तीय संस्था में बन्धक नहीं है।",
        "17. यह कि, विक्रीत भूमि मय सर्वाधिकार व सुखाधिकार सहित विक्रय की जा रही है।",
    ]
    for d in declarations:
        add_para(doc, d, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=3, use_krutidev=use_krutidev)

    schedule_text = (
        f"भूमि खाता सं. {data['khata']} ({data['fasli']}) के खसरा नं. {data['khasra']}, रकबा {data['area_sqft']} वर्गफुट अर्थात् {data['area_sqm']} वर्गमीटर ({data['area_sqyd']} वर्गगज), "
        f"स्थित मौजा {data['mauza']}, परगना {data['pargana']}, तहसील {data['tehsil']}, जिला {data['district']}, उत्तराखण्ड, "
        f"जिसकी नाप ({data['length_ft']} फुट × {data['width_ft']} फुट) व चौहद्दी निम्न प्रकार हैं:—\n"
        f"पूर्व: {data['east']}   |   पश्चिम: {data['west']}\n"
        f"उत्तर: {data['north']}   |   दक्षिण: {data['south']}"
    )
    add_para(doc, "विवरण सूची सम्पत्ति", size=12, bold=True, space_after=4, use_krutidev=use_krutidev)
    add_para(doc, schedule_text, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, use_krutidev=use_krutidev)

    doc.add_page_break()
    add_para(doc, "रजिस्ट्रेशन अधिनियम 1908 की धारा 32-ए के अनुपालन हेतु फिंगर प्रिन्ट्स", size=12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6, use_krutidev=use_krutidev)
    fingers = ["अंगुष्ठ", "तर्जनी", "मध्यमा", "अनामिका", "कनिष्ठिका"]

    def add_finger_block(role, name):
        add_para(doc, f"{role}: {name}", size=11, bold=True, space_after=2, use_krutidev=use_krutidev)
        for hand in ["बाएं हाथ (Left Hand)", "दाएं हाथ (Right Hand)"]:
            add_para(doc, f"{hand} की अंगुलियों के चिन्ह:", size=9.5, space_after=1, use_krutidev=use_krutidev)
            ft = doc.add_table(rows=2, cols=5)
            ft.style = "Table Grid"
            for i, f_name in enumerate(fingers):
                add_smart_runs(ft.rows[0].cells[i].paragraphs[0], f_name, size=9, bold=True, use_krutidev=use_krutidev)
                ft.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                ft.rows[1].cells[i].paragraphs[0].add_run("\n\n")
        add_para(doc, f"हस्ताक्षर {role}: ______________________", size=10, space_after=8, use_krutidev=use_krutidev)

    for s in data["sellers"]:
        add_finger_block(seller_term, s["name"])
    for b in data["buyers"]:
        add_finger_block(buyer_term, b["name"])

    wt = doc.add_table(rows=1, cols=2)
    wt.style = "Table Grid"
    for i in range(2):
        w = data["witnesses"][i]
        p = wt.rows[0].cells[i].paragraphs[0]
        add_smart_runs(
            p,
            f"{i+1}. गवाह\nनाम: {w['name']}\nपुत्र/पत्नी: {w['rel']}\nपता: {w['addr']}\nAadhaar: {w['aadhaar']}\n\nहस्ताक्षर: _______________",
            size=10,
            use_krutidev=use_krutidev,
        )

    doc.add_page_break()
    add_para(doc, "विक्रीत भूमि का मानचित्र", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6, use_krutidev=use_krutidev)
    add_para(
        doc,
        f"{seller_term}: {sellers_str}\n{buyer_term}: {buyers_str}\nविवरण भूमि: खसरा नं. {data['khasra']}, रकबा {data['area_sqft']} वर्गफुट ({data['area_sqm']} वर्गमीटर), मौजा {data['mauza']}",
        size=10,
        use_krutidev=use_krutidev,
    )

    map_buf = generate_site_map(
        data["length_ft"], data["width_ft"],
        data["north"], data["south"], data["east"], data["west"],
        buyer_term, seller_term
    )
    doc.add_picture(map_buf, width=Inches(6.2))
    add_para(doc, f"ह. {seller_term}                                                                  ह. {buyer_term}", size=11, bold=True, space_after=4, use_krutidev=use_krutidev)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)

    deed_lines = [
        "विक्रय-विलेख", p1,
        f"प्रथम पक्ष ({seller_term}): {p2}",
        f"द्वितीय पक्ष ({buyer_term}): {p3}",
        f"स्वामित्व श्रृंखला: {data['chain_of_title']}",
        p4, p5, data["payment_breakdown"], prop_clause,
        *clauses, "वैधानिक घोषणाएँ:", *declarations,
        "विवरण सूची सम्पत्ति:", schedule_text,
    ]
    return out, "\n\n".join(deed_lines)


# ------------------ SESSION STATE DEFAULTS ------------------
defaults = {
    "circle_rate_sqm": 12000,
    "mauza_val": "कांसवाली कोठरी",
    "circle_ref_val": "पृष्ठ सं. 11 क्रम 13 के कॉलम नं. 7 के अनुसार",
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ------------------ SIDEBAR ------------------
with st.sidebar:
    st.markdown("### ⚙️ Draft Settings")
    exec_date = st.date_input("Execution Date / निष्पादन तिथि", value=date.today())
    exec_place = st.text_input("Execution Place / स्थान", value="Dehradun, Uttarakhand")
    sub_registrar = st.text_input("Sub-Registrar Office / उप-निबंधक", value="Sub-Registrar, Dehradun")
    estamp_no = st.text_input("e-Stamp No. / स्टाम्प संख्या", value="IN-UK16086566091480Y")

    st.divider()
    st.markdown("### 📖 Circle Rate Book")
    pdf_path = "circle_rate_book.pdf"
    if os.path.exists(pdf_path):
        with open(pdf_path, "rb") as f:
            st.download_button(
                label="📥 Download Rate Book (PDF)",
                data=f.read(),
                file_name="Dehradun_Circle_Rate_Book.pdf",
                mime="application/pdf",
                use_container_width=True
            )

    st.divider()
    st.markdown("### 🔍 Auto-Detect Circle Rate")
    area_query = st.text_input("Area / Mauza (e.g. Mothrowala ya मोथरोवाला)")
    csv_path = "circle_rates.csv"

    if area_query:
        if os.path.exists(csv_path):
            with open(csv_path, "r", encoding="utf-8-sig") as f:
                rows = list(csv.DictReader(f))
            matches = [r for r in rows if area_query.strip().lower() in (r.get("Area") or "").lower()]
            if matches:
                for idx_m, m in enumerate(matches[:5]):
                    st.success(
                        f"**{m['Area']}** (Cat {m['Category']})\n\n"
                        f"• 0–50m: ₹{m['Rate_0_50m']}/sq.m\n"
                        f"• 50–350m: ₹{m['Rate_50_350m']}/sq.m\n"
                        f"• Flat: ₹{m['Flat_Rate']}/sq.m\n"
                        f"• Commercial: ₹{m['Commercial_Rate']}/sq.m"
                    )
                    try:
                        chosen_rate = int(float(str(m.get("Flat_Rate") or m.get("Rate_0_50m") or 12000).replace(",", "")))
                    except ValueError:
                        chosen_rate = 12000
                    if st.button(f"✅ Apply ({m['Area']})", key=f"apply_rate_{idx_m}", use_container_width=True):
                        st.session_state["circle_rate_sqm"] = chosen_rate
                        st.session_state["mauza_val"] = m["Area"]
                        st.session_state["circle_ref_val"] = f"Category {m.get('Category', '')} Circle Rate Sheet"
                        st.rerun()
            else:
                st.warning("CSV mein koi match nahi mila.")
        elif os.path.exists(pdf_path):
            pages = extract_pdf_pages(pdf_path)
            pdf_matches = []
            for idx, text in enumerate(pages, start=1):
                for line in text.splitlines():
                    if area_query.lower() in line.lower():
                        pdf_matches.append((idx, line.strip()))
            if pdf_matches:
                st.success(f"PDF mein {len(pdf_matches)} match mile:")
                for page_no, line in pdf_matches[:6]:
                    st.caption(f"**Page {page_no}:** {line}")
            else:
                st.warning("PDF mein koi match nahi mila.")
        else:
            st.error("circle_rates.csv ya circle_rate_book.pdf file nahi mili!")


# ------------------ TABS ------------------
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "👤 1. Parties (पक्षकार)",
    "🏠 2. Property (सम्पत्ति)",
    "💰 3. Payment (प्रतिफल)",
    "✍️ 4. Witnesses (गवाह)",
    "📄 5. Preview & Export",
])

# --- TAB 1: PARTIES (ALWAYS BLANK BY DEFAULT) ---
with tab1:
    col_s, col_b = st.columns(2, gap="large")
    with col_s:
        st.markdown('<span class="section-badge">FIRST PARTY</span>', unsafe_allow_html=True)
        st.markdown("### Sellers (विक्रेतागण)")
        n_sellers = st.number_input("Number of Sellers", 1, 5, 1)
        sellers = []
        for i in range(int(n_sellers)):
            with st.expander(f"Seller {i+1}", expanded=True):
                c1, c2 = st.columns(2)
                sellers.append({
                    "name": c1.text_input("Full Name", key=f"s_name_{i}"),
                    "rel": c2.text_input("S/o, W/o, D/o", key=f"s_rel_{i}"),
                    "addr": st.text_input("Full Address", key=f"s_addr_{i}"),
                    "pan": c1.text_input("PAN", key=f"s_pan_{i}"),
                    "aadhaar": c2.text_input("Aadhaar", key=f"s_aad_{i}"),
                })

    with col_b:
        st.markdown('<span class="section-badge">SECOND PARTY</span>', unsafe_allow_html=True)
        st.markdown("### Buyers (क्रेतागण)")
        n_buyers = st.number_input("Number of Buyers", 1, 5, 1)
        buyers = []
        for i in range(int(n_buyers)):
            with st.expander(f"Buyer {i+1}", expanded=True):
                c1, c2 = st.columns(2)
                b_name = c1.text_input("Full Name", key=f"b_name_{i}")
                b_rel = c2.text_input("S/o, W/o, D/o", key=f"b_rel_{i}")
                b_addr = st.text_input("Full Address", key=f"b_addr_{i}")
                c3, c4, c5 = st.columns(3)
                buyers.append({
                    "name": b_name,
                    "rel": b_rel,
                    "addr": b_addr,
                    "pan": c3.text_input("PAN", key=f"b_pan_{i}"),
                    "aadhaar": c4.text_input("Aadhaar", key=f"b_aad_{i}"),
                    "army": c5.text_input("Army No. (opt.)", key=f"b_army_{i}"),
                })

    st.divider()
    sc_st_status = st.text_input("SC/ST Status Declaration", value="दोनों पक्ष अनुसूचित जाति/जनजाति से सम्बन्धित नहीं हैं")

# --- TAB 2: PROPERTY ---
with tab2:
    c1, c2, c3 = st.columns(3)
    mauza = c1.text_input("Mauza (मौजा)", key="mauza_val")
    mauza_hindi = hinglish_to_hindi(mauza)
    c1.caption(f"Hindi: **{mauza_hindi}**")
    pargana = c2.text_input("Pargana (परगना)", value="पछवादून")
    tehsil = c3.text_input("Tehsil (तहसील)", value="विकासनगर")
    district = c1.text_input("District (जिला)", value="देहरादून")
    khasra = c1.text_input("Khasra No. / खसरा नं.", value="")
    khata = c2.text_input("Khata No. / खाता संख्या", value="")
    fasli = c3.text_input("Fasli Year / फसली वर्ष", value="")
    prop_type = c2.selectbox(
        "Property Type",
        [
            "आवासीय प्रयोजनार्थ (Residential)",
            "कृषि (Agricultural)",
            "व्यावसायिक (Commercial)",
            "फ्लैट / अपार्टमेंट (Flat / Apartment)",
        ],
    )
    area_jurisdiction = c3.selectbox("Jurisdiction", ["नगर निगम/पालिका सीमा से बाहर ग्रामीण क्षेत्र", "नगर निगम सीमा के अन्दर"])

    st.divider()
    c1, c2, c3, c4 = st.columns(4)
    length_ft = c1.number_input("Length (ft)", value=60.0)
    width_ft = c2.number_input("Width (ft)", value=25.0)
    area_sqft = round(length_ft * width_ft, 2)
    area_sqm = round(area_sqft * 0.092903, 2)
    area_sqyd = round(area_sqft / 9.0, 2)
    c3.metric("Area (sq.m.)", f"{area_sqm} m²")
    c4.metric("Area (sq.yd.)", f"{area_sqyd} yd²")

    c1, c2 = st.columns(2)
    road_dist = c1.text_input("Distance from Main Road (मुख्य मार्ग से दूरी)", value="मुख्य मार्ग से संलग्न / निकट")
    lat_lon = c2.text_input("Latitude & Longitude (Google Maps)", value="30.392672, 77.845562")
    tree_const = st.text_input("Trees / Construction", value="कोई पेड़, बाग, निर्माण आदि नहीं है")
    chain_of_title = st.text_area(
        "Chain of Title (स्वामित्व श्रृंखला)",
        height=110,
        value="विक्रेतागण ने यह भूमि पूर्व पंजीकृत विलेख / राजस्व अभिलेख के माध्यम से विधिवत प्राप्त की है।"
    )

    st.markdown("#### Boundaries (चौहद्दी)")
    c1, c2, c3, c4 = st.columns(4)
    east = c1.text_input("East (पूर्व)", value="16 फीट रास्ता")
    west = c2.text_input("West (पश्चिम)")
    north = c3.text_input("North (उत्तर)")
    south = c4.text_input("South (दक्षिण)")

# --- TAB 3: PAYMENT ---
with tab3:
    c1, c2, c3 = st.columns(3)
    consideration = c1.number_input("Total Sale Consideration (₹)", value=1700000, step=10000)
    circle_rate_sqm = c2.number_input("Circle Rate per sq.m. (₹)", step=500, key="circle_rate_sqm")
    market_val = round(circle_rate_sqm * area_sqm)
    c3.metric("Circle Rate Valuation", f"₹{market_val:,.0f}")

    st.caption(f"**Hindi Words:** {number_to_hindi_words(consideration)}")

    c1, c2, c3, c4 = st.columns(4)
    stamp_rate = c1.number_input("Stamp Duty Rate (%)", value=5.0, step=0.25)
    rebate_pct = c2.selectbox("Rebate / Exemption (%)", [0, 25], help="25% for eligible Ex-Servicemen in Uttarakhand")
    reg_rate = c3.number_input("Registration Fee (%)", value=2.0, step=0.25)
    stamp_base = max(consideration, market_val)
    stamp_duty = round(stamp_base * (stamp_rate / 100.0))
    stamp_after_rebate = round(stamp_duty * (1 - rebate_pct / 100.0))
    reg_fee = round(stamp_base * (reg_rate / 100.0))
    c4.metric("Est. Stamp + Reg.", f"₹{stamp_after_rebate + reg_fee:,.0f}")

    st.divider()
    c1, c2 = st.columns(2)
    circle_ref = c1.text_input("Circle Rate Ref (Page / Serial / Column)", key="circle_ref_val")
    awas_vikas = c2.text_input("Awas Vikas Fee", value="देय नहीं है।")
    payment_breakdown = st.text_area(
        "Payment Breakdown (भुगतान का विवरण)",
        height=140,
        value="1. रु. ______/- चेक नं. ______ दिनांक ______ बैंक ______।\n2. रु. ______/- NEFT/RTGS UTR नं. ______ दिनांक ______।"
    )

# --- TAB 4: WITNESSES (ALWAYS BLANK BY DEFAULT) ---
with tab4:
    witnesses = []
    c_w1, c_w2 = st.columns(2, gap="large")
    for i, col in enumerate([c_w1, c_w2]):
        with col:
            with st.expander(f"Witness {i+1} (गवाह {i+1})", expanded=True):
                witnesses.append({
                    "name": st.text_input("Full Name", key=f"w_name_{i}"),
                    "rel": st.text_input("S/o, W/o, D/o", key=f"w_rel_{i}"),
                    "addr": st.text_input("Address", key=f"w_addr_{i}"),
                    "aadhaar": st.text_input("Aadhaar No.", key=f"w_aad_{i}"),
                })

# --- TAB 5: PREVIEW & EXPORT ---
with tab5:
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Consideration", f"₹{consideration:,.0f}")
    m2.metric("Circle Valuation", f"₹{market_val:,.0f}")
    m3.metric("Stamp Duty", f"₹{stamp_after_rebate:,.0f}")
    m4.metric("Reg. Fee (Est.)", f"₹{reg_fee:,.0f}")

    st.markdown("")
    left_p, right_p = st.columns([1.3, 1], gap="large")

    seller_label_ui = "विक्रेता" if len(sellers) == 1 else "विक्रेतागण"
    buyer_label_ui = "क्रेता" if len(buyers) == 1 else "क्रेतागण"

    with left_p:
        sellers_preview = ", ".join(s["name"] or f"{seller_label_ui} {i+1}" for i, s in enumerate(sellers))
        buyers_preview = ", ".join(b["name"] or f"{buyer_label_ui} {i+1}" for i, b in enumerate(buyers))
        st.markdown(f"""
        <div class="paper-preview">
            <h3>विक्रय-विलेख (Draft Preview)</h3>
            <p><strong>निष्पादन तिथि:</strong> {exec_date.strftime('%d/%m/%Y')} &nbsp;|&nbsp; <strong>कार्यालय:</strong> {sub_registrar}</p>
            <p><strong>प्रथम पक्ष ({seller_label_ui}):</strong> {sellers_preview}</p>
            <p><strong>द्वितीय पक्ष ({buyer_label_ui}):</strong> {buyers_preview}</p>
            <p><strong>सम्पत्ति विवरण:</strong> खसरा नं. {khasra}, खाता सं. {khata} ({fasli}), रकबा {area_sqft} वर्गफुट ({area_sqm} वर्गमीटर / {area_sqyd} वर्गगज), मौजा {mauza}, तहसील {tehsil}, जिला {district}।</p>
            <p><strong>चौहद्दी:</strong> पूर्व: {east or '—'} | पश्चिम: {west or '—'} | उत्तर: {north or '—'} | दक्षिण: {south or '—'}</p>
            <p><strong>प्रतिफल:</strong> रु. {consideration:,.0f}/- ({number_to_hindi_words(consideration)}) &nbsp;|&nbsp; <strong>ई-स्टाम्प:</strong> {estamp_no}</p>
        </div>
        """, unsafe_allow_html=True)

    with right_p:
        st.markdown("#### Live Site Map Preview")
        preview_map = generate_site_map(
            length_ft, width_ft, north, south, east, west,
            buyer_label_ui, seller_label_ui
        )
        st.image(preview_map, use_container_width=True)

    payload = {
        "exec_date": exec_date.strftime("%d/%m/%Y"),
        "exec_place": exec_place,
        "sub_registrar": sub_registrar,
        "estamp_no": estamp_no,
        "sellers": sellers,
        "buyers": buyers,
        "sc_st_status": sc_st_status,
        "khasra": khasra,
        "khata": khata,
        "fasli": fasli,
        "mauza": mauza,
        "pargana": pargana,
        "tehsil": tehsil,
        "district": district,
        "prop_type": prop_type,
        "area_jurisdiction": area_jurisdiction,
        "length_ft": length_ft,
        "width_ft": width_ft,
        "area_sqft": area_sqft,
        "area_sqm": area_sqm,
        "area_sqyd": area_sqyd,
        "road_dist": road_dist,
        "lat_lon": lat_lon,
        "tree_const": tree_const,
        "chain_of_title": chain_of_title,
        "east": east,
        "west": west,
        "north": north,
        "south": south,
        "consideration": consideration,
        "circle_rate_sqm": circle_rate_sqm,
        "market_val": market_val,
        "stamp_rate": stamp_rate,
        "rebate_pct": rebate_pct,
        "stamp_duty": stamp_duty,
        "stamp_after_rebate": stamp_after_rebate,
        "reg_rate": reg_rate,
        "reg_fee": reg_fee,
        "circle_ref": circle_ref,
        "awas_vikas": awas_vikas,
        "payment_breakdown": payment_breakdown,
        "witnesses": witnesses,
    }

    st.divider()
    b1, b2, b3, b4 = st.columns(4)

    with b1:
        if st.button("⚡ Build DOCX & Kruti Dev Draft", type="primary", use_container_width=True):
            docx_unicode, plain_hindi_text = build_deed_text_and_docx(payload, use_krutidev=False)
            docx_kruti, _ = build_deed_text_and_docx(payload, use_krutidev=True)
            st.session_state["last_docx"] = docx_unicode
            st.session_state["last_docx_kruti"] = docx_kruti
            st.session_state["last_hindi_text"] = plain_hindi_text
            st.session_state["last_krutidev_text"] = unicode_to_krutidev(plain_hindi_text)
            st.success("Unicode & Kruti Dev DOCX taiyar hai!")

    with b2:
        if "last_docx" in st.session_state:
            st.download_button(
                label="📥 Unicode (.docx)",
                data=st.session_state["last_docx"],
                file_name=f"Sale_Deed_Unicode_{khasra}_{exec_date.strftime('%Y%m%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    with b3:
        if "last_docx_kruti" in st.session_state:
            st.download_button(
                label="🔤 Kruti Dev (.docx)",
                data=st.session_state["last_docx_kruti"],
                file_name=f"Sale_Deed_KrutiDev_{khasra}_{exec_date.strftime('%Y%m%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    with b4:
        if "last_krutidev_text" in st.session_state:
            st.download_button(
                label="📄 Kruti Dev (.txt)",
                data=st.session_state["last_krutidev_text"].encode("utf-8"),
                file_name=f"Sale_Deed_KrutiDev_{khasra}_{exec_date.strftime('%Y%m%d')}.txt",
                mime="text/plain",
                use_container_width=True,
            )

    st.divider()
    st.markdown("#### 💾 Save / Load Draft (JSON)")
    j1, j2 = st.columns(2)
    with j1:
        st.download_button(
            label="💾 Save Draft (.json)",
            data=json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8"),
            file_name=f"draft_{khasra}_{exec_date.strftime('%Y%m%d')}.json",
            mime="application/json",
            use_container_width=True,
        )
    with j2:
        uploaded_json = st.file_uploader("Upload Saved Draft (.json)", type=["json"], label_visibility="collapsed")
        if uploaded_json is not None:
            loaded = json.load(uploaded_json)
            st.session_state["circle_rate_sqm"] = int(loaded.get("circle_rate_sqm", 12000))
            st.session_state["mauza_val"] = loaded.get("mauza", "कांसवाली कोठरी")
            st.session_state["circle_ref_val"] = loaded.get("circle_ref", "")
            st.info("JSON draft loaded (Circle Rate & Mauza updated). Baaki fields ka JSON backup ready hai.")
