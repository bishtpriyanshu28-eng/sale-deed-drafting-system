import io
from datetime import date
import streamlit as st
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# ------------------ CONFIG ------------------
st.set_page_config(page_title="Sale Deed Drafting System", page_icon="📜", layout="wide")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Noto+Sans+Devanagari:wght@400;500;600&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', 'Noto Sans Devanagari', sans-serif;
}

/* Hide Streamlit clutter */
#MainMenu, footer, .stAppDeployButton { display: none; }

/* Header Banner */
.app-header {
    background: linear-gradient(135deg, #0F2744 0%, #1E3A5F 100%);
    padding: 1.5rem 2rem;
    border-radius: 12px;
    color: white;
    margin-bottom: 1.5rem;
    box-shadow: 0 4px 12px rgba(15, 39, 68, 0.15);
}
.app-header h1 { margin: 0; font-size: 1.65rem; font-weight: 700; color: #FFFFFF; }
.app-header p { margin: 0.25rem 0 0 0; font-size: 0.95rem; color: #CBD5E1; }

/* Inputs & Sidebar */
div[data-testid="stTextInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stDateInput"] input,
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {
    border-radius: 8px;
    border-color: #CBD5E1;
}
section[data-testid="stSidebar"] {
    background-color: #FFFFFF;
    border-right: 1px solid #E2E8F0;
}

/* Active Tab */
button[data-baseweb="tab"][aria-selected="true"] {
    color: #1E3A5F !important;
    border-bottom-color: #1E3A5F !important;
    font-weight: 600;
}
</style>

<div class="app-header">
    <h1>⚖️ Sale Deed Drafting System</h1>
    <p>विक्रय पत्र एवं बैनामा निर्माण प्रणाली &nbsp;•&nbsp; Dehradun, Uttarakhand</p>
</div>
""", unsafe_allow_html=True)
FONT_NAME = "Noto Sans Devanagari"  # Works cleanly on Windows/Linux/Word; fallback is Mangal

def set_run_font(run, size=11, bold=False, font_name=FONT_NAME):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size)
    run.bold = bold

def add_para(doc, text="", size=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if text:
        r = p.add_run(text)
        set_run_font(r, size=size, bold=bold)
    return p

def generate_site_map(length_ft, width_ft, north, south, east, west, buyer_names):
    fig, ax = plt.subplots(figsize=(7, 4.5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.5)
    ax.axis("off")

    # Plot rectangle
    rect = patches.Rectangle((2.2, 2.0), 5.6, 2.4, linewidth=2.2, edgecolor="black", facecolor="none")
    ax.add_patch(rect)

    # Center text & dimensions
    ax.text(5.0, 3.2, "विक्रीत\nभूमि", ha="center", va="center", fontsize=14, fontweight="bold")
    ax.text(5.0, 4.15, f"{length_ft} फुट", ha="center", va="center", fontsize=10)
    ax.text(5.0, 2.25, f"{length_ft} फुट", ha="center", va="center", fontsize=10)
    ax.text(2.45, 3.2, f"{width_ft} फुट", ha="center", va="center", fontsize=10, rotation=90)
    ax.text(7.55, 3.2, f"{width_ft} फुट", ha="center", va="center", fontsize=10, rotation=90)

    # 4 Boundaries
    ax.text(5.0, 5.1, north, ha="center", va="center", fontsize=10)
    ax.text(5.0, 1.35, south, ha="center", va="center", fontsize=10)
    ax.text(8.4, 3.2, east, ha="center", va="center", fontsize=10, rotation=90)
    ax.text(1.55, 3.2, west, ha="center", va="center", fontsize=10, rotation=90)

    # North Arrow
    ax.annotate("N", xy=(0.75, 4.7), xytext=(0.75, 3.8),
                arrowprops=dict(arrowstyle="->", lw=1.8),
                ha="center", va="bottom", fontsize=11, fontweight="bold")
    ax.text(0.75, 3.55, "Not to Scale", ha="center", va="top", fontsize=7.5)

    # Footer note
    ax.text(5.0, 0.7, f"विक्रेतागण द्वारा {buyer_names} को विक्रय की जा रही है।", ha="center", fontsize=9)
    ax.text(5.0, 0.3, f"मानचित्र में दर्शित माप: {length_ft} फुट × {width_ft} फुट", ha="center", fontsize=8.5)

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf

def build_docx(data):
    doc = Document()

    # ---------- PAGE 1: 12-POINT SUMMARY SHEET ----------
    add_para(doc, "विक्रय पत्र हेतु वांछित विवरण", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)

    sellers_str = ", ".join(
        f"({i+1}) {s['name']} पुत्र/पत्नी {s['rel']}, निवासी {s['addr']} PAN: {s['pan']}"
        for i, s in enumerate(data["sellers"])
    )
    buyers_str = ", ".join(
        f"({i+1}) {b['name']} पुत्र/पत्नी {b['rel']}, निवासी {b['addr']} Aadhaar: {b['aadhaar']}, PAN: {b['pan']}"
        + (f", Army No: {b['army']}" if b['army'] else "")
        for i, b in enumerate(data["buyers"])
    )

    summary_rows = [
        ("1. मालियत विक्रय पत्र", f"रु. {data['consideration']:,.0f}/-"),
        ("2. बाजारी मूल्य जिस पर स्टाम्प दिया गया है", f"रु. {data['market_val']:,.0f}/-"),
        ("3. स्टाम्प शुल्क एवं सहमति शुल्क", f"रु. {data['stamp_duty']:,.0f}/- ({data['stamp_rate']:.2f}%)"
            + (f" (छूट उपरान्त: रु. {data['stamp_after_rebate']:,.0f}/-)" if data['rebate_pct'] > 0 else "")),
        ("4. आवास विकास शुल्क", data["awas_vikas"]),
        ("5. सर्किल रेट", f"रु. {data['circle_rate_sqm']:,.0f}/- प्रति वर्गमीटर की दर से ({data['area_sqm']} वर्गमीटर) = रु. {data['market_val']:,.0f}/- ({data['circle_ref']})"),
        ("6. मुख्य क्षेत्र / मौजा", data["mauza"]),
        ("7. सम्पत्ति", f"भूमि खसरा नं. {data['khasra']}, खाता संख्या {data['khata']} ({data['fasli']}), रकबा {data['area_sqm']} वर्गमीटर स्थित मौजा {data['mauza']}, परगना {data['pargana']}, तहसील {data['tehsil']}, जिला {data['district']}"),
        ("8. सम्पत्ति का प्रकार", data["prop_type"]),
        ("9. मुख्य मार्ग से दूरी", data["road_dist"]),
        ("10. विक्रेता का नाम व पता", sellers_str),
        ("11. क्रेता का नाम व पता", buyers_str),
        ("12. ई-स्टाम्प संख्या", data["estamp_no"]),
    ]

    t = doc.add_table(rows=len(summary_rows), cols=2)
    t.style = "Table Grid"
    for idx, (k, v) in enumerate(summary_rows):
        c0, c1 = t.rows[idx].cells
        p0 = c0.paragraphs[0]
        set_run_font(p0.add_run(k), size=10, bold=True)
        p1 = c1.paragraphs[0]
        set_run_font(p1.add_run(v), size=10)

    doc.add_page_break()

    # ---------- PAGE 2: OPERATIVE DEED ----------
    add_para(doc, "विक्रय-विलेख", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    add_para(
        doc,
        f"यह विक्रय-विलेख आज दिनांक {data['exec_date']} को स्थान {data['exec_place']} ({data['sub_registrar']}) में निम्नलिखित पक्षकारों के मध्य निष्पादित किया जाता है:—",
        size=11
    )

    add_para(doc, sellers_str + "\n(जिनको कि इस विक्रय-विलेख में \"विक्रेतागण\" के रूप में आगे सम्बोधित किया गया है)", size=11)
    add_para(doc, "---------------- प्रथम पक्ष / विक्रेतागण", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    add_para(doc, "एवं", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    add_para(doc, buyers_str + "\n(जिनको कि इस विक्रय-विलेख में \"क्रेता\" के रूप में आगे सम्बोधित किया गया है)", size=11)
    add_para(doc, "---------------- द्वितीय पक्ष / क्रेता", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

    add_para(doc, "स्वामित्व श्रृंखला (Chain of Title):", size=11, bold=True, space_after=2)
    add_para(doc, data["chain_of_title"], size=11)

    add_para(
        doc,
        f"और जो कि विक्रेतागण अपनी उपरोक्त वर्णित भूमि का भाग, खसरा नं. {data['khasra']}, कुल रकबा {data['area_sqft']} वर्गफुट अर्थात् {data['area_sqm']} वर्गमीटर (लगभग {data['area_sqyd']} वर्गगज), "
        f"जिसका पूर्ण व स्पष्ट विवरण इस विलेख के अन्त में वर्णित अनुसूची व मानचित्र में दिया गया है, के एकमात्र स्वामी, काबिज व अध्यासी हैं। "
        f"विक्रीत भूमि हर प्रकार के भार, बन्धन, न्यायालय, बैंक, सहकारी समिति अथवा अन्य किसी वित्तीय संस्था के बन्धक, ऋण, प्रतिभूति आदि से मुक्त स्वच्छ अन्तरण योग्य स्वामित्व की भूमि है।",
        size=11
    )

    add_para(
        doc,
        f"अतः उपरोक्त विक्रेतागण ने कुल वास्तविक विक्रय प्रतिफल रु. {data['consideration']:,.0f}/- की एवज में विक्रीत भूमि क्रेता को पूर्ण रूप से समस्त स्वामित्व अधिकारों एवं सुखाधिकारों सहित विक्रीत एवं अन्तरित कर दी है, "
        f"जिसका पूर्ण भुगतान निम्नानुसार प्राप्त/देय किया गया है:—",
        size=11
    )

    add_para(doc, data["payment_breakdown"], size=11)

    # Standard operative clauses
    clauses = [
        "यह कि, विक्रेतागण ने क्रेता को स्थल पर ले जाकर, विक्रीत भूमि से अपना अध्यासन हटाकर, रिक्त एवं वास्तविक अध्यासन क्रेता को सौंप दिया है।",
        "यह कि, क्रेता को यह अधिकार होगा कि वह अपनी स्वेच्छानुसार विक्रीत भूमि का उपयोग, उपभोग, निर्माण, परिवर्तन-परिवर्धन व विक्रय आदि करे।",
        "यह कि, यदि विक्रेतागण के किसी स्वामित्व दोष के कारण क्रेता को कोई क्षति होती है, तो क्रेता को उसकी पूर्ति विक्रेतागण की अन्य चल-अचल सम्पत्ति से करने का अधिकार होगा।",
        "यह कि, आज की तिथि से पूर्व का सभी कर व भार विक्रेतागण का तथा आज की तिथि के पश्चात् क्रेता का होगा। स्टाम्प व पंजीकरण व्यय क्रेता द्वारा वहन किए गए हैं।",
        "यह कि, विक्रेतागण नामांतरण / दाखिल-खारिज की कार्यवाही में पूर्ण सहयोग प्रदान करेंगे।",
        "यह कि, इस विलेख में प्रयुक्त 'विक्रेतागण' व 'क्रेता' शब्दों में उनके विधिक प्रतिनिधि, उत्तराधिकारी एवं समनुदेशिती भी सम्मिलित होंगे।",
    ]
    for cl in clauses:
        add_para(doc, cl, size=11, space_after=4)

    # ---------- STATUTORY DECLARATIONS ----------
    add_para(doc, "वांछित विवरण एवं वैधानिक घोषणाएँ (उत्तराखण्ड पंजीकरण नियमानुसार)", size=12, bold=True, space_after=6)
    declarations = [
        "1. यह कि, इस अन्तरण के लिए पक्षकारों के मध्य कोई पंजीकृत संविदा सम्पादित नहीं हुई है।",
        f"2. यह कि, विक्रीत भूमि {data['road_dist']} स्थित है।",
        "3. यह कि, विक्रीत भूमि औद्योगिक क्षेत्र / सीलिंग के अन्तर्गत नहीं आती है।",
        "4. यह कि, क्रेता के नाम क्रय की जा रही भूमि को मिलाकर उत्तराखण्ड राज्य में 250 वर्गमीटर से अधिक भूमि नहीं है (उत्तराखण्ड भू-अधिनियम 2003 की धारा 154(4) के अन्तर्गत)।",
        f"5. यह कि, सर्किल रेट रु. {data['circle_rate_sqm']:,.0f}/- प्रति वर्गमीटर से मूल्यांकन रु. {data['market_val']:,.0f}/- बनता है, जबकि सौदा रु. {data['consideration']:,.0f}/- में तय हुआ है।",
        f"6. यह कि, विक्रीत भूमि में निर्माण/पेड़ स्थिति: {data['tree_const']}।",
        f"7. यह कि, विक्रीत भूमि की नगर क्षेत्र स्थिति: {data['area_jurisdiction']}।",
        "8. यह कि, विक्रीत भूमि किसी धार्मिक संस्था अथवा ट्रस्ट की नहीं है और न ही किसी न्यायालय में वाद लम्बित है।",
        "9. यह कि, विक्रीत भूमि टी.एच.डी.सी. परियोजना से सम्बन्धित नहीं है।",
        f"10. यह कि, विक्रीत भूमि का अक्षांश एवं देशान्तर (Latitude & Longitude): {data['lat_lon']}।",
        "11. यह कि, क्रेता व विक्रेतागण विदेशी नागरिक नहीं हैं एवं भारतीय नागरिक हैं।",
        "12. यह कि, क्रेता एवं विक्रेतागण ने एक-दूसरे की शिनाख्त कर अपनी-अपनी फोटो स्वयं सत्यापित की हैं।",
        f"13. यह कि, अनुसूचित जाति/जनजाति स्थिति: {data['sc_st_status']}।",
        "14. यह कि, विक्रीत भूमि RERA Act, 2016 के अन्तर्गत Real Estate Project Land नहीं है।",
        "15. यह कि, विक्रीत भूमि किसी बैंक या वित्तीय संस्था में बन्धक नहीं है।",
        "16. यह कि, विक्रीत भूमि मय सर्वाधिकार व सुखाधिकार सहित विक्रय की जा रही है।",
    ]
    for d in declarations:
        add_para(doc, d, size=10.5, space_after=3)

    # ---------- PROPERTY SCHEDULE ----------
    add_para(doc, "विवरण सूची सम्पत्ति", size=12, bold=True, space_after=4)
    add_para(
        doc,
        f"भूमि खाता सं. {data['khata']} ({data['fasli']}) के खसरा नं. {data['khasra']}, रकबा {data['area_sqft']} वर्गफुट अर्थात् {data['area_sqm']} वर्गमीटर ({data['area_sqyd']} वर्गगज), "
        f"स्थित मौजा {data['mauza']}, परगना {data['pargana']}, तहसील {data['tehsil']}, जिला {data['district']}, उत्तराखण्ड, "
        f"जिसकी नाप ({data['length_ft']} फुट × {data['width_ft']} फुट) व चौहद्दी निम्न प्रकार हैं:—\n"
        f"पूर्व: {data['east']}   |   पश्चिम: {data['west']}\n"
        f"उत्तर: {data['north']}   |   दक्षिण: {data['south']}",
        size=11
    )

    # ---------- SECTION 32A FINGERPRINT BLOCKS ----------
    add_para(doc, "रजिस्ट्रेशन अधिनियम 1908 की धारा 32-ए के अनुपालन हेतु फिंगर प्रिन्ट्स", size=12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    fingers = ["अंगुष्ठ", "तर्जनी", "मध्यमा", "अनामिका", "कनिष्ठिका"]

    def add_finger_block(role, name):
        add_para(doc, f"{role}: {name}", size=11, bold=True, space_after=2)
        for hand in ["बाएं हाथ (Left Hand)", "दाएं हाथ (Right Hand)"]:
            add_para(doc, f"{hand} की अंगुलियों के चिन्ह:", size=9.5, space_after=1)
            ft = doc.add_table(rows=2, cols=5)
            ft.style = "Table Grid"
            for i, f_name in enumerate(fingers):
                set_run_font(ft.rows[0].cells[i].paragraphs[0].add_run(f_name), size=9, bold=True)
                ft.rows[1].cells[i].paragraphs[0].add_run("\n\n")
        add_para(doc, f"हस्ताक्षर {role}: ______________________", size=10, space_after=8)

    for s in data["sellers"]:
        add_finger_block("विक्रेता", s["name"])
    for b in data["buyers"]:
        add_finger_block("क्रेता", b["name"])

    # Witnesses
    wt = doc.add_table(rows=1, cols=2)
    wt.style = "Table Grid"
    for i in range(2):
        w = data["witnesses"][i]
        p = wt.rows[0].cells[i].paragraphs[0]
        set_run_font(
            p.add_run(f"{i+1}. गवाह\nनाम: {w['name']}\nपुत्र/पत्नी: {w['rel']}\nपता: {w['addr']}\nAadhaar: {w['aadhaar']}\n\nहस्ताक्षर: _______________"),
            size=10
        )

    # ---------- SITE PLAN PAGE ----------
    doc.add_page_break()
    add_para(doc, "विक्रीत भूमि का मानचित्र", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    add_para(doc, f"विक्रेतागण: {sellers_str}\nक्रेता: {buyers_str}\nविवरण भूमि: खसरा नं. {data['khasra']}, रकबा {data['area_sqft']} वर्गफुट ({data['area_sqm']} वर्गमीटर), मौजा {data['mauza']}", size=10)

    map_buf = generate_site_map(
        data["length_ft"], data["width_ft"],
        data["north"], data["south"], data["east"], data["west"],
        ", ".join(b["name"] for b in data["buyers"])
    )
    doc.add_picture(map_buf, width=Inches(6.2))
    add_para(doc, "ह. विक्रेतागण                                                                  ह. क्रेतागण", size=11, bold=True, space_after=4)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out


# ------------------ SIDEBAR ------------------
st.sidebar.header("Draft Settings")
exec_date = st.sidebar.date_input("Execution Date / निष्पादन तिथि", value=date.today())
exec_place = st.sidebar.text_input("Execution Place / स्थान", value="Dehradun, Uttarakhand")
sub_registrar = st.sidebar.text_input("Sub-Registrar Office / उप-निबंधक कार्यालय", value="Sub-Registrar, Dehradun")
estamp_no = st.sidebar.text_input("e-Stamp No. / स्टाम्प संख्या", value="IN-UK16086566091480Y")
st.divider()
import os

st.sidebar.divider()
st.sidebar.markdown("### 📖 Circle Rate Book")
pdf_path = "circle_rate_book.pdf"
if os.path.exists(pdf_path):
    with open(pdf_path, "rb") as f:
        st.sidebar.download_button(
            label="📥 Open Circle Rate Book (PDF)",
            data=f.read(),
            file_name="Dehradun_Circle_Rate_Book.pdf",
            mime="application/pdf",
            use_container_width=True
        )

from pypdf import PdfReader

@st.cache_data
def extract_pdf_pages(pdf_path):
    reader = PdfReader(pdf_path)
    return [page.extract_text() or "" for page in reader.pages]

st.sidebar.divider()
import os
import csv

st.sidebar.divider()
st.sidebar.markdown("### 🔍 Auto-Detect Circle Rate")
area_query = st.sidebar.text_input("Area / Mauza (e.g. Mothrowala ya मोथरोवाला)")

csv_path = "circle_rates.csv"
if area_query:
    if os.path.exists(csv_path):
        with open(csv_path, "r", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        matches = [r for r in rows if area_query.strip().lower() in (r.get("Area") or "").lower()]
        if matches:
            for m in matches:
                st.sidebar.success(
                    f"**{m['Area']}** (Cat {m['Category']})\n\n"
                    f"• 0–50m: ₹{m['Rate_0_50m']}/sq.m\n"
                    f"• 50–350m: ₹{m['Rate_50_350m']}/sq.m\n"
                    f"• Flat: ₹{m['Flat_Rate']}/sq.m\n"
                    f"• Commercial: ₹{m['Commercial_Rate']}/sq.m"
                )
        else:
            st.sidebar.warning("Is naam se koi match nahi mila.")
    else:
        st.sidebar.error("circle_rates.csv file nahi mili!")
area_query = st.sidebar.text_input("Area / Mauza type karein (e.g. Mothrowala)")

if area_query and os.path.exists(pdf_path):
    pages = extract_pdf_pages(pdf_path)
    matches = []
    for idx, text in enumerate(pages, start=1):
        for line in text.splitlines():
            if area_query.lower() in line.lower():
                matches.append((idx, line.strip()))
    if matches:
        st.sidebar.success(f"{len(matches)} match mile:")
        for page_no, line in matches[:8]:
            st.sidebar.caption(f"**Page {page_no}:** {line}")
    else:
        st.sidebar.warning("Is naam se koi match nahi mila.")

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1. Parties (पक्षकार)",
    "2. Property (सम्पत्ति)",
    "3. Payment (प्रतिफल)",
    "4. Witnesses (गवाह)",
    "5. Preview & Export (ड्राफ्ट)",
])

# --- TAB 1: PARTIES ---
with tab1:
    st.markdown("### Sellers (विक्रेतागण)")
    n_sellers = st.number_input("Number of Sellers", 1, 5, 1)
    sellers = []
    for i in range(int(n_sellers)):
        with st.expander(f"Seller {i+1}", expanded=True):
            c1, c2 = st.columns(2)
            sellers.append({
                "name": c1.text_input(f"Seller {i+1} Name", key=f"s_name_{i}"),
                "rel": c2.text_input(f"S/o, W/o, D/o", key=f"s_rel_{i}"),
                "addr": st.text_input(f"Full Address", key=f"s_addr_{i}"),
                "pan": c1.text_input(f"PAN", key=f"s_pan_{i}"),
                "aadhaar": c2.text_input(f"Aadhaar", key=f"s_aad_{i}"),
            })

    st.markdown("### Buyers (क्रेतागण)")
    n_buyers = st.number_input("Number of Buyers", 1, 5, 1)
    buyers = []
    for i in range(int(n_buyers)):
        with st.expander(f"Buyer {i+1}", expanded=True):
            c1, c2, c3 = st.columns(3)
            buyers.append({
                "name": c1.text_input(f"Buyer {i+1} Name", key=f"b_name_{i}"),
                "rel": c2.text_input(f"S/o, W/o, D/o", key=f"b_rel_{i}"),
                "army": c3.text_input(f"Army No. (optional)", key=f"b_army_{i}"),
                "addr": st.text_input(f"Full Address", key=f"b_addr_{i}"),
                "pan": c1.text_input(f"PAN", key=f"b_pan_{i}"),
                "aadhaar": c2.text_input(f"Aadhaar", key=f"b_aad_{i}"),
            })
    sc_st_status = st.text_input("SC/ST Status Declaration", value="दोनों पक्ष अनुसूचित जाति/जनजाति से सम्बन्धित नहीं हैं")

# --- TAB 2: PROPERTY ---
with tab2:
    c1, c2, c3 = st.columns(3)
    khasra = c1.text_input("Khasra No. (खसरा नं.)", value="1621ख")
    khata = c2.text_input("Khata No. (खाता सं.)", value="00384")
    fasli = c3.text_input("Fasli Year (फसली वर्ष)", value="1416 से 1421")

    c1, c2, c3 = st.columns(3)
    mauza = c1.text_input("Mauza (मौजा)", value="कांसवाली कोठरी")
    pargana = c2.text_input("Pargana (परगना)", value="पछवादून")
    tehsil = c3.text_input("Tehsil (तहसील)", value="विकासनगर")

    c1, c2, c3 = st.columns(3)
    district = c1.text_input("District (जिला)", value="देहरादून")
    prop_type = c2.selectbox("Property Type", ["आवासीय प्रयोजनार्थ (Residential)", "कृषि (Agricultural)", "व्यावसायिक (Commercial)"])
    area_jurisdiction = c3.selectbox("Jurisdiction", ["नगर निगम/पालिका सीमा से बाहर ग्रामीण क्षेत्र", "नगर निगम सीमा के अन्दर"])

    c1, c2, c3 = st.columns(3)
    length_ft = c1.number_input("Length (ft)", value=60.0)
    width_ft = c2.number_input("Width (ft)", value=25.0)
    area_sqft = round(length_ft * width_ft, 2)
    area_sqm = round(area_sqft * 0.092903, 2)
    area_sqyd = round(area_sqft / 9.0, 2)
    c3.metric("Calculated Area", f"{area_sqm} sq.m. / {area_sqyd} sq.yd.")

    road_dist = st.text_input("Distance from Main Road (मुख्य मार्ग से दूरी)")
    lat_lon = st.text_input("Latitude & Longitude (Google Maps)", value="30.392672, 77.845562")
    tree_const = st.text_input("Trees / Construction", value="कोई पेड़, बाग, निर्माण आदि नहीं है")
    chain_of_title = st.text_area("Chain of Title (स्वामित्व श्रृंखला)", height=120)

    st.markdown("#### Boundaries (चौहद्दी)")
    c1, c2 = st.columns(2)
    east = c1.text_input("East (पूर्व)", value="16 फीट रास्ता")
    west = c2.text_input("West (पश्चिम)")
    north = c1.text_input("North (उत्तर)")
    south = c2.text_input("South (दक्षिण)")

# --- TAB 3: PAYMENT ---
with tab3:
    c1, c2, c3 = st.columns(3)
    consideration = c1.number_input("Total Sale Consideration (₹)", value=1700000, step=10000)
    circle_rate_sqm = c2.number_input("Circle Rate per sq.m. (₹)", value=12000, step=500)
    market_val = round(circle_rate_sqm * area_sqm)
    c3.metric("Circle Rate Valuation (₹)", f"₹{market_val:,.0f}")

    c1, c2, c3 = st.columns(3)
    stamp_rate = c1.number_input("Stamp Duty Rate (%)", value=5.0, step=0.25)
    rebate_pct = c2.selectbox("Rebate / Exemption (%)", [0, 25], help="25% for eligible Ex-Servicemen in Uttarakhand")
    stamp_base = max(consideration, market_val)
    stamp_duty = round(stamp_base * (stamp_rate / 100.0))
    stamp_after_rebate = round(stamp_duty * (1 - rebate_pct / 100.0))
    c3.metric("Estimated Stamp Duty (₹)", f"₹{stamp_after_rebate:,.0f}")

    circle_ref = st.text_input("Circle Rate Ref (Page / Serial / Column)", value="पृष्ठ सं. 11 क्रम 13 के कॉलम नं. 7 के अनुसार")
    awas_vikas = st.text_input("Awas Vikas Fee", value="देय नहीं है।")
    payment_breakdown = st.text_area(
        "Payment Breakdown (भुगतान का विवरण)",
        height=150,
        value="1. रु. ______/- चेक नं. ______ दिनांक ______ बैंक ______।\n2. रु. ______/- NEFT/RTGS UTR नं. ______ दिनांक ______।"
    )

# --- TAB 4: WITNESSES ---
# --- TAB 4: WITNESSES ---
with tab4:
    witnesses = []
    for i in range(2):
        st.markdown(f"#### Witness {i+1} (गवाह {i+1})")
        c1, c2 = st.columns(2)
        witnesses.append({
            "name": c1.text_input(f"Witness {i+1} Name", key=f"w_name_{i}"),
            "rel": c2.text_input(f"S/o, W/o, D/o", key=f"w_rel_{i}"),
            "addr": c1.text_input(f"Address", key=f"w_addr_{i}"),
            "aadhaar": c2.text_input(f"Aadhaar No.", key=f"w_aad_{i}"),
        })

# --- TAB 5: PREVIEW & EXPORT ---
with tab5:
    st.info("Fill in the details across Tabs 1–4, then click **Generate & Download Sale Deed (.docx)** below.")
    if st.button("Generate & Download Sale Deed (.docx)", type="primary"):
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
            "circle_ref": circle_ref,
            "awas_vikas": awas_vikas,
            "payment_breakdown": payment_breakdown,
            "witnesses": witnesses,
        }
        docx_file = build_docx(payload)
        st.success("Sale Deed generated successfully!")
        st.download_button(
            label="📥 Download Sale Deed (.docx)",
            data=docx_file,
            file_name=f"Sale_Deed_{khasra}_{exec_date.strftime('%Y%m%d')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )