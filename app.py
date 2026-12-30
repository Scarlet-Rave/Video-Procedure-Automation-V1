import os
import json
import re
import tempfile
from time import monotonic, sleep
from twelvelabs import TwelveLabs
from twelvelabs.types import AnalyzePromptV2, VideoContext_AssetId
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
import httpx
import streamlit as st

# =========================
# 🖥 Streamlit Layout & Config
# =========================
st.set_page_config(page_title="📊 Video-to-Procedure Automation", layout="centered")
st.title("📊 Automated Video-to-Procedure Documentation")
st.markdown(
    "Upload your instructional video and automatically extract procedural steps "
    "into both a **Word document** and a **PowerPoint presentation** in **Malay**."
)

# Collapsible Important Notes
with st.expander("⚠️ Important Notes"):
    st.markdown(
        "- The PowerPoint template should be empty to avoid layout conflicts.\n"
        "- Ensure your video has a resolution of **360p or higher**.\n"
        "- Processing time increases with video length and number of slides.\n"
    )

# -------------------- Upload Section --------------------
uploaded_file = st.file_uploader("📂 Upload Source Video", type=["mp4", "mov", "avi", "mkv"])
pptx_template = st.file_uploader("📁 Upload PowerPoint Template (.pptx)", type=["pptx"])
output_name_input = st.text_input("✏️ Output filename (without .docx/.pptx)", value="procedure_document")

# -------------------- TwelveLabs Setup --------------------
# ✅ Securely load API key from Streamlit Secrets
API_KEY = st.secrets["TWELVE_API_KEY"]

http_client = httpx.Client(verify=False, timeout=httpx.Timeout(300.0))
client = TwelveLabs(api_key=API_KEY, httpx_client=http_client)

# -------------------- Session State --------------------
if "progress" not in st.session_state: st.session_state.progress = 0
if "status" not in st.session_state: st.session_state.status = "⏳ Waiting to start..."
if "doc_ready" not in st.session_state: st.session_state.doc_ready = False
if "ppt_ready" not in st.session_state: st.session_state.ppt_ready = False
if "doc_path" not in st.session_state: st.session_state.doc_path = None
if "ppt_path" not in st.session_state: st.session_state.ppt_path = None

# -------------------- Progress Bar (hidden initially) --------------------
progress_bar = None
progress_text = None

def update_progress(value, message=""):
    if progress_bar and progress_text:
        st.session_state.progress = value
        st.session_state.status = message
        progress_bar.progress(value)
        progress_text.text(f"{value}% - {message}")
        sleep(0.05)

# =========================
# 🔹 TwelveLabs Video Processing Functions
# =========================
MODEL_NAME = "pegasus1.6"

def upload_video(video_path):
    update_progress(20, "📤 Uploading video...")
    with open(video_path, "rb") as f:
        asset = client.assets.create(
            method="direct",
            file=(os.path.basename(video_path), f),
            request_options={"timeout_in_seconds": 300},
        )

    # TwelveLabs needs some time to prepare the video before it can be analysed.
    update_progress(40, "⏳ Preparing video...")
    deadline = monotonic() + 900
    while asset.status != "ready":
        if asset.status == "failed":
            raise RuntimeError("TwelveLabs could not read this video. Please try another file.")
        if monotonic() > deadline:
            raise RuntimeError("TwelveLabs took too long to prepare the video. Please try again later.")
        sleep(5)
        asset = client.assets.retrieve(asset.id)
    update_progress(60, "🎯 Video is ready")
    return asset.id

def analyze_video(asset_id, prompt):
    return client.analyze(
        model_name=MODEL_NAME,
        video=VideoContext_AssetId(asset_id=asset_id),
        prompt_v_2=AnalyzePromptV2(input_text=prompt),
    )

def ask_for_steps_json(asset_id):
    update_progress(70, "🔍 Extracting procedural steps (in Malay)...")
    prompt = (
        "You will output STRICT JSON only (no extra text). "
        "Extract the *procedural steps* shown in this video and write everything in **Bahasa Melayu (Malay language)**. "
        "Return a JSON array where each item is an object with these keys:\n"
        "  step (int), title (short string in Malay), start_time (seconds float), end_time (seconds float), "
        "  description (short paragraph in Malay), tools (array of Malay strings, optional)\n"
        "Do not include commentary or explanation — ONLY the JSON array.\n"
    )
    res = analyze_video(asset_id, prompt)
    text = getattr(res,"data",None) or getattr(res,"output",None) or str(res)
    m = re.search(r'(\[.*\])', text, flags=re.DOTALL)
    json_text = m.group(1) if m else text
    steps = json.loads(json_text)
    update_progress(85, f"📝 Extracted {len(steps)} procedural steps (Malay)")
    return steps

# =========================
# 🔹 Word Document Generation
# =========================
def write_docx(steps, out_path):
    update_progress(90, "🖋 Writing Word document...")
    doc = Document()
    doc.add_heading("Langkah Prosedur Diperoleh daripada Video", level=1)
    for i,s in enumerate(steps):
        stepnum = s.get("step",i+1)
        title = s.get("title", f"Langkah {stepnum}")
        start = s.get("start_time","")
        end = s.get("end_time","")
        desc = s.get("description","")
        tools = s.get("tools",[])
        doc.add_heading(f"Langkah {stepnum}: {title}", level=2)
        doc.add_paragraph(f"⏱ Masa: {start} — {end} saat")
        doc.add_paragraph(f"📝 {desc}")
        if tools:
            doc.add_paragraph("🧰 Alat / komponen: "+", ".join(tools))
    doc.save(out_path)
    update_progress(95, "✅ Word document ready")
    return out_path

# =========================
# 🔹 Word → PowerPoint
# =========================
def add_slide(prs, title_text, desc_lines, use_first_slide=False):
    if use_first_slide:
        slide = prs.slides[0]
    else:
        slide_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]
        slide = prs.slides.add_slide(slide_layout)
    
    if slide.shapes.title:
        slide.shapes.title.text = title_text
    else:
        textbox = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(1))
        tf = textbox.text_frame
        tf.clear()
        p = tf.add_paragraph()
        p.text = title_text
        p.font.size = Pt(24)
        tf.word_wrap = True

    textbox = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5))
    tf = textbox.text_frame
    tf.clear()
    for line in desc_lines:
        p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(18)
    tf.word_wrap = True

def docx_to_pptx(docx_path, pptx_template_path, output_pptx_path):
    doc = Document(docx_path)
    prs = Presentation(pptx_template_path)

    current_step_title = ""
    current_step_desc = []
    first_slide_used = False

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        if text.startswith("Langkah "):
            if current_step_title:
                add_slide(prs, current_step_title, current_step_desc, use_first_slide=not first_slide_used)
                first_slide_used = True
            current_step_title = text
            current_step_desc = []
        else:
            current_step_desc.append(text)

    if current_step_title:
        add_slide(prs, current_step_title, current_step_desc, use_first_slide=not first_slide_used)

    prs.save(output_pptx_path)
    update_progress(100, "🎉 PowerPoint ready")

# =========================
# 🚀 Start Processing
# =========================
if uploaded_file and pptx_template and output_name_input:
    start = st.button("▶️ Start Processing")
else:
    st.info("⚠️ Please upload both video and template to proceed.")
    start = False

if start:
    progress_bar = st.progress(0)
    progress_text = st.empty()

    temp_dir = tempfile.mkdtemp()
    video_path = os.path.join(temp_dir, uploaded_file.name)
    with open(video_path, "wb") as f:
        f.write(uploaded_file.read())

    base_name = output_name_input
    docx_filename = base_name + ".docx"
    pptx_filename = base_name + ".pptx"

    try:
        asset_id = upload_video(video_path)
        steps = ask_for_steps_json(asset_id)
        doc_path = os.path.join(temp_dir, docx_filename)
        write_docx(steps, out_path=doc_path)
        st.session_state.doc_ready = True
        st.session_state.doc_path = doc_path

        pptx_template_path = os.path.join(temp_dir, pptx_template.name)
        with open(pptx_template_path, "wb") as f:
            f.write(pptx_template.read())
        pptx_path = os.path.join(temp_dir, pptx_filename)
        docx_to_pptx(doc_path, pptx_template_path, pptx_path)
        st.session_state.ppt_ready = True
        st.session_state.ppt_path = pptx_path

    except Exception as e:
        st.error(f"❌ An error occurred: {e}")

# =========================
# 📥 Download Buttons
# =========================
if st.session_state.get("doc_ready") and st.session_state.get("doc_path"):
    with open(st.session_state.doc_path, "rb") as f:
        st.download_button("📥 Download Word Document", f, file_name=os.path.basename(st.session_state.doc_path))

if st.session_state.get("ppt_ready") and st.session_state.get("ppt_path"):
    with open(st.session_state.ppt_path, "rb") as f:
        st.download_button("📥 Download PowerPoint", f, file_name=os.path.basename(st.session_state.ppt_path))
