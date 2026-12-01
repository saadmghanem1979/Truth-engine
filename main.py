import streamlit as st
from google import genai
from google.genai import types, errors
import time
import requests
import base64
from pathlib import Path
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
import io

# 1. إعدادات الصفحة (يجب أن تكون في السطر الأول)
st.set_page_config(page_title="محرك البحث عن الحقيقة", page_icon="⚖️", layout="centered", initial_sidebar_state="collapsed")

# 2. تصميم CSS فاخر (Typography وزخارف بصرية)
st.markdown("""
    <style>
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] { display: none; }
    @import url('https://fonts.googleapis.com/css2?family=Amiri:wght@400;700&family=Tajawal:wght@400;500;700&display=swap');
    
    /* إعدادات الخلفية والخطوط الأساسية */
    html, body, [class*="css"] {
        font-family: 'Tajawal', sans-serif !important;
        direction: rtl;
        text-align: right;
    }
    
    /* العناوين بخط أميري للمسة كلاسيكية فخمة */
    h1, h2, h3 {
        font-family: 'Amiri', serif !important;
        color: #b8860b !important; /* لون ذهبي داكن */
    }
    
    /* تنسيق الزر الرئيسي */
    .stButton>button {
        background: linear-gradient(135deg, #1e3a8a, #3b82f6);
        color: white;
        border-radius: 8px;
        padding: 10px 24px;
        font-size: 18px;
        font-weight: bold;
        font-family: 'Tajawal', sans-serif;
        border: 1px solid #b8860b;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        transition: 0.3s;
        width: 100%;
    }
    .stButton>button:hover {
        background: linear-gradient(135deg, #b8860b, #daa520);
        color: white;
        transform: translateY(-2px);
        border-color: #fff;
    }
    
    /* تنسيق صندوق الإدخال */
    .stTextArea textarea {
        background-color: #f8f9fa;
        border: 2px solid #bdc3c7;
        border-radius: 10px;
        font-size: 18px;
    }
    .stTextArea textarea:focus {
        border-color: #b8860b;
        box-shadow: 0 0 5px rgba(184, 134, 11, 0.5);
    }

    /* ===== الغلاف (Hero) ===== */
    .block-container { max-width: 900px; padding-top: 4rem; }
    .hero {
        background-color: #0b1f4d;
        background-image:
            linear-gradient(180deg, rgba(11,31,77,0.55), rgba(11,31,77,0.95)),
            url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='80' height='80' viewBox='0 0 80 80'%3E%3Cg fill='none' stroke='%23b8860b' stroke-opacity='0.35' stroke-width='1'%3E%3Crect x='20' y='20' width='40' height='40'/%3E%3Crect x='20' y='20' width='40' height='40' transform='rotate(45 40 40)'/%3E%3Ccircle cx='40' cy='40' r='6'/%3E%3C/g%3E%3C/svg%3E");
        border: 2px solid #b8860b;
        border-radius: 18px;
        padding: 28px 20px 24px 20px;
        text-align: center;
        box-shadow: 0 6px 18px rgba(0,0,0,0.25);
        margin-bottom: 18px;
    }
    .hero img {
        width: 100%; max-width: 380px; height: auto;
        border-radius: 14px; border: 1px solid #b8860b;
        box-shadow: 0 0 22px rgba(218,165,32,0.35);
    }
    .hero h1 {
        font-family: 'Amiri', serif !important;
        color: #f3d27a !important;
        font-size: 2.6rem; margin: 14px 0 4px 0; padding: 0; line-height: 1.3;
    }
    .hero .author {
        color: #ffffff; font-size: 1.3rem; font-weight: 700;
        font-family: 'Amiri', serif; margin: 0 0 6px 0;
    }
    .hero .author span { color: #daa520; }
    .hero .tagline { color: #cbd5e1; font-size: 1.05rem; margin: 0; }

    .stButton>button p, .stButton>button span, [data-testid="stBaseButton-secondary"] p { color: #ffffff !important; }
    [data-testid="stButton"] { width: 100%; }
    [data-testid="stButton"] button { width: 100%; }

    /* ===== الموبايل ===== */
    @media (max-width: 640px) {
        .block-container { padding-left: 0.8rem; padding-right: 0.8rem; padding-top: 3.5rem; }
        .hero { padding: 18px 12px 16px 12px; border-radius: 14px; }
        .hero img { max-width: 78%; }
        .hero h1 { font-size: 1.7rem; }
        .hero .author { font-size: 1.1rem; }
        .hero .tagline { font-size: 0.95rem; }
        .stButton>button { font-size: 16px; padding: 10px 12px; }
        .stTextArea textarea { font-size: 16px; }
    }
    </style>
""", unsafe_allow_html=True)

# 3. إعداد الذكاء الاصطناعي
API_KEY = st.secrets["GOOGLE_API_KEY"]
client = genai.Client(api_key=API_KEY, http_options=types.HttpOptions(timeout=90000))  # 90 ثانية كحد أقصى

# سلسلة النماذج: كل نموذج Gemini له حصة يومية مستقلة، وبعدها Groq كاحتياطي أخير
GEMINI_MODELS = ["gemini-3.8-flash", "gemini-3.6-flash", "gemini-4-hydrogen", "gemini-3.5-flash-lite"]
GROQ_MODEL = "openai/gpt-oss-120b"
MAX_OUTPUT_TOKENS = 5000   # حد Groq المجاني 8000 توكن/دقيقة، فلازم الرد يفضل أقل من كده
MAX_PER_SESSION = 5      # عدد التحليلات المسموح لكل زائر
WINDOW_SECONDS = 600     # خلال كم ثانية (10 دقائق)

system_prompt = """أنت محرك بحث عن الحقيقة متخصص في تحليل الشبهات المتعلقة بالإسلام.
لا تفترض النتيجة مسبقاً، بل اتبع الخطوات الـ 11 بصرامة:
1. تحديد الدعوى. 2. أقوى صياغة للاعتراض. 3. تحليل الافتراضات. 4. بناء خريطة الحجة.
5. جمع الأدلة المتاحة. 6. نقد المصادر. 7. التقييم الأولي. 8. الهجوم. 9. الدفاع. 10. الهجوم المضاد. 11. التقييم النهائي.

ممنوع اختلاق أي مصدر. مسموح لك تماماً بقول "لا نعرف" أو "الأدلة غير كافية" عند الحاجة.
"""


class QuotaExhausted(Exception):
    pass

class ServiceBusy(Exception):
    pass

def _groq_key():
    try:
        return st.secrets.get("GROQ_API_KEY", "")
    except Exception:
        return ""

def _call_groq(question):
    """Groq عبر واجهة OpenAI المتوافقة. يرفع errors.APIError-like عند 429 عبر RuntimeError برقم الكود."""
    r = requests.post(
        "https://api.groq.com/openai/v1/chat/completions",
        headers={"Authorization": f"Bearer {_groq_key()}"},
        json={
            "model": GROQ_MODEL,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": f"الشبهة المطلوب تحليلها:\n{question}"},
            ],
            "max_completion_tokens": MAX_OUTPUT_TOKENS,
            "reasoning_effort": "low",
        },
        timeout=90,
    )
    if r.status_code != 200:
        raise RuntimeError(f"groq:{r.status_code}")
    return r.json()["choices"][0]["message"]["content"]

@st.cache_data(ttl=86400, show_spinner=False, max_entries=500)
def analyze(question: str):
    """يحلل السؤال بسلسلة نماذج. الأسئلة المتكررة تُخزَّن 24 ساعة ولا تستهلك من الحصة. الأخطاء لا تُخزَّن."""
    quota_hit = False
    for name in GEMINI_MODELS:
        try:
            resp = client.models.generate_content(
                model=name,
                contents=f"الشبهة المطلوب تحليلها:\n{question}",
                config=types.GenerateContentConfig(system_instruction=system_prompt),
            )
            if resp.text:
                return resp.text, name
        except errors.APIError as e:
            if e.code == 429:
                quota_hit = True
            continue  # أي خطأ في نموذج: جرب اللي بعده
        except Exception:
            continue
    if _groq_key():
        try:
            text = _call_groq(question)
            if text:
                return text, GROQ_MODEL + " (Groq)"
        except RuntimeError as e:
            if str(e).endswith(":429"):
                quota_hit = True
        except Exception:
            pass
    if quota_hit:
        raise QuotaExhausted()
    raise ServiceBusy()

# دالة إنشاء ملف الوورد في الذاكرة
def generate_word_doc(query, text):
    doc = docx.Document()
    
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(12)

    title = doc.add_heading('تقرير محرك البحث عن الحقيقة 🔎', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    p_query = doc.add_paragraph()
    p_query.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p_query.add_run(f"الشبهة: {query}")
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor(192, 57, 43)
    
    doc.add_paragraph('_' * 50).alignment = WD_ALIGN_PARAGRAPH.CENTER

    lines = text.split('\n')
    for line in lines:
        line = line.strip()
        if not line: continue
        
        if line.startswith('### '):
            p = doc.add_heading(line.replace('### ', ''), level=3)
        elif line.startswith('## '):
            p = doc.add_heading(line.replace('## ', ''), level=2)
        elif line.startswith('# '):
            p = doc.add_heading(line.replace('# ', ''), level=1)
        else:
            p = doc.add_paragraph()
            if line.startswith('- ') or line.startswith('* '):
                line = line.replace('- ', '• ').replace('* ', '• ', 1)
            
            parts = line.split('**')
            for i, part in enumerate(parts):
                run = p.add_run(part)
                if i % 2 != 0: run.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # حفظ الملف في الذاكرة المؤقتة لتحميله مباشرة عبر المتصفح
    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    return doc_io

# 5. الواجهة الرئيسية
def _logo_b64():
    try:
        return base64.b64encode((Path(__file__).parent / "logo.jpg.jpeg").read_bytes()).decode()
    except Exception:
        return ""

_logo = _logo_b64()
_img = f'<img src="data:image/jpeg;base64,{_logo}" alt="شعار محرك البحث عن الحقيقة">' if _logo else ""
st.markdown(
    f"""
    <div class="hero">
        {_img}
        <h1>⚖️ محرك البحث عن الحقيقة</h1>
        <p class="author"><span>✦</span> دكتور سعد غانم <span>✦</span></p>
        <p class="tagline">🧠 نظام ذكاء اصطناعي للتحليل المنهجي الدقيق</p>
    </div>
    """,
    unsafe_allow_html=True,
)

st.caption("📚 المكتبة المعرفية (الكتب والمصادر) قيد الإنشاء وستُضاف قريباً.")
st.write("أدخل الشبهة أو السؤال الذي تود تحليله منهجياً في الصندوق أدناه:")
user_input = st.text_area("الشبهة / السؤال:", height=100, placeholder="اكتب الشبهة هنا...")

if st.button("🚀 بدء التحليل المنهجي"):
    question = " ".join(user_input.split())
    now = time.time()
    recent = [t for t in st.session_state.get("calls", []) if now - t < WINDOW_SECONDS]
    st.session_state["calls"] = recent

    if not question:
        st.warning("⚠️ يرجى إدخال الشبهة أولاً قبل الضغط على زر التحليل.")
    elif len(question) > 3000:
        st.warning("⚠️ النص طويل جداً. يرجى اختصاره إلى أقل من 3000 حرف.")
    elif len(recent) >= MAX_PER_SESSION:
        wait_min = int((WINDOW_SECONDS - (now - min(recent))) / 60) + 1
        st.warning(f"⏳ وصلت للحد المسموح ({MAX_PER_SESSION} تحليلات كل 10 دقائق). حاول بعد {wait_min} دقيقة تقريباً.")
    else:
        try:
            with st.spinner("جاري التحليل المنهجي بخطواته الـ 11... قد يستغرق دقيقة ⏳"):
                text, used_model = analyze(question)
            st.session_state["calls"].append(now)

            st.session_state["result"] = {
                "question": question,
                "text": text,
                "model": used_model,
                "docx": generate_word_doc(question, text).getvalue(),
            }
        except QuotaExhausted:
            st.error("⚠️ الحصة المجانية للخدمة انتهت لهذا اليوم. حاول مرة أخرى لاحقاً (تتجدد الحصة يومياً).")
        except ServiceBusy:
            st.error("⚠️ الخدمة مشغولة حالياً. حاول مرة أخرى بعد دقيقة.")
        except Exception as e:
            st.error("⚠️ حدث خطأ غير متوقع أثناء الاتصال. حاول مرة أخرى بعد قليل.")
            with st.expander("تفاصيل فنية"):
                st.code(type(e).__name__ + ": " + str(e)[:300])

# عرض آخر نتيجة من session_state حتى لا تختفي عند الضغط على زر التحميل
res = st.session_state.get("result")
if res:
    st.success("✅ اكتمل التحليل")
    st.caption(f"النموذج الذي أجاب: {res['model']}")
    st.info("ℹ️ هذه النسخة التجريبية تعتمد على معرفة النموذج فقط ولا تبحث في مصادر حية بعد. تحقق من أي اقتباس أو مرجع قبل الاعتماد عليه.")
    st.download_button(
        label="💾 حفظ التقرير كملف Word احترافي",
        data=res["docx"],
        file_name="Truth_Report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        key="dl_word",
    )
    st.markdown("---")
    st.markdown(res["text"])
