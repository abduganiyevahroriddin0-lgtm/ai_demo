import io
import time
import openpyxl
import streamlit as st
from docx import Document
from google import genai

API_KEY = st.secrets["API_KEY"]

st.set_page_config(page_title="Zavod AI Portal (Demo)", page_icon="🏭", layout="wide")

# Yon panel (IT va rahbariyat uchun ma'lumot)
with st.sidebar:
    st.title("⚙️ Tizim holati")
    st.success("Prototip: Faol")
    st.info(
        "Arxitektura eslatmasi (IT uchun):\n\n"
        "- Hozirgi sinov: Demo API (test ma'lumotlar)\n"
        "- Real tizim: Yopiq GPU server (vLLM / Ollama)\n"
        "- Integratsiya: SAP OData (Read-Only) + Active Directory"
    )
    vazifa_turi = st.selectbox(
        "Hisobot turini tanlang:",
        [
            "Kunlik umumiy hisobot va asosiy xulosalar",
            "Nuqsonlar va muammoli nuqtalar tahlili",
            "Smenalar bo'yicha samaradorlik taqqoslash",
            "Boshqa (o'zim yozaman)",
        ],
    )
    if vazifa_turi == "Boshqa (o'zim yozaman)":
        buyruq = st.text_area("AI ga vazifani yozing:", "Jadval bo'yicha qisqa tahlil yozib ber")
    else:
        buyruq = vazifa_turi

# Asosiy oyna
st.title("🏭 Korporativ AI Tahlil va Hisobot Portali")
st.caption("SAP / Excel hisobotlarini avtomatik tahlil qilish va Word hujjat shakllantirish tizimi (Demo)")

yuklangan_fayl = st.file_uploader("1. Excel faylni yuklang (.xlsx)", type=["xlsx"])

if yuklangan_fayl is not None:
    wb = openpyxl.load_workbook(yuklangan_fayl, data_only=True)
    sheet = wb.active

    qatorlar = [
        [("" if k is None else k) for k in q]
        for q in sheet.iter_rows(values_only=True)
        if any(q)
    ]

    if qatorlar:
        sarlavha = [str(u) if u != "" else f"Ustun_{i+1}" for i, u in enumerate(qatorlar[0])]
        jadval_ro_yxati = [dict(zip(sarlavha, q)) for q in qatorlar[1:]]

        st.subheader("📊 Yuklangan jadval ko'rinishi")
        st.dataframe(jadval_ro_yxati if jadval_ro_yxati else qatorlar, use_container_width=True)

        jadval_matni = "\n".join(" | ".join(str(k) for k in q) for q in qatorlar)

        if st.button("🚀 AI Tahlil va Word Hisobot Yaratish", type="primary"):
            with st.spinner("AI ma'lumotlarni tahlil qilmoqda..."):
                try:
                    prompt = (
                        f"Sen zavod tahlilchisisiz. Quyidagi jadvalni tahlil qilib, rahbariyat uchun "
                        f"o'zbek tilida aniq, raqamlarga asoslangan hisobot yoz.\n"
                        f"Vazifa: {buyruq}\n\n"
                        f"Jadval:\n{jadval_matni}"
                    )

                    client = genai.Client(api_key=API_KEY)
                    try:
                        javob = client.models.generate_content(
                            model="gemini-3.5-flash-lite",
                            contents=prompt,
                        )
                    except Exception:
                        time.sleep(2)
                        javob = client.models.generate_content(
                            model="gemini-3.5-flash",
                            contents=prompt,
                        )

                    st.subheader("📝 AI Tahlil Natijasi")
                    st.markdown(javob.text)

                    # Word faylni xotirada yaratish
                    doc = Document()
                    doc.add_heading("Korporativ AI Tahlil Hisoboti", level=1)
                    doc.add_paragraph(f"Manba fayl: {yuklangan_fayl.name}")
                    doc.add_paragraph(f"Vazifa: {buyruq}")
                    doc.add_heading("Tahlil va xulosalar:", level=2)
                    doc.add_paragraph(javob.text)

                    bufer = io.BytesIO()
                    doc.save(bufer)
                    bufer.seek(0)

                    st.download_button(
                        label="📥 Tayyor Word Hisobotni Yuklab Olish (.docx)",
                        data=bufer,
                        file_name="AI_Tayyor_Hisobot.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )

                except Exception as e:
                    st.error(f"Xatolik yuz berdi: {e}")
else:
    st.info("Boshlash uchun yuqoridagi maydonga test_hisobot.xlsx yoki boshqa test Excel faylini tashlang.")