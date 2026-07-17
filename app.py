import streamlit as st
from docx import Document
from docx.shared import Inches
import tempfile
import os

st.set_page_config(page_title="AI Watermark Studio", layout="centered")

st.title("📄 AI Watermark Studio")
st.write("Add Text or Logo Watermark to Word Documents")

os.makedirs("outputs", exist_ok=True)

uploaded_file = st.file_uploader(
    "Upload Word Document (.docx)",
    type=["docx"]
)

if uploaded_file:

    watermark_type = st.radio(
        "Watermark Type",
        ["Text", "Logo"]
    )

    if watermark_type == "Text":
        watermark_text = st.text_input(
            "Enter Watermark",
            value="CONFIDENTIAL"
        )
    else:
        logo_file = st.file_uploader(
            "Upload Logo",
            type=["png", "jpg", "jpeg"]
        )

    position = st.selectbox(
        "Position",
        ["Header", "Footer"]
    )

    if st.button("Apply Watermark"):

        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
                tmp.write(uploaded_file.getbuffer())
                temp_path = tmp.name

            doc = Document(temp_path)

            for section in doc.sections:

                if position == "Header":
                    paragraph = section.header.paragraphs[0]
                else:
                    paragraph = section.footer.paragraphs[0]

                if watermark_type == "Text":
                    run = paragraph.add_run(f"   {watermark_text}")
                    run.bold = True

                else:
                    if logo_file is None:
                        st.error("Please upload a logo.")
                        st.stop()

                    with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as logo_tmp:
                        logo_tmp.write(logo_file.getbuffer())
                        logo_path = logo_tmp.name

                    run = paragraph.add_run()
                    run.add_picture(logo_path, width=Inches(1.2))

            output_file = "outputs/watermarked_document.docx"
            doc.save(output_file)

            st.success("✅ Watermark Added Successfully!")

            with open(output_file, "rb") as f:
                st.download_button(
                    "⬇️ Download Watermarked Document",
                    data=f,
                    file_name="watermarked_document.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

        except Exception as e:
            st.error(f"Error: {e}")
