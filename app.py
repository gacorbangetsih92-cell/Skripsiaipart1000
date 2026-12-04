import streamlit as st
import tempfile
from pathlib import Path

from formatter import format_document
from pdf_engine import convert_to_pdf


st.set_page_config(
    page_title="SkripsiRapi AI",
    page_icon="📚",
    layout="centered"
)

st.title("📚 SkripsiRapi AI")
st.write(
    "Upload Word mentah Anda. "
    "Sistem akan merapikan dokumen secara otomatis."
)

uploaded_file = st.file_uploader(
    "Upload dokumen skripsi",
    type=["docx"]
)

st.subheader("Pengaturan format")

font = st.selectbox(
    "Jenis font",
    ["Times New Roman", "Arial"]
)

font_size = st.selectbox(
    "Ukuran font",
    [12, 11]
)

spacing = st.selectbox(
    "Spasi",
    [1.5, 2.0, 1.0]
)

st.caption(
    "Preset awal contoh: A4, margin kiri 4 cm, "
    "kanan 3 cm, atas 3 cm, bawah 3 cm."
)

if uploaded_file:
    if uploaded_file.size > 20 * 1024 * 1024:
        st.error("Ukuran file maksimal 20 MB.")
    elif st.button("PROSES SKRIPSI SEKARANG"):
        try:
            with st.spinner("Memproses dokumen..."):
                with tempfile.TemporaryDirectory() as temp:
                    folder = Path(temp)

                    input_path = folder / "input.docx"
                    output_path = folder / "SkripsiRapi.docx"

                    input_path.write_bytes(
                        uploaded_file.getvalue()
                    )

                    format_document(
                        str(input_path),
                        str(output_path),
                        font=font,
                        font_size=font_size,
                        spacing=spacing
                    )

                    pdf_path = convert_to_pdf(
                        output_path,
                        folder
                    )

                    docx_data = output_path.read_bytes()
                    pdf_data = pdf_path.read_bytes()

            st.success("Dokumen selesai diproses!")

            st.download_button(
                "⬇️ Download Word",
                data=docx_data,
                file_name="SkripsiRapi.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

            st.download_button(
                "⬇️ Download PDF",
                data=pdf_data,
                file_name="SkripsiRapi.pdf",
                mime="application/pdf"
            )

        except Exception as error:
            st.error("Proses gagal: " + str(error))
          
