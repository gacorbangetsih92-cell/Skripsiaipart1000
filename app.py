import tempfile
from pathlib import Path

import streamlit as st

from formatter import format_document
from pdf_engine import convert_to_pdf

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

st.set_page_config(page_title="SkripsiRapi AI", page_icon="📚", layout="centered")

st.title("📚 SkripsiRapi AI")
st.write("Upload Word mentah Anda. Sistem akan merapikan dokumen secara otomatis.")

uploaded_file = st.file_uploader("Upload dokumen skripsi", type=["docx"])

st.subheader("Pengaturan format")
col1, col2, col3 = st.columns(3)
font = col1.selectbox("Jenis font", ["Times New Roman", "Arial"])
font_size = col2.selectbox("Ukuran font", [12, 11])
spacing = col3.selectbox("Spasi", [1.5, 2.0, 1.0])

with st.expander("Margin halaman (cm)"):
    m1, m2, m3, m4 = st.columns(4)
    margins = {
        "left": m1.number_input("Kiri", 1.0, 6.0, 4.0, 0.5),
        "right": m2.number_input("Kanan", 1.0, 6.0, 3.0, 0.5),
        "top": m3.number_input("Atas", 1.0, 6.0, 3.0, 0.5),
        "bottom": m4.number_input("Bawah", 1.0, 6.0, 3.0, 0.5),
    }
    st.caption("Ukuran kertas A4. Sesuaikan dengan panduan kampus Anda.")

# Hasil disimpan di session_state supaya tombol download kedua
# tidak hilang saat Streamlit menjalankan ulang halaman.
if "result" not in st.session_state:
    st.session_state.result = None

if uploaded_file:
    file_id = (uploaded_file.name, uploaded_file.size)
    if st.session_state.get("file_id") != file_id:
        st.session_state.file_id = file_id
        st.session_state.result = None

    if uploaded_file.size > 20 * 1024 * 1024:
        st.error("Ukuran file maksimal 20 MB.")
    elif st.button("PROSES SKRIPSI SEKARANG"):
        try:
            with st.spinner("Memproses dokumen..."):
                with tempfile.TemporaryDirectory() as temp:
                    folder = Path(temp)
                    input_path = folder / "input.docx"
                    output_path = folder / "SkripsiRapi.docx"
                    input_path.write_bytes(uploaded_file.getvalue())

                    report = format_document(
                        str(input_path), str(output_path),
                        font=font, font_size=font_size,
                        spacing=spacing, margins=margins,
                    )
                    docx_data = output_path.read_bytes()

                    pdf_data, pdf_error = None, None
                    try:
                        pdf_path = convert_to_pdf(output_path, folder)
                        pdf_data = Path(pdf_path).read_bytes()
                    except Exception as e:  # Word tetap bisa diunduh
                        pdf_error = str(e)

            st.session_state.result = {
                "docx": docx_data, "pdf": pdf_data,
                "pdf_error": pdf_error, "report": report,
            }
        except Exception as error:
            st.session_state.result = None
            st.error("Proses gagal: " + str(error))

result = st.session_state.result
if result:
    st.success("Dokumen selesai diproses!")

    st.download_button("⬇️ Download Word", data=result["docx"],
                       file_name="SkripsiRapi.docx", mime=DOCX_MIME)
    if result["pdf"]:
        st.download_button("⬇️ Download PDF", data=result["pdf"],
                           file_name="SkripsiRapi.pdf", mime="application/pdf")
    elif result["pdf_error"]:
        st.warning("PDF gagal dibuat, tapi file Word tetap tersedia: " + result["pdf_error"])

    st.info(
        "Daftar isi dibuat otomatis. Saat membuka file Word, klik **Yes/Ya** jika diminta "
        "memperbarui field, supaya nomor halaman daftar isi terisi. "
        "Jika perlu PDF dengan daftar isi lengkap, perbarui di Word lalu Save As PDF."
    )

    rep = result["report"]
    if rep["warnings"]:
        with st.expander(f"⚠️ Perlu dicek manual ({len(rep['warnings'])})", expanded=True):
            for w in rep["warnings"]:
                st.write("• " + w)
    with st.expander("✅ Yang sudah dirapikan"):
        for f in rep["fixed"]:
            st.write("• " + f)
