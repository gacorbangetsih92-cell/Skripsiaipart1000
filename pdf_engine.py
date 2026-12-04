import subprocess
from pathlib import Path


def convert_to_pdf(docx_path, output_dir):
    docx_path = Path(docx_path)
    output_dir = Path(output_dir)

    result = subprocess.run(
        [
            "libreoffice",
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(output_dir),
            str(docx_path)
        ],
        capture_output=True,
        text=True,
        timeout=120
    )

    pdf_path = output_dir / (docx_path.stem + ".pdf")

    if result.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(
            "Konversi PDF gagal: " + result.stderr
        )

    return pdf_path
  
