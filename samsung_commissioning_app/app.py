import io
import os
import re
import shutil
import subprocess
import tempfile
from datetime import date

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
import streamlit as st

st.set_page_config(
    page_title="Samsung CAC/RAC Commissioning Report Generator",
    page_icon="❄️",
    layout="wide",
)


def set_paragraph_text_preserve_style(paragraph, new_text, font_name=None, font_size_pt=9.0, bold=False, underline=False):
    """Replace paragraph text while preserving run font properties."""
    if paragraph.runs:
        first_run = paragraph.runs[0]
        f_name = font_name or first_run.font.name
        f_size = Pt(font_size_pt) if font_size_pt else first_run.font.size
        for run in paragraph.runs:
            run.text = ""
        paragraph.runs[0].text = new_text
        if f_name:
            paragraph.runs[0].font.name = f_name
        if f_size:
            paragraph.runs[0].font.size = f_size
        paragraph.runs[0].bold = bold
        paragraph.runs[0].underline = underline
    else:
        run = paragraph.add_run(new_text)
        if font_name:
            run.font.name = font_name
        if font_size_pt:
            run.font.size = Pt(font_size_pt)
        run.bold = bold
        run.underline = underline


def populate_commissioning_docx(
    template_bytes: bytes,
    system_id: str,
    report_date_str: str,
    outdoor_units: list[dict],
    indoor_units: list[dict],
) -> bytes:
    """Populate the Samsung CAC/RAC Commissioning Report DOCX template."""
    doc = docx.Document(io.BytesIO(template_bytes))
    table = doc.tables[0]

    # 1. Update System Name/ID (Cell 2, 5 -> Paragraph 1)
    sys_cell = table.cell(2, 5)
    set_paragraph_text_preserve_style(
        sys_cell.paragraphs[1],
        f"System Name/ID : {system_id}",
        font_size_pt=9.0,
    )

    # 2. Update all three dates from single date input
    # Date 1: Commissioning Reference -> Date Commissioned (Cell 1, 9 -> Paragraph 2)
    comm_cell = table.cell(1, 9)
    set_paragraph_text_preserve_style(
        comm_cell.paragraphs[2],
        f"Date Commissioned\t: {report_date_str}",
        font_size_pt=9.0,
    )

    # Date 2: Pressure Test -> Date completed (Cell 3, 9 -> Paragraph 2)
    ptest_cell = table.cell(3, 9)
    set_paragraph_text_preserve_style(
        ptest_cell.paragraphs[2],
        f"Date completed : {report_date_str}",
        font_size_pt=9.0,
    )

    # Date 3: Vacuum Information -> Date completed (Cell 3, 10 -> Paragraph 2)
    vac_cell = table.cell(3, 10)
    set_paragraph_text_preserve_style(
        vac_cell.paragraphs[2],
        f"Date completed\t: {report_date_str}",
        font_size_pt=9.0,
    )

    # 3. Populate Outdoor Units (Rows 7 to 20 -> 14 rows max)
    for idx in range(14):
        row_idx = 7 + idx
        unit_id = outdoor_units[idx]["unit_id"] if idx < len(outdoor_units) else ""
        model = outdoor_units[idx]["model"] if idx < len(outdoor_units) else ""
        serial = outdoor_units[idx]["serial"] if idx < len(outdoor_units) else ""

        # Unit ID (col 1)
        p_uid = table.cell(row_idx, 1).paragraphs[0]
        p_uid.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_uid, unit_id, font_name="Times New Roman", font_size_pt=8.0)

        # Model Number (col 2)
        p_mod = table.cell(row_idx, 2).paragraphs[0]
        p_mod.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_mod, model, font_name="Times New Roman", font_size_pt=8.0)

        # Serial Number (col 3 - merged across 3..5)
        p_ser = table.cell(row_idx, 3).paragraphs[0]
        p_ser.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_ser, serial, font_name="Times New Roman", font_size_pt=8.0)

    # 4. Populate Indoor Units (Rows 7 to 20 -> 14 rows max)
    for idx in range(14):
        row_idx = 7 + idx
        unit_id = indoor_units[idx]["unit_id"] if idx < len(indoor_units) else ""
        model = indoor_units[idx]["model"] if idx < len(indoor_units) else ""
        serial = indoor_units[idx]["serial"] if idx < len(indoor_units) else ""

        # Unit ID (col 7)
        p_uid = table.cell(row_idx, 7).paragraphs[0]
        p_uid.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_uid, unit_id, font_name="Times New Roman", font_size_pt=8.0)

        # Model Number (col 8 - merged across 8..9)
        p_mod = table.cell(row_idx, 8).paragraphs[0]
        p_mod.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_mod, model, font_name="Times New Roman", font_size_pt=8.0)

        # Serial Number (col 10)
        p_ser = table.cell(row_idx, 10).paragraphs[0]
        p_ser.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_text_preserve_style(p_ser, serial, font_name="Times New Roman", font_size_pt=8.0)

    out_stream = io.BytesIO()
    doc.save(out_stream)
    return out_stream.getvalue()


def convert_docx_to_pdf(docx_bytes: bytes) -> bytes:
    """Convert DOCX bytes to PDF bytes using LibreOffice (Linux/macOS/Windows) or docx2pdf."""
    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = os.path.join(tmpdir, "report.docx")
        output_path = os.path.join(tmpdir, "report.pdf")
        with open(input_path, "wb") as f:
            f.write(docx_bytes)

        # Try LibreOffice / soffice first (works cross-platform & headless servers)
        soffice_cmd = shutil.which("libreoffice") or shutil.which("soffice")
        if soffice_cmd:
            result = subprocess.run(
                [soffice_cmd, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, input_path],
                capture_output=True,
                text=True,
            )
            if result.returncode == 0 and os.path.exists(output_path):
                with open(output_path, "rb") as f:
                    return f.read()

        # Fallback to docx2pdf (Windows/macOS with MS Word installed)
        try:
            from docx2pdf import convert

            convert(input_path, output_path)
            if os.path.exists(output_path):
                with open(output_path, "rb") as f:
                    return f.read()
        except Exception as exc:
            raise RuntimeError(
                "PDF conversion failed. Ensure LibreOffice (soffice) or Microsoft Word (docx2pdf) is installed."
            ) from exc

        raise RuntimeError("PDF conversion failed: no PDF converter produced an output file.")


def sanitize_filename(name: str) -> str:
    """Sanitize System ID for safe filesystem download filename."""
    cleaned = re.sub(r'[\\/*?:"<>|]', "_", name.strip())
    return cleaned if cleaned else "Commissioning_Report"


# --- UI Layout ---
st.title("❄️ Samsung CAC / RAC Commissioning Report Generator")
st.caption("Edit System ID, Commissioning/Test Dates, and Outdoor & Indoor Unit Model/Serial numbers, then export directly to PDF.")

with st.sidebar:
    st.header("1. Template File")
    uploaded_template = st.file_uploader(
        "Upload DOCX Template",
        type=["docx"],
        help="Upload 'CAC- RAC COMMISSIONING REPORT.docx' or keep the default file in the app folder.",
    )
    default_template_path = "CAC- RAC COMMISSIONING REPORT.docx"

    template_bytes = None
    if uploaded_template is not None:
        template_bytes = uploaded_template.read()
        st.success(f"Loaded uploaded template: {uploaded_template.name}")
    elif os.path.exists(default_template_path):
        with open(default_template_path, "rb") as f:
            template_bytes = f.read()
        st.info(f"Using local template: {default_template_path}")
    else:
        st.warning("Please upload 'CAC- RAC COMMISSIONING REPORT.docx' to proceed.")

st.subheader("2. System & Date Details")
col_sys, col_date = st.columns([2, 1])

with col_sys:
    system_id = st.text_input(
        "System Name / ID (also used as the downloaded PDF filename)",
        value="ZONE-3,VILLA-C101,PLOT-604",
        placeholder="e.g., ZONE-3,VILLA-C101,PLOT-604",
    )

with col_date:
    selected_date = st.date_input(
        "Commissioning & Test Completion Date (applies to all 3 dates)",
        value=date.today(),
        format="DD/MM/YYYY",
    )
    formatted_date = selected_date.strftime("%d/%m/%Y")
    st.caption(f"Will populate **{formatted_date}** in Date Commissioned, Pressure Test Date, and Vacuum Test Date.")

st.divider()
st.subheader("3. Equipment Details (Up to 14 Units Each)")

col_odu, col_idu = st.columns(2)

with col_odu:
    st.markdown("### Outdoor Units (ODU)")
    num_odu = st.number_input("Number of Outdoor Units", min_value=1, max_value=14, value=1, step=1, key="num_odu")
    outdoor_units = []
    for i in range(int(num_odu)):
        with st.container(border=True):
            st.markdown(f"**Outdoor Unit #{i + 1}**")
            c1, c2, c3 = st.columns([1, 2, 2])
            uid = c1.text_input("Unit ID", key=f"odu_uid_{i}", placeholder="Optional")
            mod = c2.text_input(
                "Model Number",
                value="AC054TXQLGC/ID" if i == 0 else "",
                key=f"odu_mod_{i}",
                placeholder="e.g., AC054TXQLGC/ID",
            )
            ser = c3.text_input(
                "Serial Number",
                value="BLUGP3CX900134M" if i == 0 else "",
                key=f"odu_ser_{i}",
                placeholder="e.g., BLUGP3CX900134M",
            )
            outdoor_units.append({"unit_id": uid.strip(), "model": mod.strip(), "serial": ser.strip()})

with col_idu:
    st.markdown("### Indoor Units (IDU)")
    num_idu = st.number_input("Number of Indoor Units", min_value=1, max_value=14, value=1, step=1, key="num_idu")
    indoor_units = []
    for i in range(int(num_idu)):
        with st.container(border=True):
            st.markdown(f"**Indoor Unit #{i + 1}**")
            c1, c2, c3 = st.columns([1, 2, 2])
            uid = c1.text_input("Unit ID", key=f"idu_uid_{i}", placeholder="Optional")
            mod = c2.text_input(
                "Model Number",
                value="ERV" if i == 0 else "",
                key=f"idu_mod_{i}",
                placeholder="e.g., ERV",
            )
            ser = c3.text_input(
                "Serial Number",
                value="89232411511130" if i == 0 else "",
                key=f"idu_ser_{i}",
                placeholder="e.g., 89232411511130",
            )
            indoor_units.append({"unit_id": uid.strip(), "model": mod.strip(), "serial": ser.strip()})

st.divider()

if st.button("Generate Commissioning Report PDF", type="primary", use_container_width=True, disabled=(template_bytes is None)):
    if not system_id.strip():
        st.error("Please enter a System Name / ID before generating the report.")
    else:
        with st.spinner("Updating document and converting to PDF..."):
            try:
                updated_docx = populate_commissioning_docx(
                    template_bytes=template_bytes,
                    system_id=system_id.strip(),
                    report_date_str=formatted_date,
                    outdoor_units=outdoor_units,
                    indoor_units=indoor_units,
                )
                pdf_bytes = convert_docx_to_pdf(updated_docx)
                safe_name = sanitize_filename(system_id)

                st.success(f"Report generated successfully for **{system_id.strip()}**!")

                dl_col1, dl_col2 = st.columns(2)
                with dl_col1:
                    st.download_button(
                        label=f"⬇️ Download PDF ({safe_name}.pdf)",
                        data=pdf_bytes,
                        file_name=f"{safe_name}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )
                with dl_col2:
                    st.download_button(
                        label=f"📄 Download Edited DOCX ({safe_name}.docx)",
                        data=updated_docx,
                        file_name=f"{safe_name}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )
            except Exception as e:
                st.error(f"Error generating PDF: {e}")
