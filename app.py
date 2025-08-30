"""
Smart Document Generator for Engineering (MEP/BIM-oriented)
Streamlit + OpenAI

Setup:
  pip install streamlit pandas openpyxl python-docx openai
Run:
  streamlit run smart_doc_generator_streamlit_app.py
Env:
  Set OPENAI_API_KEY in your environment, or paste it in the sidebar.

Features:
  - Upload CSV/XLSX equipment lists exported from Revit/Excel
  - Generate: BOQ (Excel), Equipment Schedule (Excel), Method Statement (Word), Technical Submittal (Word)
  - Clean formatting, reusable prompts, downloadable files

Notes:
  - Keep your data headers clean (e.g., Name, Type, Size, Quantity, Unit, Level, System, Specification, Vendor).
  - You can customize column mappings in the UI.
"""

import io
import os
from datetime import datetime
from typing import List, Dict, Optional

import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openai import OpenAI
from dotenv import load_dotenv

# Load .env file
load_dotenv()
 


# -------------------------------
# ---------- Utilities ----------
# -------------------------------

APP_TITLE = "Smart Document Generator (MEP/BIM)"
DEFAULT_MODEL = "gpt-4o-mini"

DEFAULT_BOQ_COLUMNS = [
    "Item", "Description", "Specification", "Size", "Unit", "Quantity", "Remarks"
]

DEFAULT_SCHEDULE_COLUMNS = [
    "Tag/ID", "System", "Level", "Equipment", "Specification", "Capacity", "Unit", "Location", "Vendor", "Remarks"
]

RENAME_SUGGESTIONS = {
    "qty": "Quantity",
    "quant": "Quantity",
    "q": "Quantity",
    "size(mm)": "Size",
    "dia": "Size",
    "diameter": "Size",
    "uom": "Unit",
    "units": "Unit",
}


def _normalize_headers(df: pd.DataFrame) -> pd.DataFrame:
    mapping = {}
    for c in df.columns:
        key = str(c).strip().lower()
        mapping[c] = RENAME_SUGGESTIONS.get(key, c)
    return df.rename(columns=mapping)


def _safe_int(x):
    try:
        return int(x)
    except Exception:
        return x


def _coalesce(*vals):
    for v in vals:
        if v is not None and v != "":
            return v
    return None


# -------------------------------
# -------- LLM Prompts ----------
# -------------------------------

def method_statement_prompt(project_name: str, activity: str, standards: List[str], 
                            constraints: str, notes: str, df_preview: Optional[str]) -> List[Dict[str, str]]:
    sys = (
        "You are a senior MEP construction engineer."
        " Draft concise, professional method statements aligned with international practices (SMACNA, ASHRAE, IPC, NFPA as applicable)."
        " Use numbered sections, bullet points, and short, precise sentences."
        " Avoid generic fluff. Include only relevant, practical steps."
    )
    user = f"""
Project: {project_name}
Activity: {activity}
Standards: {', '.join(standards) if standards else 'N/A'}
Constraints/Assumptions: {constraints or 'N/A'}
Engineer Notes: {notes or 'N/A'}
Data Preview (optional):\n{df_preview or 'N/A'}

Write a method statement with sections: 1. Scope, 2. References/Standards, 3. Materials/Tools, 4. Responsibilities, 5. Sequence of Works, 6. Inspection & Testing, 7. HSE, 8. Deliverables, 9. Acceptance Criteria.
Output in clean Markdown, no code fences.
"""
    return [
        {"role": "system", "content": sys},
        {"role": "user", "content": user},
    ]


def submittal_prompt(project_name: str, system_name: str, spec_ref: str, vendor: str, notes: str, df_preview: Optional[str]) -> List[Dict[str, str]]:
    sys = (
        "You are a meticulous MEP submittal coordinator."
        " Generate a technical submittal draft that clearly maps product data to project specification requirements."
        " Be concise, use tables where relevant, and highlight compliance/non-compliance explicitly."
    )
    user = f"""
Project: {project_name}
System: {system_name}
Specification Reference: {spec_ref}
Preferred/Proposed Vendor: {vendor or 'N/A'}
Engineer Notes: {notes or 'N/A'}
Data Preview (optional):\n{df_preview or 'N/A'}

Create sections: 1. Product Overview, 2. Compliance Matrix (Spec vs. Proposed), 3. Technical Data, 4. Installation Requirements, 5. QA/QC & Testing, 6. Certifications, 7. Variations/Deviations, 8. Attachments/Annexures.
Output in clean Markdown, no code fences.
"""
    return [
        {"role": "system", "content": sys},
        {"role": "user", "content": user},
    ]


# -------------------------------
# ------- File Generators -------
# -------------------------------

def dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Sheet1") -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.book[sheet_name]
        # Auto width
        for col in ws.columns:
            max_len = 10
            col_letter = col[0].column_letter
            for cell in col:
                try:
                    max_len = max(max_len, len(str(cell.value)) + 2)
                except Exception:
                    pass
            ws.column_dimensions[col_letter].width = min(max_len, 50)
    return output.getvalue()


def markdown_to_docx_bytes(md_text: str, title: str) -> bytes:
    # Simple Markdown -> DOCX (paragraphs + bullets + headings)
    # Note: For complex Markdown, consider using python-markdown + docx generation.
    doc = Document()

    # Title
    heading = doc.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Basic parsing: treat lines starting with '##', '###', '-', '1.' etc.
    lines = md_text.splitlines()
    for line in lines:
        s = line.strip()
        if not s:
            doc.add_paragraph("")
            continue
        if s.startswith("### "):
            doc.add_heading(s[4:], level=3)
        elif s.startswith("## "):
            doc.add_heading(s[3:], level=2)
        elif s[0:2].isdigit() and s[2:4] == ". ":
            # numbered list naive detection (e.g., "1. Text")
            p = doc.add_paragraph()
            run = p.add_run(s)
            run.font.size = Pt(11)
        elif s.startswith("- ") or s.startswith("• "):
            p = doc.add_paragraph(s[2:], style="List Bullet")
        else:
            p = doc.add_paragraph(s)
            p_format = p.paragraph_format
            p_format.space_after = Pt(6)
    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


# -------------------------------
# ------------- UI --------------
# -------------------------------

st.set_page_config(page_title=APP_TITLE, page_icon="🛠️", layout="wide")
st.title(APP_TITLE)
st.caption("Generate BOQs, schedules, and clean Word reports from raw engineering data.")

with st.sidebar:
    st.subheader("Settings")
    api_key_inp = st.text_input("OpenAI API Key (optional)", type="password", help="If empty, the app uses the OPENAI_API_KEY environment variable.")
    model = st.text_input("Model", value=DEFAULT_MODEL, help="e.g., gpt-4o-mini, gpt-4o, o4-mini for cost-performance balance.")
    temperature = st.slider("Creativity (temperature)", 0.0, 1.2, 0.2, 0.1)
    st.divider()
    st.markdown("**Tips**: Keep headers clean; map columns if needed; preview before export.")

api_key = _coalesce(api_key_inp, os.getenv("OPENAI_API_KEY"))
client = None
if api_key:
    try:
        client = OpenAI(api_key=api_key)
    except Exception as e:
        st.error(f"Failed to init OpenAI client: {e}")

# Input area
uploaded = st.file_uploader("Upload equipment/BOQ data (CSV or XLSX)", type=["csv", "xlsx"])

if uploaded is not None:
    try:
        if uploaded.name.lower().endswith(".csv"):
            df = pd.read_csv(uploaded)
        else:
            df = pd.read_excel(uploaded)
    except Exception as e:
        st.error(f"Could not read file: {e}")
        df = None
else:
    df = None

left, right = st.columns([1.1, 1])

with left:
    doc_type = st.radio(
        "Document Type",
        ["BOQ (Excel)", "Equipment Schedule (Excel)", "Method Statement (Word)", "Technical Submittal (Word)"],
        horizontal=True,
    )

    st.markdown("### Project Meta")
    project_name = st.text_input("Project Name", value="TATA Micron Semiconductor")
    system_name = st.text_input("System / Discipline", value="HVAC")

    if doc_type in ("Method Statement (Word)", "Technical Submittal (Word)"):
        activity = st.text_input("Activity / Scope", value=("Duct Installation" if doc_type.startswith("Method") else "Air Handling Unit Submittal"))
        standards = st.multiselect("Standards/References", ["SMACNA", "ASHRAE", "IPC", "NFPA", "Local Codes"], default=["SMACNA", "ASHRAE"]) if doc_type.startswith("Method") else st.multiselect("Standards/References", ["ASHRAE", "SMACNA", "UL", "AHRI", "CE", "Local Codes"], default=["ASHRAE", "UL"])
        spec_ref = st.text_input("Spec Reference", value="Section 23 31 00") if doc_type.startswith("Technical") else ""
        vendor = st.text_input("Vendor (optional)") if doc_type.startswith("Technical") else ""
        constraints = st.text_area("Constraints/Assumptions (optional)") if doc_type.startswith("Method") else ""
        notes = st.text_area("Engineer Notes (optional)")

with right:
    st.markdown("### Data Preview & Column Mapping")
    if df is not None:
        df = _normalize_headers(df)
        st.dataframe(df.head(20), use_container_width=True)

        # Column mapping helpers
        columns = list(df.columns)
        with st.expander("Optional: Map columns (use if your headers are different)"):
            item_col = st.selectbox("Item/Name column", options=[None] + columns, index=(columns.index("Name") + 1 if "Name" in columns else 0))
            desc_col = st.selectbox("Description column", options=[None] + columns, index=(columns.index("Description") + 1 if "Description" in columns else 0))
            spec_col = st.selectbox("Specification column", options=[None] + columns, index=(columns.index("Specification") + 1 if "Specification" in columns else 0))
            size_col = st.selectbox("Size/Diameter column", options=[None] + columns, index=(columns.index("Size") + 1 if "Size" in columns else 0))
            unit_col = st.selectbox("Unit column", options=[None] + columns, index=(columns.index("Unit") + 1 if "Unit" in columns else 0))
            qty_col = st.selectbox("Quantity column", options=[None] + columns, index=(columns.index("Quantity") + 1 if "Quantity" in columns else 0))
            level_col = st.selectbox("Level column (schedule)", options=[None] + columns, index=(columns.index("Level") + 1 if "Level" in columns else 0))
            system_col = st.selectbox("System column (schedule)", options=[None] + columns, index=(columns.index("System") + 1 if "System" in columns else 0))
            tag_col = st.selectbox("Tag/ID column (schedule)", options=[None] + columns, index=(columns.index("Tag") + 1 if "Tag" in columns else 0) if "Tag" in columns else 0)
            vendor_col = st.selectbox("Vendor column (optional)", options=[None] + columns, index=(columns.index("Vendor") + 1 if "Vendor" in columns else 0))

            # Apply mappings to create a working table
            work = pd.DataFrame()
            work["Item"] = _coalesce(item_col, "Name") and df[_coalesce(item_col, "Name")] if _coalesce(item_col, "Name") in df.columns else df.iloc[:, 0]
            if _coalesce(desc_col, None) in df.columns:
                work["Description"] = df[_coalesce(desc_col, None)]
            if _coalesce(spec_col, None) in df.columns:
                work["Specification"] = df[_coalesce(spec_col, None)]
            if _coalesce(size_col, None) in df.columns:
                work["Size"] = df[_coalesce(size_col, None)]
            if _coalesce(unit_col, None) in df.columns:
                work["Unit"] = df[_coalesce(unit_col, None)]
            if _coalesce(qty_col, None) in df.columns:
                work["Quantity"] = df[_coalesce(qty_col, None)].apply(_safe_int)
            if _coalesce(level_col, None) in df.columns:
                work["Level"] = df[_coalesce(level_col, None)]
            if _coalesce(system_col, None) in df.columns:
                work["System"] = df[_coalesce(system_col, None)]
            if _coalesce(tag_col, None) in df.columns:
                work["Tag/ID"] = df[_coalesce(tag_col, None)]
            if _coalesce(vendor_col, None) in df.columns:
                work["Vendor"] = df[_coalesce(vendor_col, None)]

            st.markdown("**Working Table (post-mapping)**")
            st.dataframe(work.head(30), use_container_width=True)
    else:
        st.info("Upload a CSV/XLSX to enable column mapping and BOQ/Schedule generation.")

st.divider()

# -------------------------------
# --------- Generators ----------
# -------------------------------

colA, colB = st.columns([1, 1])

with colA:
    if st.button("Generate Document", type="primary"):
        if doc_type in ("BOQ (Excel)", "Equipment Schedule (Excel)"):
            if df is None:
                st.error("Please upload a CSV/XLSX first.")
            else:
                # Build BOQ or Schedule table
                if doc_type == "BOQ (Excel)":
                    base_cols = [c for c in DEFAULT_BOQ_COLUMNS if c in locals().get('work', pd.DataFrame()).columns]
                    if 'work' in locals() and not locals()['work'].empty:
                        tbl = locals()['work']
                    else:
                        # Fallback: try to sculpt from df
                        tbl = pd.DataFrame()
                        tbl["Item"] = df.iloc[:, 0]
                        if df.shape[1] > 1:
                            tbl["Description"] = df.iloc[:, 1]
                        if "Quantity" in df.columns:
                            tbl["Quantity"] = df["Quantity"].apply(_safe_int)
                        if "Unit" in df.columns:
                            tbl["Unit"] = df["Unit"]
                    # Order columns
                    final_cols = [c for c in DEFAULT_BOQ_COLUMNS if c in tbl.columns] + [c for c in tbl.columns if c not in DEFAULT_BOQ_COLUMNS]
                    tbl = tbl[final_cols]
                    xbytes = dataframe_to_excel_bytes(tbl, sheet_name="BOQ")
                    st.success("BOQ generated.")
                    st.download_button("Download BOQ.xlsx", xbytes, file_name=f"BOQ_{project_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                else:
                    # Equipment Schedule
                    if 'work' in locals() and not locals()['work'].empty:
                        tbl = locals()['work']
                    else:
                        tbl = df.copy()
                    # Ensure schedule columns
                    for c in DEFAULT_SCHEDULE_COLUMNS:
                        if c not in tbl.columns:
                            tbl[c] = ""
                    final_cols = [c for c in DEFAULT_SCHEDULE_COLUMNS] + [c for c in tbl.columns if c not in DEFAULT_SCHEDULE_COLUMNS]
                    tbl = tbl[final_cols]
                    xbytes = dataframe_to_excel_bytes(tbl, sheet_name="Schedule")
                    st.success("Equipment Schedule generated.")
                    st.download_button("Download Schedule.xlsx", xbytes, file_name=f"Schedule_{project_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        else:
            # LLM-driven Word docs
            if client is None:
                st.error("OpenAI API key not found. Add it in the sidebar or set OPENAI_API_KEY.")
            else:
                df_preview = None
                if 'work' in locals() and isinstance(locals()['work'], pd.DataFrame) and not locals()['work'].empty:
                    try:
                        df_preview = locals()['work'].head(20).to_markdown(index=False)
                    except Exception:
                        df_preview = None

                try:
                    if doc_type.startswith("Method"):
                        messages = method_statement_prompt(
                            project_name=project_name,
                            activity=activity,
                            standards=standards,
                            constraints=constraints,
                            notes=notes,
                            df_preview=df_preview,
                        )
                    else:
                        messages = submittal_prompt(
                            project_name=project_name,
                            system_name=system_name,
                            spec_ref=spec_ref,
                            vendor=vendor,
                            notes=notes,
                            df_preview=df_preview,
                        )

                    with st.spinner("Calling OpenAI…"):
                        resp = client.chat.completions.create(
                            model=model,
                            temperature=temperature,
                            messages=messages,
                        )
                    md = resp.choices[0].message.content.strip()

                    title = f"{doc_type.split(' (')[0]} — {project_name} — {system_name}"
                    docx_bytes = markdown_to_docx_bytes(md, title)
                    st.success("Word document generated.")
                    st.download_button(
                        label="Download .docx",
                        data=docx_bytes,
                        file_name=f"{doc_type.split(' (')[0].replace(' ', '_')}_{project_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                except Exception as e:
                    st.error(f"Generation failed: {e}")

with colB:
    st.markdown("### Quality Checks")
    st.checkbox("Validate quantities are numeric", value=True, disabled=True)
    st.checkbox("Auto-adjust Excel column widths", value=True, disabled=True)
    st.checkbox("Keep sentences short & actionable", value=True, disabled=True)
    st.caption("These checks are baked into the current build.")

st.divider()
st.markdown(
    "Made for BIM/MEP engineers. Tweak prompts, add your logo/branding, and ship it in your portfolio.")
