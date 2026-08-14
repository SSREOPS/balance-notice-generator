import os
import zipfile
import subprocess
import platform
from io import BytesIO
from tempfile import TemporaryDirectory
from datetime import datetime

import pandas as pd
import streamlit as st
from docxtpl import DocxTemplate
from docx import Document
from docxcompose.composer import Composer

def preprocess_excel(software_file, property_file, notice_date, max_dq=None):

    # Read software export
    df = pd.read_excel(software_file)
    df = df.rename(columns=df.iloc[0]).iloc[1:]
    try:
        df = df[['Property', 'Unit', 'Tenant', 'Total Owed at #ToDate']]
    except KeyError as e:
        st.error(f"❌ Structural layout mismatch! Could not locate expected columns: {e}")
        st.stop()

    df = df.dropna(subset=['Property'])

    # Read property mapping
    property_df = pd.read_excel(property_file)
    # Clean column names
    df.columns = df.columns.str.strip()
    property_df.columns = property_df.columns.str.strip()
    # Clean Property field
    df["Property"] = df["Property"].astype(str).str.strip()
    # Clean Unit
    df["Unit"] = df["Unit"].astype(str).str.strip()
    # Tenant Name cleanup
    df["Tenant_Name"] = df["Tenant"].astype(str).str.split(" \(", n=1).str[0].str.strip()
    # Keep only balance >= 1 & <= Max Delinquency
    df = df[df["Total Owed at #ToDate"] >= 1]
        if max_dq is not None:
        df = df[(df["Total Owed at #ToDate"] >= 1) & (df["Total Owed at #ToDate"] <= max_dq)]
    else:
        df = df[df["Total Owed at #ToDate"] >= 1]
    # Convert Total Owed
    df["Total_Owed"] = pd.to_numeric(df["Total Owed at #ToDate"], errors="coerce").round(2).map("{:,.2f}".format)
    # Merge property details
    df = df.merge(property_df[["Property", "Leasing_Office", "Email", "Property_Name"]], on="Property", how="left")

    df["Date"] = notice_date.strftime("%m/%d/%Y")

    # Select final columns
    df = df[["Date", "Property", "Unit", "Tenant_Name", "Total_Owed", "Leasing_Office", "Email", "Property_Name"]]
    # Reset index
    df = df.reset_index(drop=True)

    return df


def convert_docx_to_pdf(docx_path, output_dir):
    """
    Executes headless LibreOffice binary execution on Linux servers.
    Falls back to a graceful skip context on local Windows environments.
    """
    if platform.system() == "Linux":
        try:
            # Native Linux execution command for LibreOffice compilation
            result = subprocess.run([
                'libreoffice', '--headless', '--convert-to', 'pdf', 
                '--outdir', output_dir, docx_path
            ], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            return True
        except Exception:
            return False
    else:
        # Graceful fallback logic for local development
        return False


# --- Streamlit Initialization ---
st.set_page_config(page_title="Balance Notice Generator", layout="wide")

# Custom styled header tags matching Streamlit production layout requirements
st.title("🏢 Property Wise Balance Notice Generator", text_alignment="center")
st.caption("Upload Excel and Word template to generate property-wise tenant notices.", text_alignment="center")

# Grid Layout definitions
top_left, top_middle_l, top_middle_r, top_right = st.columns(4)

with top_left.container(border=True, height="stretch", horizontal_alignment="center", vertical_alignment="center"):
    software_file = st.file_uploader("Upload 1018 Report Excel File", type=["xlsx"], max_upload_size=1)

    if not software_file:
        try:
            with open("dummy_files/RntPdUnits_Dummy.xlsx", "rb") as file:
                st.download_button(
                    label="📥 Download Sample Report",
                    data=file,
                    file_name="RntPdUnits_Dummy.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        except FileNotFoundError:
            st.caption("⚠️ Dummy file missing from repository.")

with top_middle_l.container(border=True, height="stretch", horizontal_alignment="center", vertical_alignment="center"):
    property_file = st.file_uploader("Upload Property Data Excel File", type=["xlsx"], max_upload_size=1)

    if not property_file:
        try:
            with open("dummy_files/Property_Maping_Data_Dummy.xlsx", "rb") as file:
                st.download_button(
                    label="📥 Download Sample Mapping",
                    data=file,
                    file_name="Property_Maping_Data_Dummy.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        except FileNotFoundError:
            st.caption("⚠️ Dummy file missing from repository.")

with top_middle_r.container(border=True, height="stretch", horizontal_alignment="center", vertical_alignment="center"):
    template_file = st.file_uploader("Upload Notice Template Word File", type=["docx"], max_upload_size=1)

    if not template_file:
        try:
            with open("dummy_files/Small_Balance_Letter_Template_Dummy.docx", "rb") as file:
                st.download_button(
                    label="📥 Download Sample Template",
                    data=file,
                    file_name="Small_Balance_Letter_Template_Dummy.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
        except FileNotFoundError:
            st.caption("⚠️ Dummy file missing from repository.")

with top_right.container(border=True, height="stretch", horizontal_alignment="center", vertical_alignment="center"):
    notice_date = st.date_input("Select Notice Date", value=datetime.today(), format="MM/DD/YYYY")
    
    # Initialize a global UI placeholder variable 
    # to collect user threshold parameters once the files are actively uploaded.
    max_dq_input = st.number_input(
            "Filter Max Delinquency ($)", 
            min_value=1.00,
            value=15000.00, # Default option uses full collection maximum
            step=500.00,
            help="Notices will ONLY generate for tenants owing equal to or less than this dollar limit amount."
        )

if not (software_file and property_file and template_file):
    st.info("💡 **Quick Start Guide:** Download the three placeholder template assets above, then re-upload them into their designated drop zones to test out the full compilation script pipeline.")
    st.stop()

# Main Runtime Core Engine
if software_file and property_file and template_file:
    
    # Process files safely
    df = preprocess_excel(software_file, property_file, notice_date, max_dq)

    with st.expander("📋 See Processed Excel Data Preview"):
        st.dataframe(df, hide_index=True, width='stretch')

    # Core system summary indicators
    metric_col1, metric_col2 = st.columns(2)
    metric_col1.metric("Unique Properties Identified", df['Property'].nunique())
    metric_col2.metric("Total Tenant Packets to Generate", len(df))

    # Compile Trigger Execution System
    if st.button("Generate & Compile System Notices", type="primary", width='stretch'):
        progress_bar = st.progress(0)
        status_log = st.empty()

        with TemporaryDirectory() as temp_dir:
            
            # Flush template layout bytes onto local memory
            template_path = os.path.join(temp_dir, "Notice_Template.docx")
            with open(template_path, "wb") as f:
                f.write(template_file.read())

            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(output_dir)

            # Dictionary chunk aggregation grouping
            property_groups = {prop: group.copy() for prop, group in df.groupby("Property", sort=False)}
            total_properties = len(property_groups)
            completed_counts = 0
            pdf_conversion_warnings = False

            for property_name, group in property_groups.items():
                status_log.info(f"Processing property: **{property_name}** ({len(group)} notices)...")
                master_document = None

                for index, row in group.iterrows():
                    context = row.to_dict()

                    # Re-instantiate template instance to completely clear cached buffer footprints
                    template = DocxTemplate(template_path)
                    template.render(context)

                    individual_notice_path = os.path.join(temp_dir, f"{property_name}_{index}.docx")
                    template.save(individual_notice_path)

                    # Dynamic document building composer pattern
                    if master_document is None:
                        master_file_instance = Document(individual_notice_path)
                        master_document = Composer(master_file_instance)
                    else:
                        page_break_doc = Document()
                        page_break_doc.add_page_break()
                        master_document.append(page_break_doc)
                        master_document.append(Document(individual_notice_path))

                # Build final output naming strings
                filename = f"{property_name} SBL {notice_date.strftime('%m.%d.%Y')}.docx"
                docx_output_path = os.path.join(output_dir, filename)
                
                master_document.save(docx_output_path)

                # Attempt conversion execution passes
                conversion_success = convert_docx_to_pdf(docx_output_path, output_dir)
                if not conversion_success:
                    pdf_conversion_warnings = True

                completed_counts += 1
                progress_bar.progress(completed_counts / total_properties)

            status_log.empty()

            # Warning intercept handler for mismatched environmental engines
            if pdf_conversion_warnings:
                if platform.system() != "Linux":
                    st.warning("⚠️ Local Windows machine detected: Generated Word documents successfully, but skipped PDF compilation (PDF compilation requires Linux LibreOffice cloud environments).")
                else:
                    st.error("🚨 PDF engine failed to convert files. Check that libreoffice is defined inside packages.txt.")

            # Compress final directory contents directly down into a downloadable binary blob
            zip_buffer = BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                for file_target in os.listdir(output_dir):
                    zip_file.write(os.path.join(output_dir, file_target), arcname=file_target)

            zip_buffer.seek(0)

            st.success("🎉 All documents successfully built, structured, and packaged!")
            
            st.download_button(
                label="⬇️ Download All Property Notices (ZIP)",
                data=zip_buffer,
                file_name=f"Property_Notices_{notice_date.strftime('%m_%d_%Y')}.zip",
                mime="application/zip",
                width='stretch'
            )
