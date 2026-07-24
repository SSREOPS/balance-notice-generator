# 🏢 Property Wise Balance Notice Generator

A production-ready Streamlit web application designed for property management teams. This tool automates the process of parsing financial reports, merging data with property layouts, and generating compiled tenant balance notices in both **DOCX** and **PDF** formats.

---

## ⚡ Core Features
* **Automated Data Processing**: Cleans, filters, and standardizes raw Excel financial export data instantly.
* **Smart Filtering**: Automatically filters out balances under $1.00 and handles empty rows safely.
* **Document Merging**: Groups tenants by property and compiles individual notices into a single, continuous document separated by clean page breaks.
* **Headless PDF Compilation**: Converts documents using server-side LibreOffice, bypassing native OS application dependencies.
* **Batch Downloader**: Packages all processed property files into a structured, production-ready ZIP archive.

---

## 📊 Data Mapping Structure

To ensure successful data pipelines, your uploaded files must contain the following structural fields:

### 1. Software Export (1018 Report)
* **Property**: The primary identification code or name of the location.
* **Unit**: The specific apartment, suite, or space identifier.
* **Tenant**: The full resident registration text stream.
* **Total Owed at #ToDate**: The raw numeric outstanding financial balance.

### 2. Property Database Mapping
* **Property**: Unique matching identifier code matching your export sheet.
* **Property_Name**: The official display name of the real estate location.
* **Leasing_Office**: The designated onsite location address.
* **Email**: The target contact email address for the account.

---

## 🚀 Local Development Setup

If you want to run this application locally on your machine, follow these steps:

1. **Clone the repository**:
   ```bash
   git clone https://github.com
   cd YOUR_REPOSITORY_NAME
   ```

2. **Install Python dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Launch the Streamlit server**:
   ```bash
   streamlit run app.py
   ```

> ⚠️ **Note on Local PDF Conversion**: Local PDF generation requires a system installation of LibreOffice accessible via your system's environment variables. If running on Windows without LibreOffice, the application will gracefully skip PDF generation and package the compiled `.docx` files into the ZIP archive. Full PDF compilation will activate automatically once deployed to Streamlit Cloud.
# balance-notice-generator
Automated Streamlit app to generate property-wise tenant balance notices from excel reports, compiling them into merged DOCX and PDF packets.
