import streamlit as st
import gspread
from oauth2client.service_account import ServiceAccountCredentials
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import io
import datetime

# =========================================================================
# 🔒 GOOGLE SHEETS SETUP & CONFIGURATION
# =========================================================================
def get_google_sheet():
    """Initializes connection to the Google Sheet using Streamlit Secrets."""
    try:
        scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds = ServiceAccountCredentials.from_json_keyfile_dict(creds_dict, scope)
        client = gspread.authorize(creds)
        spreadsheet = client.open("School_Appraisal_Journal")
        return spreadsheet.sheet1
    except Exception as e:
        st.error(f"Failed to connect to Google Sheets: {e}")
        return None

# =========================================================================
# 📄 WORD DOCUMENT CUSTOM GENERATION MODULE
# =========================================================================
def add_page_number(run):
    """Injects a dynamic field code tracking element for page numbering."""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    
    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)

def build_appraisal_document(records_list, start_str, end_str):
    """Compiles appraisal records into a highly formatted Word Document."""
    doc = Document()
    
    # Configure precise landscape page settings specified: Width 11.5, Height 8.5
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Inches(11.5)
    section.page_height = Inches(8.5)
    
    # Enforce strict 0.5-inch boundary margins all around
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    
    # Setup Center-Top Header Page Numbers
    header = section.header
    header_p = header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_run = header_p.add_run()
    header_run.font.name = 'Arial'
    header_run.font.size = Pt(12)
    add_page_number(header_run)
    
    # Document Title Setup (Font Size 16)
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_p.add_run(f"DAILY TEACHING APPRAISAL JOURNAL REPORT ({start_str} to {end_str})")
    title_run.font.name = 'Arial'
    title_run.font.size = Pt(16)
    title_run.font.bold = True
    
    doc.add_paragraph("\n") # Formatting space
    
    # Initialize Table Grid Frame Matrix Structures
    table = doc.add_table(rows=1, cols=5)
    table.style = 'Table Grid'
    
    # Define explicit landscape proportional widths
    col_widths = [Inches(1.5), Inches(4.0), Inches(1.5), Inches(1.5), Inches(2.0)]
    headers = ["DATE", "DESCRIPTION", "TIME SPENT", "PROGRESS", "EVIDENCES"]
    
    # Format and populate header row rows (Font Size 12, Bold)
    hdr_cells = table.rows[0].cells
    for i, header_text in enumerate(headers):
        hdr_cells[i].text = header_text
        hdr_cells[i].width = col_widths[i]
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            r.font.name = 'Arial'
            r.font.size = Pt(12)
            r.font.bold = True
            
    # Populate matching records context fields rows (Font Size 12)
    for item in records_list:
        row_cells = table.add_row().cells
        data_fields = [item[0], item[1], item[2], item[3], item[4]]
        
        for idx, text in enumerate(data_fields):
            row_cells[idx].text = str(text)
            row_cells[idx].width = col_widths[idx]
            p = row_cells[idx].paragraphs[0]
            for r in p.runs:
                r.font.name = 'Arial'
                r.font.size = Pt(12)
                
    # Direct binary buffer export conversion streams
    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

# =========================================================================
# 💻 STREAMLIT INTERFACE FRAMEWORK SYSTEM
# =========================================================================
st.set_page_config(layout="wide", page_title="Appraisal Tracker Portal")
st.title("🗃️ School Appraisal Daily Journal Portal")

# Define target workspace structure tabs panels
tab_record, tab_preview = st.tabs(["📝 Recording Task", "👁️ Preview Journal"])

# --- TAB 1: RECORDING TASK ---
with tab_record:
    st.subheader("New Entry Registration Form")
    
    with st.form("journal_entry_form", clear_on_submit=True):
        input_date = st.date_input("Date:", datetime.date.today())
        input_desc = st.text_area("Description:", height=150, placeholder="Describe work done...")
        
        input_time = st.selectbox("Time Spent:", ["less than 1 hour", "more than 1 hour"])
        input_status = st.selectbox("Progress / Status:", ["On-going", "Completed", "On-progress", "Terminated"])
        
        input_evidence = st.text_area("Evidences / Remarks:", height=100, placeholder="Enter URL links or additional notes...")
        
        submit_btn = st.form_submit_button("RECORD TASK ENTRY", type="primary")
        
        if submit_btn:
            if not input_desc.strip():
                st.error("Submission blocked! Description details field can not be left blank.")
            else:
                sheet_conn = get_google_sheet()
                if sheet_conn is not None:
                    try:
                        # CRITICAL CHANGE: Standardize to DD/MM/YYYY format string for storage
                        formatted_date_str = input_date.strftime("%d/%m/%Y")
                        
                        # Prepare payload array configuration vectors
                        row_payload = [formatted_date_str, input_desc, input_time, input_status, input_evidence]
                        
                        # Append straight onto cloud linked workspace arrays ledger sheets
                        sheet_conn.append_row(row_payload)
                        st.success(f"Transaction recorded successfully using format: {formatted_date_str}")
                    except Exception as ex:
                        st.error(f"Write operation failure tracking sequence: {ex}")

# --- TAB 2: PREVIEW JOURNAL ---
with tab_preview:
    st.subheader("Journal Verification & Document Export System")
    
    c1, c2 = st.columns(2)
    filter_start = c1.date_input("DATE START:", datetime.date.today() - datetime.timedelta(days=7))
    filter_end = c2.date_input("DATE ENDS:", datetime.date.today())
    
    # Display the range chosen by user for clarity in UI using DD/MM/YYYY layout
    start_display_str = filter_start.strftime("%d/%m/%Y")
    end_display_str = filter_end.strftime("%d/%m/%Y")
    st.caption(f"Selected Query Interval: **{start_display_str}** to **{end_display_str}**")
    
    preview_btn = st.button("PREVIEW DISCOVERED ENTRIES", type="primary")
    
    if preview_btn or 'cached_records' in st.session_state:
        sheet_conn = get_google_sheet()
        if sheet_conn is not None:
            if preview_btn:
                try:
                    all_rows = sheet_conn.get_all_values()
                    
                    if len(all_rows) <= 1:
                        st.warning("Database contains zero entries to generate preview collections.")
                        filtered_dataset = []
                    else:
                        data_pool = all_rows[1:]
                        filtered_dataset = []
                        
                        for r in data_pool:
                            if len(r) >= 1:
                                try:
                                    # CRITICAL CHANGE: Parse strings using the strict DD/MM/YYYY mask structure
                                    row_dt = datetime.datetime.strptime(r[0].strip(), "%d/%m/%Y").date()
                                    
                                    # Perform linear calendar comparison match checks
                                    if filter_start <= row_dt <= filter_end:
                                        while len(r) < 5:
                                            r.append("")
                                        filtered_dataset.append(r)
                                except ValueError:
                                    continue # Gracefully skip rows mismatching the expected date format
                                    
                        st.session_state['cached_records'] = filtered_dataset
                        st.session_state['search_range'] = (start_display_str, end_display_str)
                except Exception as ex:
                    st.error(f"Read operation data fetch exception sequence: {ex}")
            
            display_pool = st.session_state.get('cached_records', [])
            range_labels = st.session_state.get('search_range', (start_display_str, end_display_str))
            
            if display_pool:
                st.write(f"### Found {len(display_pool)} entries within {range_labels[0]} and {range_labels[1]}:")
                
                # Transform rows directly into dictionary grids for the UI preview table frame
                structured_df = []
                for entry in display_pool:
                    structured_df.append({
                        "DATE": entry[0], # Already formatted as DD/MM/YYYY from sheet rows storage
                        "DESCRIPTION": entry[1],
                        "TIME SPENT": entry[2],
                        "PROGRESS": entry[3],
                        "EVIDENCES": entry[4]
                    })
                
                # Renders the clean data grid preview
                st.table(structured_df)
                
                # Build Word Document injecting the current range boundaries
                docx_buffer = build_appraisal_document(display_pool, range_labels[0], range_labels[1])
                
                # Clean clean download conversion button trigger
                st.download_button(
                    label="📥 Download Displayed JOURNAL Into Word Document",
                    data=docx_buffer,
                    file_name=f"Appraisal_Journal_{range_labels[0].replace('/', '-')}_to_{range_labels[1].replace('/', '-')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
            else:
                st.info("No logs matched your selected date interval parameters.")
