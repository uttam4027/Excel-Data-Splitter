import streamlit as st
import openpyxl
from openpyxl import load_workbook
import os
import shutil
from collections import OrderedDict
import tempfile
import zipfile
from io import BytesIO

# Set page config
st.set_page_config(
    page_title="Excel Data Splitter",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="collapsed"
)

def inject_custom_css():
    """Inject custom styling - visual only, no logic changes"""
    st.markdown("""
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=Inter:wght@400;500;600&display=swap');

        /* ---------------------------------------------------------- */
        /* Base                                                       */
        /* ---------------------------------------------------------- */
        html, body, [class*="css"] {
            font-family: 'Inter', 'Segoe UI', sans-serif;
        }

        .stApp {
            background: radial-gradient(1200px 600px at 10% -10%, #EEF2FF 0%, rgba(238,242,255,0) 60%),
                        radial-gradient(1000px 500px at 100% 0%, #F0FBF6 0%, rgba(240,251,246,0) 55%),
                        #F7F8FB;
        }

        .block-container {
            padding-top: 2rem !important;
            padding-bottom: 2.5rem !important;
            max-width: 1520px;
        }

        #MainMenu, footer, header {visibility: hidden;}

        /* ---------------------------------------------------------- */
        /* Hero / Header                                               */
        /* ---------------------------------------------------------- */
        .eds-hero {
            position: relative;
            padding: 26px 38px;
            border-radius: 22px;
            background: linear-gradient(135deg, #4F46E5 0%, #7C3AED 55%, #DB2777 100%);
            box-shadow: 0 20px 45px -18px rgba(79, 70, 229, 0.55);
            margin-bottom: 22px;
            overflow: hidden;
        }
        .eds-hero::before {
            content: "";
            position: absolute;
            width: 320px;
            height: 320px;
            right: -90px;
            top: -140px;
            background: radial-gradient(circle, rgba(255,255,255,0.20) 0%, rgba(255,255,255,0) 70%);
            border-radius: 50%;
        }
        .eds-hero::after {
            content: "";
            position: absolute;
            width: 220px;
            height: 220px;
            left: -60px;
            bottom: -110px;
            background: radial-gradient(circle, rgba(255,255,255,0.14) 0%, rgba(255,255,255,0) 70%);
            border-radius: 50%;
        }
        .eds-badge {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            background: rgba(255,255,255,0.16);
            border: 1px solid rgba(255,255,255,0.28);
            color: #F5F3FF;
            font-size: 0.72rem;
            font-weight: 600;
            letter-spacing: 0.06em;
            text-transform: uppercase;
            padding: 5px 12px;
            border-radius: 999px;
            margin-bottom: 14px;
            backdrop-filter: blur(4px);
        }
        .eds-hero h1 {
            font-family: 'Plus Jakarta Sans', sans-serif;
            font-size: 2.15rem;
            font-weight: 800;
            color: #FFFFFF;
            margin: 0 0 6px 0;
            letter-spacing: -0.03em;
            position: relative;
            z-index: 1;
        }
        .eds-hero p {
            color: rgba(255,255,255,0.88);
            font-size: 0.98rem;
            margin: 0;
            max-width: 720px;
            position: relative;
            z-index: 1;
        }

        /* ---------------------------------------------------------- */
        /* Section cards                                                */
        /* ---------------------------------------------------------- */
        /* ---------------------------------------------------------- */
        /* Card containers (st.container(border=True))                 */
        /* ---------------------------------------------------------- */
        [data-testid="stVerticalBlockBorderWrapper"] {
            background: #FFFFFF;
            border: 1px solid #ECEDF3 !important;
            border-radius: 18px !important;
            box-shadow: 0 8px 24px -16px rgba(20, 20, 43, 0.15);
        }
        [data-testid="stVerticalBlockBorderWrapper"] > div > div[data-testid="stVerticalBlock"] {
            gap: 0.6rem;
        }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            padding: 6px 6px 14px 6px;
        }
        .eds-card-title {
            display: flex;
            align-items: center;
            gap: 8px;
            font-family: 'Plus Jakarta Sans', sans-serif;
            font-size: 1.05rem;
            font-weight: 700;
            color: #17152A;
            margin: 4px 0 2px 4px;
        }
        .eds-card-sub {
            font-size: 0.8rem;
            color: #8B8A99;
            margin: 0 0 6px 4px;
        }

        /* ---------------------------------------------------------- */
        /* Widgets                                                      */
        /* ---------------------------------------------------------- */
        [data-testid="stFileUploader"] {
            background: #FAFAFE;
            border: 1.5px dashed #C7C4F0;
            border-radius: 14px;
            padding: 8px 12px;
            transition: border-color 0.15s ease, background 0.15s ease;
        }
        [data-testid="stFileUploader"]:hover {
            border-color: #7C3AED;
            background: #F5F3FF;
        }
        [data-testid="stFileUploaderDropzone"] button {
            border-radius: 8px !important;
        }

        [data-testid="stNumberInput"] input {
            border-radius: 10px;
            border: 1px solid #E3E2EE;
        }
        [data-testid="stNumberInput"] {
            background: #FAFAFE;
            border-radius: 12px;
        }

        label, .stMarkdown p {
            color: #3F3D4B;
        }

        /* ---------------------------------------------------------- */
        /* Buttons                                                      */
        /* ---------------------------------------------------------- */
        .stButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"] {
            background: linear-gradient(135deg, #4F46E5 0%, #7C3AED 100%);
            border: none;
            color: #FFFFFF;
            font-weight: 700;
            font-size: 0.95rem;
            border-radius: 12px;
            padding: 0.7rem 1.2rem;
            box-shadow: 0 10px 24px -10px rgba(79, 70, 229, 0.65);
            transition: transform 0.12s ease, box-shadow 0.12s ease;
        }
        .stButton > button[kind="primary"]:hover,
        .stDownloadButton > button[kind="primary"]:hover {
            transform: translateY(-1px);
            box-shadow: 0 14px 28px -10px rgba(79, 70, 229, 0.75);
            color: #FFFFFF;
        }
        .stButton > button[kind="primary"]:active,
        .stDownloadButton > button[kind="primary"]:active {
            transform: translateY(0px);
        }

        .stDownloadButton > button[kind="primary"] {
            background: linear-gradient(135deg, #059669 0%, #10B981 100%);
            box-shadow: 0 10px 24px -10px rgba(5, 150, 105, 0.6);
        }
        .stDownloadButton > button[kind="primary"]:hover {
            box-shadow: 0 14px 28px -10px rgba(5, 150, 105, 0.7);
        }

        /* ---------------------------------------------------------- */
        /* Progress bar                                                 */
        /* ---------------------------------------------------------- */
        [data-testid="stProgress"] > div > div {
            background: linear-gradient(90deg, #4F46E5, #7C3AED, #DB2777);
            border-radius: 999px;
        }
        [data-testid="stProgress"] {
            padding: 6px 0;
        }

        /* ---------------------------------------------------------- */
        /* Alerts                                                       */
        /* ---------------------------------------------------------- */
        [data-testid="stAlert"] {
            border-radius: 14px;
            border: 1px solid #ECEDF3;
        }

        /* ---------------------------------------------------------- */
        /* Dividers / footer                                            */
        /* ---------------------------------------------------------- */
        hr {
            border: none;
            border-top: 1px solid #ECEDF3;
            margin: 22px 0;
        }
        .eds-footer {
            text-align: center;
            color: #A6A4B3;
            font-size: 0.8rem;
            padding: 10px 0 4px 0;
        }
        .eds-footer b { color: #7C3AED; }

        @media (max-width: 900px) {
            .eds-steps { grid-template-columns: 1fr; }
        }
    </style>
    """, unsafe_allow_html=True)

def clean_file_name(file_name):
    """Clean filename by removing invalid characters"""
    result = file_name
    invalid_chars = ['\\', '/', ':', '*', '?', '"', '<', '>', '|']
    
    for char in invalid_chars:
        result = result.replace(char, '_')
    
    # Trim spaces and limit length
    result = result.strip()
    if len(result) > 100:
        result = result[:100]
    if result == "":
        result = "Blank"
    
    return result

def process_excel_files(source_file, template_file, max_rows, progress_bar, status_text):
    """Main function to filter and copy data to separate folders"""
    
    try:
        # Create temporary directory for output
        temp_dir = tempfile.mkdtemp()
        output_folder = os.path.join(temp_dir, "SubFolder")
        os.makedirs(output_folder, exist_ok=True)
        
        # Save uploaded files to temp location
        source_path = os.path.join(temp_dir, "source.xlsm")
        template_path = os.path.join(temp_dir, "template.xlsm")
        
        with open(source_path, "wb") as f:
            f.write(source_file.getbuffer())
        
        with open(template_path, "wb") as f:
            f.write(template_file.getbuffer())
        
        status_text.text("📂 Loading source workbook...")
        progress_bar.progress(10)
        
        # Load source workbook
        wb_source = load_workbook(source_path, read_only=False, keep_vba=True)
        ws_source = wb_source.worksheets[0]  # First sheet
        
        if ws_source is None:
            st.error("❌ Source worksheet not found!")
            return None
        
        # Find last row in column Y (column 25) starting from row 6
        last_row_source = 6
        for row in range(ws_source.max_row, 5, -1):
            if ws_source.cell(row, 25).value is not None:
                last_row_source = row
                break
        
        if last_row_source < 7:
            st.error("❌ No data found in column Y!")
            wb_source.close()
            return None
        
        status_text.text(f"✓ Found data up to row {last_row_source}")
        progress_bar.progress(20)
        
        # Get unique values from column Y (starting from row 7 - data rows)
        unique_values = OrderedDict()
        for i in range(7, last_row_source + 1):
            cell_val = ws_source.cell(i, 25).value
            if cell_val is not None:
                cell_val = str(cell_val).strip()
                if cell_val != "":
                    unique_values[cell_val] = None
        
        unique_values_list = list(unique_values.keys())
        
        # Check if unique values found
        if len(unique_values_list) == 0:
            st.error("❌ No unique values found in column Y!")
            wb_source.close()
            return None
        
        status_text.text(f"✓ Found {len(unique_values_list)} unique values in column Y")
        progress_bar.progress(30)
        
        total_values = len(unique_values_list)
        
        # Loop through each unique value
        for idx, filter_val in enumerate(unique_values_list):
            progress = 30 + int((idx / total_values) * 60)
            progress_bar.progress(progress)
            status_text.text(f"🔄 Processing: {filter_val} ({idx + 1}/{total_values})")
            
            # Get all rows that match this filter value
            filtered_rows = []
            for j in range(7, last_row_source + 1):
                cell_val = ws_source.cell(j, 25).value
                if cell_val is not None and str(cell_val).strip() == filter_val:
                    filtered_rows.append(j)
            
            visible_row_count = len(filtered_rows)
            
            # Create folder with filter value name (clean invalid characters)
            clean_folder_name = clean_file_name(str(filter_val))
            new_folder_path = os.path.join(output_folder, clean_folder_name)
            
            if not os.path.exists(new_folder_path):
                os.makedirs(new_folder_path)
            
            # Process data in chunks of maxRows (547 data rows: 4 to 550)
            file_counter = 1
            dest_row = 4
            # FIX: serial_no is initialised once per filter value group and never
            # reset when a new split file is opened, so it continues across files.
            serial_no = 1
            wb_template = None
            ws_template = None
            
            for row_idx, j in enumerate(filtered_rows):
                
                # Check if we need to create a new file
                if wb_template is None or dest_row > max_rows:
                    
                    # Save and close previous template if exists
                    if wb_template is not None:
                        # Save file with filter value name
                        if file_counter == 1:
                            save_path = os.path.join(new_folder_path, f"{clean_folder_name}.xlsm")
                        else:
                            save_path = os.path.join(new_folder_path, f"{clean_folder_name}_{file_counter}.xlsm")
                        
                        wb_template.save(save_path)
                        wb_template.close()
                        
                        wb_template = None
                        ws_template = None
                        
                        file_counter += 1
                        dest_row = 4
                        # serial_no is NOT reset here — it continues across files
                        # for the same filter value group
                    
                    # Open template file
                    wb_template = load_workbook(template_path, keep_vba=True)
                    
                    if wb_template is None:
                        st.error("❌ Failed to open template file!")
                        break
                    
                    # Set worksheet to "Invoice Details" — find by name first,
                    # fall back to index 1, then index 0 if only one sheet exists
                    ws_template = None
                    if "Invoice Details" in wb_template.sheetnames:
                        ws_template = wb_template["Invoice Details"]
                    elif len(wb_template.worksheets) > 1:
                        ws_template = wb_template.worksheets[1]
                    elif len(wb_template.worksheets) == 1:
                        ws_template = wb_template.worksheets[0]
                    
                    if ws_template is None:
                        st.error("❌ Template worksheet 'Invoice Details' not found!")
                        if wb_template is not None:
                            wb_template.close()
                        break
                    
                    # Disable sheet protection so col A and all target cells can be written
                    ws_template.protection.sheet = False

                    # Clear existing data in template (A4:Y550, excluding T and V)
                    # A to S (columns 1-19)
                    for row in range(4, 551):
                        for col in range(1, 20):
                            ws_template.cell(row, col).value = None
                    
                    # U only (column 21)
                    for row in range(4, 551):
                        ws_template.cell(row, 21).value = None
                    
                    # W to Y (columns 23-25)
                    for row in range(4, 551):
                        for col in range(23, 26):
                            ws_template.cell(row, col).value = None
                
                # Copy columns B to Y (columns 2 to 25), SKIP T(20) and V(22)
                for k in range(2, 26):
                    # Skip column T (20) and V (22) as they are protected
                    if k != 20 and k != 22:
                        temp_value = ws_source.cell(j, k).value
                        ws_template.cell(dest_row, k).value = temp_value
                
                # Set serial number in column A
                ws_template.cell(dest_row, 1).value = serial_no
                serial_no += 1
                
                dest_row += 1
            
            # Save the last file for this filter value
            if wb_template is not None:
                # Save file with filter value name
                if file_counter == 1:
                    save_path = os.path.join(new_folder_path, f"{clean_folder_name}.xlsm")
                else:
                    save_path = os.path.join(new_folder_path, f"{clean_folder_name}_{file_counter}.xlsm")
                
                wb_template.save(save_path)
                wb_template.close()
                
                wb_template = None
                ws_template = None
        
        # Close source workbook
        wb_source.close()
        
        progress_bar.progress(90)
        status_text.text("📦 Creating ZIP file...")
        
        # Create ZIP file of output folder
        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for root, dirs, files in os.walk(output_folder):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, output_folder)
                    zip_file.write(file_path, arcname)
        
        zip_buffer.seek(0)
        
        progress_bar.progress(100)
        status_text.text(f"✅ Process completed! Files created for {len(unique_values_list)} unique values.")
        
        # Cleanup temp directory
        shutil.rmtree(temp_dir)
        
        return zip_buffer, len(unique_values_list)
        
    except Exception as e:
        st.error(f"❌ Error: {str(e)}")
        import traceback
        st.error(traceback.format_exc())
        return None

# Main UI
def main():
    inject_custom_css()

    # ---- Hero header ----
    st.markdown("""
        <div class='eds-hero'>
            <div class='eds-badge'>✨ Automated Workbook Splitter</div>
            <h1>Excel Data Splitter</h1>
            <p>Turn one messy assortment sheet into clean, template-formatted files —
            grouped, numbered, and zipped in a single click.</p>
        </div>
    """, unsafe_allow_html=True)

    # Create two columns for layout
    col1, col2 = st.columns([1, 1], gap="large")
    
    with col1:
        with st.container(border=True):
            st.markdown("""
            <div class='eds-card-title'>📁 File Upload</div>
            <div class='eds-card-sub'>Both files can be .xlsx or macro-enabled .xlsm workbooks</div>
            """, unsafe_allow_html=True)

            # Source file upload
            source_file = st.file_uploader(
                "Source File",
                type=['xlsm', 'xlsx'],
                help="Upload your main Excel file containing the data to be split"
            )
            
            # Template file upload
            template_file = st.file_uploader(
                "Template File",
                type=['xlsm', 'xlsx'],
                help="Upload the template file that will be used for output files"
            )
    
    with col2:
        with st.container(border=True):
            st.markdown("""
            <div class='eds-card-title'>⚙️ Settings</div>
            <div class='eds-card-sub'>Controls the row cap for each generated file</div>
            """, unsafe_allow_html=True)

            # Max rows input
            max_rows = st.number_input(
                "Maximum Rows per File",
                min_value=100,
                max_value=10000,
                value=550,
                step=50,
                help="Maximum number of rows to include in each output file"
            )
    
    # Process button
    if source_file and template_file:
        col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
        
        with col_btn2:
            process_button = st.button(
                "🚀 Start Processing",
                type="primary",
                use_container_width=True
            )
        
        if process_button:
            with st.container(border=True):
                # Progress indicators
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                # Process files
                result = process_excel_files(
                    source_file,
                    template_file,
                    max_rows,
                    progress_bar,
                    status_text
                )
            
            if result:
                zip_buffer, num_values = result
                
                # Success message
                st.success(f"✅ Successfully processed {num_values} unique values!")
                
                # Download button
                col_dl1, col_dl2, col_dl3 = st.columns([1, 2, 1])
                with col_dl2:
                    st.download_button(
                        label="📥 Download All Files (ZIP)",
                        data=zip_buffer,
                        file_name="Excel_Split_Output.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True
                    )
    else:
        st.info("👆 Please upload both source and template files to begin")
    
    # Footer
    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("""
    <div class='eds-footer'>
        <p>Built with <b>Streamlit</b> &nbsp;·&nbsp; Excel Data Processing Tool</p>
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()
