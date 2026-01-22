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
    page_icon="📊",
    layout="wide"
)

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
            serial_no = 1
            wb_template = None
            ws_template = None
            
            for row_idx, j in enumerate(filtered_rows):
                
                # Check if we need to create a new file
                if dest_row == 4 or (dest_row > max_rows and serial_no <= visible_row_count):
                    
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
                    
                    # Open template file
                    wb_template = load_workbook(template_path, keep_vba=True)
                    
                    if wb_template is None:
                        st.error("❌ Failed to open template file!")
                        break
                    
                    # Set worksheet to "Invoice Details" (2nd sheet)
                    try:
                        ws_template = wb_template.worksheets[1]  # 2nd position (0-indexed)
                    except:
                        st.error("❌ Template worksheet 'Invoice Details' not found!")
                        if wb_template is not None:
                            wb_template.close()
                        break
                    
                    if ws_template is None:
                        st.error("❌ Template worksheet 'Invoice Details' not found!")
                        if wb_template is not None:
                            wb_template.close()
                        break
                    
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
                
                # Stop if we've reached row 550
                if dest_row > max_rows:
                    dest_row = 4  # Reset for next file
            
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
    # Header
    st.title("📊 Excel Data Splitter")
    st.markdown("---")
    st.markdown("""
    <div style='background-color: #f0f2f6; padding: 20px; border-radius: 10px; margin-bottom: 20px;'>
        <h4 style='margin: 0; color: #1f77b4;'>ℹ️ How it works</h4>
        <p style='margin: 10px 0 0 0;'>
            This tool splits your Excel data based on unique values in <b>Column Y</b>. 
            Each unique value gets its own folder with filtered data in the template format.
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    # Create two columns for layout
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("📁 File Upload")
        
        # Source file upload
        source_file = st.file_uploader(
            "Upload Source File (.xlsm)",
            type=['xlsm'],
            help="Upload your main Excel file containing the data to be split"
        )
        
        # Template file upload
        template_file = st.file_uploader(
            "Upload Template File (.xlsm)",
            type=['xlsm'],
            help="Upload the template file that will be used for output files"
        )
    
    with col2:
        st.subheader("⚙️ Settings")
        
        # Max rows input
        max_rows = st.number_input(
            "Maximum Rows per File",
            min_value=100,
            max_value=10000,
            value=550,
            step=50,
            help="Maximum number of rows to include in each output file"
        )
        
        st.markdown("<br>", unsafe_allow_html=True)
    
    # Process button
    st.markdown("---")
    
    if source_file and template_file:
        col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
        
        with col_btn2:
            process_button = st.button(
                "🚀 Start Processing",
                type="primary",
                use_container_width=True
            )
        
        if process_button:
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
    st.markdown("---")
    st.markdown("""
    <div style='text-align: center; color: #888; padding: 20px;'>
        <p>Made with ❤️ using Streamlit | Excel Data Processing Tool</p>
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()