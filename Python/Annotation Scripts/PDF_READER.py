import os
import subprocess
import sys
import pdfplumber
import pandas as pd
import re
import shutil
import PyPDF2
import openpyxl
import time
import win32com.client
import xlsxwriter  # Ensure xlsxwriter is installed and imported
from xlsxwriter.utility import xl_rowcol_to_cell  # Import utility function


def is_valid_pdf(pdf_path):
    """Checks if the file is a valid, readable PDF and not empty."""
    try:
        # Check if the file is empty
        if os.path.getsize(pdf_path) == 0:
            print(f"Empty file detected: {pdf_path}")
            return False

        # Attempt to read the PDF
        with open(pdf_path, "rb") as f:
            reader = PyPDF2.PdfReader(f)
            if reader.pages:
                return True
    except (PyPDF2.errors.PdfReadError, PyPDF2.errors.EmptyFileError, FileNotFoundError):
        return False  # File is either corrupted, empty, or missing

    return False


def extract_info_for_filename(pdf_path, stop_word, version_pattern, masks=None):
    """Extracts text from first page until stop_word appears (case-insensitive),
       extracts (XXXX) pattern from second page only when top coordinate < 150,
       moves the first extracted word to the end,
       removes specified mask phrases (case-insensitive, exact match) before sanitization,
       and correctly appends the version number at the end."""

    extracted_text = []
    extracted_version = None

    with pdfplumber.open(pdf_path) as pdf:
        # Extract words from the first page until the stop_word is found (case insensitive)
        if len(pdf.pages) > 0:
            words = pdf.pages[0].extract_words()
            for word in words:
                if word['text'].lower() == stop_word.lower():
                    break  # Stop collecting words
                extracted_text.append(word['text'])

        # Extract (XXXX) pattern from the second page, only if top < 150
        if len(pdf.pages) > 1:
            page_height = pdf.pages[1].height  # Get page height
            words = pdf.pages[1].extract_words()

            for word in words:
                top = page_height - word['top']  # Convert PDF coordinates
                if top < 150:  # Only process text in the upper part of the page
                    match = version_pattern.search(word['text'])
                    if match:
                        extracted_version = match.group(1)
                        break  # Stop scanning after finding the first match

    # Move the first extracted word to the end (if there is at least one word)
    if extracted_text:
        first_word = extracted_text.pop(0)
        extracted_text.append(first_word)

    # Concatenate extracted words
    extracted_name = " ".join(extracted_text) if extracted_text else "UNKNOWN"

    # Remove all exact mask phrases (case insensitive)
    if masks:
        for mask in sorted(masks, key=len, reverse=True):  # Sort longest first
            extracted_name = re.sub(rf"(?i)\b{re.escape(mask)}\b", "", extracted_name, flags=re.IGNORECASE)

    # Remove extra spaces
    extracted_name = re.sub(r"\s+", " ", extracted_name).strip()

    # Sanitize: replace spaces and '-' with '_'
    final_name = re.sub(r"[\s\-]", "_", extracted_name)

    # Remove consecutive underscores and strip leading/trailing "_"
    final_name = re.sub(r"_+", "_", final_name).strip("_")

    # Append version number at the end if extracted
    if extracted_version:
        final_name = f"{final_name}_{extracted_version}"

    return final_name, extracted_version

### **Helper Function to Get the Root Directory**
def get_root_dir():
    # In Docker, use /mnt as root; otherwise use command-line arg or script directory
    if os.path.exists('/mnt'):
        return '/mnt'

    if len(sys.argv) > 1:  # If a command-line argument is given, use that as root
        return sys.argv[1]

    # Otherwise, default to the script's directory
    if getattr(sys, 'frozen', False):  # Running as an .exe
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))  # Running as a .py script


# Predefined share name mappings (no server name included)
SHARE_MAPPINGS = {
    r"\biowork": "W:",
    r"\biostat": "S:"
}

def transform_unc_to_mapped(unc_path):

    unc_path = unc_path.replace("/", "\\")  # Normalize slashes

    match = re.match(r"\\\\[^\\]+(\\\\[^\\]+)", unc_path)  # Ensure proper escaping
    if match:
        share_name = match.group(1)  # Extract `\share`

        # Check if the share name exists in the mappings
        for share_key, mapped_drive in SHARE_MAPPINGS.items():
            if share_name.lower().startswith(share_key.lower()):
                mapped_drive = mapped_drive.rstrip(":") + ":"  # Ensure it ends with ':'
                parts = unc_path.split("\\")
                if len(parts) > 2:
                    server_and_share = f"\\\\{parts[1]}{share_name}"
                    return unc_path.replace(server_and_share, mapped_drive, 1)

    return unc_path  # Return original if no match found

# Get the root directory
root_path = get_root_dir()
os.chdir(root_path)  # Change working directory to ensure correct file operations
print(f"Root Path: {root_path}")  # Debugging check

### **PARSER - Extracts text, bookmarks, and file version** ###
def extract_text_with_coordinates(pdf_path):
    """Extracts text with coordinates from the PDF."""
    data = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            page_height = page.height
            words = page.extract_words(x_tolerance=0.0001, y_tolerance=0.0001)  # Extract words individually

            for word in words:
                top = word['top']
                bottom = word['bottom']
                left = word['x0']
                right = word['x1']
                text = word['text']

                data.append([top, bottom, left, right, text, page_num])

    return data

def extract_version_number(pdf_path):
    """Extracts the version number (XXXX) from the second page, only considering text with top < 150."""
    version_pattern = re.compile(r"\((\d+)\)")  # Looks for (XXXX)
    file_version = None

    with pdfplumber.open(pdf_path) as pdf:
        if len(pdf.pages) > 1:
            page_height = pdf.pages[1].height
            words = pdf.pages[1].extract_words()

            for word in words:
                top = page_height - word['top']  # Convert to Excel coordinate system
                if top < 150:  # Only check words in the upper section of the page
                    match = version_pattern.search(word['text'])
                    if match:
                        file_version = match.group(1)
                        break  # Stop scanning after finding the first match

    return file_version or "UNKNOWN"

def resolve_page_number(page_ref, pdf_reader):
    """Finds the actual page number for a bookmark reference."""
    if page_ref is None:
        return None

    try:
        for page_number, page in enumerate(pdf_reader.pages, start=1):
            if hasattr(page, "indirect_ref") and page.indirect_ref == page_ref:
                return page_number  
    except Exception as e:
        print(f"Error resolving page number: {e}")

    return None  

def process_bookmarks(bookmarks, pdf_reader, parent_title=""):
    """Recursively extracts bookmarks and resolves their page numbers.
       Handles IndirectObject references in /Page entries."""
    
    bookmark_data = []
    
    for item in bookmarks:
        if isinstance(item, dict):  
            bookmark_title = item.get('/Title', 'Unknown Title')
            page_ref = item.get('/Page', None)

            page_number = None  

            if isinstance(page_ref, PyPDF2.generic.IndirectObject):
                try:
                    resolved_page = pdf_reader.get_object(page_ref)
                    if isinstance(resolved_page, dict) and '/Type' in resolved_page and resolved_page['/Type'] == '/Page':
                        page_number = resolve_page_number(page_ref, pdf_reader)  # Use resolve_page_number
                except Exception as e:
                    print(f"Error resolving IndirectObject for bookmark '{bookmark_title}': {e}")

            elif page_ref is not None:
                page_number = resolve_page_number(page_ref, pdf_reader)

            bookmark_data.append({
                "Bookmark": parent_title + bookmark_title,
                "aCrfPageNum": page_number  
            })

            children = item.get('children', [])
            bookmark_data.extend(process_bookmarks(children, pdf_reader, parent_title + bookmark_title + " - "))

        elif isinstance(item, list):  
            bookmark_data.extend(process_bookmarks(item, pdf_reader, parent_title))

    return bookmark_data

def extract_bookmarks(pdf_path):
    """Extracts bookmarks from a PDF using PyPDF2."""
    with open(pdf_path, "rb") as file:
        pdf_reader = PyPDF2.PdfReader(file)
        bookmarks = pdf_reader.outline if hasattr(pdf_reader, "outline") else []
        return process_bookmarks(bookmarks, pdf_reader)

def save_to_excel(text_data, bookmarks_data, file_version, excel_path):
    """Saves extracted data to an Excel file, applies ISNUMBER formula, and ensures recalculation before extracting values."""

    # Step 1: Write the initial Excel file with ISNUMBER formula
    with pd.ExcelWriter(excel_path, engine='xlsxwriter') as writer:
        df_text = pd.DataFrame(text_data, columns=['top', 'bottom', 'left', 'right', 'extracted_text', 'aCrfPageNum'])
        df_text['extracted_text'] = df_text['extracted_text'].astype(str)
        df_text['NumFlag'] = ""

        df_text.to_excel(writer, sheet_name="Text", index=False)

        workbook = writer.book
        worksheet = writer.sheets["Text"]

        extracted_text_col_index = df_text.columns.get_loc("extracted_text") + 1  # Convert Pandas index to Excel index
        numflag_col_index = df_text.columns.get_loc("NumFlag") + 1

        # Apply ISNUMBER formula dynamically
        for row_num in range(2, len(df_text) + 2):  
            cell = openpyxl.utils.get_column_letter(extracted_text_col_index) + str(row_num)
            formula_cell = openpyxl.utils.get_column_letter(numflag_col_index) + str(row_num)
            worksheet.write_formula(formula_cell, f'=ISNUMBER({cell})')

        if bookmarks_data:
            df_bookmarks = pd.DataFrame(bookmarks_data, columns=['Bookmark', 'aCrfPageNum'])
            df_bookmarks.to_excel(writer, sheet_name="Bookmarks", index=False)

    # Step 2: Open Excel silently to recalculate formulas and save properly
    try:
        excel = win32com.client.DispatchEx("Excel.Application")  # Use DispatchEx for reliability
        excel.Visible = False  # Keep Excel hidden
        excel.DisplayAlerts = False  # Prevent pop-ups
        excel.ScreenUpdating = False  # Hide any UI activity
        excel.EnableEvents = False  # Disable background event triggers
        excel.Interactive = False  # Prevents UI pop-ups due to interaction

        wb = excel.Workbooks.Open(os.path.abspath(excel_path))  # Open file
        wb.RefreshAll()  # Ensure any linked data updates
        excel.CalculateFull()  # Force full recalculation of formulas
        time.sleep(3)  # Allow time for recalculations

        # Check if workbook is still connected before saving
        if wb is not None:
            wb.Save()  # Save changes before closing
            wb.Close(SaveChanges=True)  # Ensure proper closing and saving

        excel.Interactive = True  # Re-enable interaction
        excel.EnableEvents = True  # Re-enable events
        excel.Quit()  # Fully exit Excel

    except pywintypes.com_error as e:
        print(f"WARNING: Excel crashed before saving. Error: {e}")
        if wb is not None:
            wb.Close(SaveChanges=False)  # Close without saving if an error occurred
        excel.Quit()

    # Step 3: Reopen the file using OpenPyXL to extract evaluated values
    wb = openpyxl.load_workbook(excel_path, data_only=True)  # Load evaluated values
    ws = wb["Text"]

    extracted_text_col = None
    numflag_col = None

    for col_index, col in enumerate(ws.iter_cols(1, ws.max_column), start=1):
        if col[0].value == "extracted_text":
            extracted_text_col = col_index
        elif col[0].value == "NumFlag":
            numflag_col = col_index

    if extracted_text_col and numflag_col:
        for row in range(2, ws.max_row + 1):  
            cell_value = ws.cell(row=row, column=extracted_text_col).value
            numflag_value = ws.cell(row=row, column=numflag_col).value

            # Store the evaluated NumFlag value
            if numflag_value in [True, 1]:  
                ws.cell(row=row, column=numflag_col, value=1)
            else:
                ws.cell(row=row, column=numflag_col, value=0)

    wb.save(excel_path)

### **Dual Output Helper Functions** ###
def ensure_dual_output_dirs(folder_name):
    """Creates the same folder structure in both artifacts and OUTPUT directories."""
    artifacts_path = os.path.join(root_path, 'artifacts', folder_name)
    output_path = os.path.join(root_path, 'netapp-volumes', 'OUTPUT', folder_name)

    os.makedirs(artifacts_path, exist_ok=True)
    os.makedirs(output_path, exist_ok=True)

    return artifacts_path, output_path

def copy_to_dual_outputs(source_file, folder_name, filename):
    """Copies a file to both artifacts and OUTPUT directories."""
    artifacts_dest = os.path.join(root_path, 'artifacts', folder_name, filename)
    output_dest = os.path.join(root_path, 'netapp-volumes', 'OUTPUT', folder_name, filename)

    shutil.copy2(source_file, artifacts_dest)
    shutil.copy2(source_file, output_dest)

### **MAIN - Processes PDFs and organizes them into folders** ###
def process_pdfs_in_directory():
    """Scans PDFs, extracts metadata for filenames and versions, and processes the files accordingly."""
    
    pdf_files = [f for f in os.listdir(root_path) if f.lower().endswith(".pdf")]
    extracted_filenames = {}  
    version_pattern = re.compile(r"\((\d+)\)")  
    processed_files = []  
    corrupted_files = []  
    corrupted_folder = os.path.join(root_path, "CORRUPTED_FILES")  
    file_versions = {}  

    # Pass 1: Extract sanitized names and versions for moving files
    for pdf_file in pdf_files:
        pdf_path = os.path.join(root_path, pdf_file)

        if not is_valid_pdf(pdf_path):
            print(f"Moving corrupted/empty PDF to {corrupted_folder}: {pdf_file}")
            os.makedirs(corrupted_folder, exist_ok=True)  
            shutil.move(pdf_path, os.path.join(corrupted_folder, pdf_file))  
            corrupted_files.append(pdf_file)  
            continue  

        sanitized_name, file_version = extract_info_for_filename(
            pdf_path, stop_word="ORION", version_pattern=version_pattern, masks=["CASE REPORT FORMS","CASE REPORT FORM"]
        )
        
        extracted_filenames[pdf_file] = sanitized_name
        file_versions[pdf_file] = file_version  

    # Pass 2: Process PDFs with original logic
    for pdf_file, sanitized_name in extracted_filenames.items():
        pdf_path = os.path.join(root_path, pdf_file)
        file_version = file_versions.get(pdf_file, "UNKNOWN")  

        print(f"Processing {pdf_file} (Version: {file_version})...")

        createxlsx = "ANNOTATE" in sanitized_name.upper()

        if bool(createxlsx):
            text_data = extract_text_with_coordinates(pdf_path)
            bookmarks_data = extract_bookmarks(pdf_path)

        folder_name = f"CRF_VER_{file_version}"
        output_filename = f"CRF_COORDINATES_{file_version}.xlsx"

        # Create folders in both output locations
        artifacts_path, output_path = ensure_dual_output_dirs(folder_name)
        folder_path = artifacts_path  # Primary working directory

        if bool(createxlsx):
            output_excel = os.path.join(folder_path, output_filename)
            save_to_excel(text_data, bookmarks_data, file_version, output_excel)
            # Copy Excel to OUTPUT directory
            copy_to_dual_outputs(output_excel, folder_name, output_filename)

        new_pdf_filename = f"{sanitized_name}.pdf"
        new_pdf_path = os.path.join(folder_path, new_pdf_filename)
        shutil.move(pdf_path, new_pdf_path)
        # Copy PDF to OUTPUT directory
        copy_to_dual_outputs(new_pdf_path, folder_name, new_pdf_filename)

        processed_files.append(new_pdf_filename)

    if processed_files:
        print("\nProcessing complete.")
        print(f"Processed files moved: {processed_files}")
    else:
        print("\nNo valid PDFs were processed.")

    if corrupted_files:
        print("\nThe following files were identified as corrupted/malfunctioning and moved to 'CORRUPTED_FILES':")
        for file in corrupted_files:
            print(f"- {file}")

def find_root_folder(start_path, root_folder_name="DATA"):
    """Find the root folder (ROOTFOLDER) from the given path, case insensitive."""
    current_path = os.path.abspath(start_path)
    
    while current_path:
        if os.path.basename(current_path).lower() == root_folder_name.lower():
            ravefolder=os.path.join(current_path, "Specifications", "Rave")
            print(f"Rave specification folder mapped as: {ravefolder}")
            return ravefolder
        
        parent = os.path.dirname(current_path)
        if parent == current_path:  # Reached filesystem root
            break
        current_path = parent

    return start_path

def get_crf_folders(root_path):
    """Scan CRF_VER_xxxx folders and extract their version numbers, case insensitive."""
    crf_folders = {}

    for folder_name in os.listdir(root_path):
        folder_path = os.path.join(root_path, folder_name)
        if os.path.isdir(folder_path):
            match = re.match(r"(?i)^CRF_VER_(\d+)$", folder_name)  # Case insensitive match
            if match:
                version_number = match.group(1)
                crf_folders[version_number] = folder_path
   
    return crf_folders

def copy_matching_xlsx_files(xlsx_folder, crf_folders):
    """Copy matching .xlsx files from XLSXFOLDER to corresponding CRF_VER_xxxx folders, only if not already present."""
    if not os.path.exists(xlsx_folder):
        print(f"XLSX folder not found: {xlsx_folder}")
        return

    matched_files = 0  # Counter for new files copied
    already_inplace = 0  # Counter for files that were already in place

    for xlsx_file in os.listdir(xlsx_folder):
        if xlsx_file.lower().endswith(".xlsx"):
            # Fix regex to properly capture version numbers in parentheses
            # match = re.search(r"_\((\d+)\)\.xlsx$", xlsx_file, re.IGNORECASE)
            match = re.search(r"\((\d+)\)\.xlsx$", xlsx_file, re.IGNORECASE)  
            if match:
                version_number = match.group(1)
                if version_number in crf_folders:
                    source_path = os.path.join(xlsx_folder, xlsx_file)
                    destination_path = os.path.join(crf_folders[version_number], f"AL_SHEET_{version_number}.xlsx")
                    # **Only copy if the file does not already exist**
                    if not os.path.exists(destination_path):
                        shutil.copy(source_path, destination_path)
                        print(f"Copied {xlsx_file} to {destination_path}")
                        matched_files += 1
                    else:
                        already_inplace += 1

    # Print different messages based on results
    if matched_files == 0 and already_inplace == 0:
        print("No new AL SHEET files copied. No matching versions found.")

    if matched_files == 0 and already_inplace != 0:
        print("No new AL SHEET files copied. All files already exist in destination.")

    if matched_files > 0:
        print(f"Successfully copied {matched_files} new AL SHEET file(s). {already_inplace} AL SHEET file(s) were already in place.")

def process_xlsx_files(root_path):
    """Finds ROOTFOLDER, gets CRF_VER_xxxx folders, and copies matching XLSX files (case insensitive)."""
    xlsx_folder = find_root_folder(root_path)
    
    if not xlsx_folder:
        print("Could not locate specification folder.")
        return

    crf_folders = get_crf_folders(root_path)
    copy_matching_xlsx_files(xlsx_folder, crf_folders)

# Run the script
if __name__ == "__main__":
    print("Starting to scan CRF PDF files...")
    process_pdfs_in_directory()
    print("Starting to scan Rave AL Sheets...")
    process_xlsx_files(root_path)
    
    # Prevent the console from closing immediately
    #input("\nProcess completed. Press Enter to exit...")
