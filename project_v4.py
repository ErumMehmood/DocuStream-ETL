'''
pip install spacy

Download the model manually:

Open this link in your browser:
https://github.com/explosion/spacy-models/releases/download/en_core_web_sm-3.8.0/en_core_web_sm-3.8.0.tar.gz
Save the .tar.gz file in a known location.
Install it manually using pip:

Open your terminal or command prompt and navigate to the folder where you saved the file.
Run the following command in command prompt:

pip install en_core_web_sm-3.8.0.tar.gz

inputs:
Burnet County Deed.pdf
Dekalb County Deed.pdf

----------------------------------
for table extraction
----------------------------------
Required libraries:
pip install pymupdf pandas openpyxl tabula-py camelot-py[cv]


Sample input:
Bell County- Tax Data.pdf
Bexar County - March 2025.pdf

Output:
one excel file with one tab/sheet contianing all tables

-------------------------------------
input all together:
Burnet County Deed.pdf, Dekalb County Deed.pdf, Bell County- Tax Data.pdf, Bexar County - March 2025.pdf
'''

import fitz  # PyMuPDF for text PDFs
#import pymupdf
import pdfplumber  # Alternative text extraction
import camelot  # Table extraction
import re
#import spacy
import pandas as pd
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment

'''
Installation requirements for OCR:
pip install pytesseract pdf2image pandas pillow
For Windows users, download and install Tesseract OCR and
set the path in the script.

STEP1:
Follow the instructions given in this video to install Tesseract OCR
https://www.youtube.com/watch?v=HNCypVfeTdw&t=0s

https://github.com/tesseract-ocr/tesseract?tab=readme-ov-file#installing-tesseract

STEP2:
If using Windows, also install Poppler (needed by pdf2image):

Download Poppler from: https://github.com/oschwartz10612/poppler-windows/releases/
Extract it to a folder (e.g., C:\poppler-23.07.0\)
Add the bin folder to your system PATH.

SAMPLE INPUT:

Burnet - Another Format Example.pdf


'''

import pytesseract
from pdf2image import convert_from_path
from PIL import Image

# Set Tesseract OCR path if needed (for Windows)
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Set Poppler path (for Windows only)
poppler_path = r"D:\Softwares\poppler\Release-24.08.0-0\poppler-24.08.0\Library\bin"

# Function to extract text from image-based PDFs
def extract_text_from_image_pdf(pdf_path):
    images = convert_from_path(pdf_path, poppler_path=poppler_path)
    text = ""

    for i, image in enumerate(images):
        #print(f"Processing page {i+1}...")

        # Extract text from image using Tesseract OCR
        text += pytesseract.image_to_string(image) + "\n"
    
    return text

# Load English NLP model
# nlp = spacy.load("en_core_web_sm")

output_dir = r"C:\Outputs"

# Function to extract text from PDFs
def extract_text(pdf_path):
    text = ""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        print(f"Error processing {pdf_path}: {e}")
    return text



# Function to check if a PDF contains tables
def contains_tables(pdf_path):
    try:
        tables = camelot.read_pdf(pdf_path, pages="1", flavor="lattice")  # Check first page for tables
        return len(tables) > 0  # Return True if tables are detected
    except:
        return False  # Return False if an error occurs

# Function to extract named entities from text for Burnet County
def extract_entities(text):
    extracted_info = {
        "Address": "",
        "Date": "",
        "Time": "",
        "Legal Address": "",
        "Instrument to be Foreclosed": "",
        "Mortgage Servicer Information": ""
    }

    # Regex patterns to extract required fields
    patterns = {
        "Address": r"(\d{1,5}\s[\w\s.]+,\s*\w{2}\s*\d{5})",  # Matches "706 N. VANDERVEER STREET BURNET, TX 78611"
        "Date": r"Date:\s*(\w+\s\d{1,2},\s\d{4})",  # Matches "March 04, 2025"
        "Time": r"Time:\s*.*?(\d{1,2}:\d{2}\s*[APM]{2})",  # Matches "1:00 PM"
        "Legal Address": r"BEING ALL OF THE[\s\S]*?DEED RECORDS OF BURNET COUNTY, TEXAS,",
        "Instrument to be Foreclosed": r"Instrument to be foreclosed.*?dated\s*([\w\s,]+?)\s*and recorded in Document\s*VOLUME\s*(\d+),\s*PAGE\s*(\d+)",  # Matches "Deed of Trust or Contract Lien dated July 31, 2006 and recorded in Document VOLUME 1449, PAGE 0739"
        #"Instrument to be Foreclosed": r'(?i)(Instrument to be Foreclosed:?)\s*(.*)',
        "Mortgage Servicer Information": r"(c/o\s+[\w\s,]+BANK[\s\S]+?\d{5}(?:-\d{4})?)"
    }

    for key, pattern in patterns.items():
        match = re.search(pattern, text)
        if match:
            extracted_info[key] = match.group(0).strip()

    return extracted_info

def extract_burnet_entities(text):
    #print(text)
    extracted_info = {
        "County": "",
        "Instrument No": "",
        "Mortgage Servicer": "",
        "Mortgage Servicer’s Address": "",
        "Property Address": "",
        "Date of Sale": "",
        "Time": "",
        "Original Mortgagor/Grantor": "",
        "Legal Description of Property to be Sold": "",
        "Instrument to be Foreclosed": ""
    }

    # doc = nlp(text)
    #print(doc)
    '''
    # Print Named Entities
    for ent in doc.ents:
        print(f"{ent.text} -> {ent.label_}")
    
    '''
    # **Fix County Name Extraction (Handles "Burnet County Clerk" issue)**
    county_pattern = re.search(r'(?i)(\b[A-Za-z]+\b)\s+County\s+Clerk', text)
    if county_pattern:
        extracted_info["County"] = county_pattern.group(1).strip().upper()


    # **Extract Instrument Number**
    instrument_pattern = re.search(r'(?i)Instrument\s*No[:\s]+(\d+)', text)
    if instrument_pattern:
        extracted_info["Instrument No"] = instrument_pattern.group(1).strip()

    # **Extract Mortgage Servicer**
    mortgage_servicer_pattern = re.search(r'(?i)Mortgage Servicer\s*:\s*([A-Z\s]+)', text)
    if mortgage_servicer_pattern:
        extracted_info["Mortgage Servicer"] = mortgage_servicer_pattern.group(1).strip().upper()

    # **Extract Mortgage Servicer's Address**
    mortgage_address_pattern = re.search(r'(?i)Mortgage Servicer’s Address\s*:\s*([\w\s,.]+)', text)
    if mortgage_address_pattern:
        extracted_info["Mortgage Servicer’s Address"] = mortgage_address_pattern.group(1).strip().upper()

    # **Extract Property Address**
    property_address_pattern = re.search(r'(?i)(Property Address/Mailing Address:?)\s*([\w\s,.]+)', text)
    if property_address_pattern:
        extracted_info["Property Address"] = property_address_pattern.group(2).strip().upper()

    # **Extract Date of Sale**
    date_sale_pattern = re.search(r'(?i)Date of Sale[:\s]+([\w\s\d,-]+)', text)
    if date_sale_pattern:
        extracted_info["Date of Sale"] = date_sale_pattern.group(1).strip()

    # **Extract Time**
    time_pattern = re.search(r'(?i)Earliest time Sale will begin\s*[:\s]+([\w\s\d,:APM]+)', text)
    if time_pattern:
        extracted_info["Time"] = time_pattern.group(1).strip()

    
    # **Extract Original Mortgagor/Grantor (Fixing Multiple Names Issue)**
    grantor_pattern = re.search(r'(?i)Original Mortgagor/Grantor[:\s]+([\w\s,;]+)', text)
    if grantor_pattern:
        extracted_info["Original Mortgagor/Grantor"] = re.sub(r'\s{2,}', ' ', grantor_pattern.group(1).strip())

            

    # **Extract Legal Description of Property to be Sold**
    legal_description_pattern = re.search(r'(?i)Legal Description of Property to be Sold[:\s]+([\w\s,()]+)', text)
    if legal_description_pattern:
        extracted_info["Legal Description of Property to be Sold"] = legal_description_pattern.group(1).strip()

    # **Improved Extraction for "Instrument to be Foreclosed"**
    foreclosure_patterns = [
        r'(?i)Instrument to be Foreclosed\s*[:\s]+([\w\s,.]+)',  # Standard pattern
        r'(?i)Secures:\s*(.*?)\s*(executed by|and payable to)',  # Capture full "Secures:" section
    ]

    for pattern in foreclosure_patterns:
        match = re.search(pattern, text, re.DOTALL)  # Use DOTALL to capture multi-line text
        if match:
            extracted_info["Instrument to be Foreclosed"] = match.group(1).strip()
            break  # Stop after first match

      
    return extracted_info

# Function to extract tables and save to Excel
def extract_tables_and_save(pdf_path):
    try:
        # Extract tables from each PDF
        tables = camelot.read_pdf(pdf_path, pages="all", flavor="lattice")  # Use 'stream' if tables have no clear borders

        if len(tables) == 0:  # Check if tables are detected
            print(f"No tables found in {pdf_path}. Skipping...")
            return
        # extract only filename from complete path
        pdf_name = pdf_path.split('/')[-1].split('.')[0] 

        # Create the directory if it does not exist
        os.makedirs(output_dir, exist_ok=True)
        # Get the current date and time in "YYYYMMDD_HHMM" format
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        output_path = os.path.join(output_dir, f"{pdf_name}-{timestamp}.xlsx")
        
        # Create a single DataFrame for all tables
        all_tables = []  # List to store DataFrames
        header = None  # Track the first occurrence of a header
        keywords_to_remove = ["RESALES", "OFFERED FOR SALE", "PURSUANT TOSECTION"]  # Keywords to filter out


        for i, table in enumerate(tables):
            df = table.df  # Extract table as a DataFrame
            

            # Identify and remove repeated headers while keeping the first header
            if header == None:  
                header = df.iloc[0].tolist()  # Store first row as header
                
                
                df.columns = header  # Set column names
                df = df[1:].reset_index(drop=True)  # Remove header row from data
            else:
                df.columns = header  # Assign same header to all tables
                df = df[1:].reset_index(drop=True)  # Remove repeated headers

                
                
            # **Remove rows that contain only text and match keywords**
            def is_unwanted_row(row):
                row_text = " ".join(row.astype(str)).strip().upper()  # Convert row to string, remove spaces, and make uppercase
                if any(keyword in row_text for keyword in keywords_to_remove):  # Check for keywords
                    return True
                # Remove rows that contain only text (no numbers, no valid table data)
                if not any(char.isdigit() for char in row_text):  
                    return True
                return False

            df = df[~df.apply(is_unwanted_row, axis=1)]  # Apply filter to remove unwanted rows

            all_tables.append(df)  # Append to list
            
        # Concatenate all tables with blank row separator
        final_df = pd.concat(all_tables, ignore_index=True)

        # Save all tables to the same sheet
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            final_df.to_excel(writer, index=False, header=True, sheet_name="All Tables")
            
        # **Auto-adjust column widths in Excel**
        wb = load_workbook(output_path)
        ws = wb.active  # Get the first sheet

        fixed_width =30 # Set a reasonable fixed column width

        for col in ws.columns:
            col_letter = col[0].column_letter  # Get column letter (e.g., A, B, C)
            ws.column_dimensions[col_letter].width = fixed_width  # Set fixed width

            # Apply wrap text to all cells in the column
            for cell in col:
                cell.alignment = Alignment(wrapText=True, vertical='top')  # Enable wrap text

        wb.save(output_path)  # Save the formatted file


        print(f"All tables extracted and saved in {output_path} successfully.")
    
    except FileNotFoundError:
        print(f"Error: The file '{pdf_path}' was not found. Skipping to the next file...")
    except Exception as e:
        print(f"An unexpected error occurred with file '{pdf_path}': {e}. Skipping...")

# Function to extract text or image and save named entities
def extract_text_and_save(pdf_path): # for Burnet County
    text = extract_text(pdf_path)
    if text == "":
        text = extract_text_from_image_pdf(pdf_path)
        #print(text)
        extracted_info = extract_burnet_entities(text)
    else:
        extracted_info = extract_entities(text)

    pdf_name = os.path.basename(pdf_path).split('.')[0]
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    output_path = os.path.join(output_dir, f"{pdf_name}-{timestamp}.xlsx")

    output_df = pd.DataFrame([extracted_info])
    
    # Save all tables to the same sheet
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, header=True, sheet_name="text-extract")
      
    # **Auto-adjust column widths in Excel**
    wb = load_workbook(output_path)
    ws = wb.active  # Get the first sheet

    fixed_width =30 # Set a reasonable fixed column width

    for col in ws.columns:
        col_letter = col[0].column_letter  # Get column letter (e.g., A, B, C)
        ws.column_dimensions[col_letter].width = fixed_width  # Set fixed width

        # Apply wrap text to all cells in the column
        for cell in col:
            cell.alignment = Alignment(wrapText=True, vertical='top')  # Enable wrap text

    wb.save(output_path)  # Save the formatted file

    

def extract_dekalb_county(pdf_path):
    extracted_data = []
    headings = []
    top_headers = []

    try:
        with pdfplumber.open(pdf_path) as pdf:
            all_text = []
            
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    all_text.extend(text.split("\n"))  # Collect all lines from all pages
            
            # Extract top three headings
            top_headers = all_text[:3]  # Get the first three lines from full document

            # Define regex patterns
            ref_num_pattern = re.compile(r'^(\d{2}\s?[A-Z]{2}\s?\d{2,3})\s(.*)')  # Extracts "24 FC 54" and About
            status_pattern = re.compile(r'(Cancelled\s\d{2}/\d{2}/\d{2}|Cont\.?\sto\s\d{2}/\d{2}/\d{2})', re.IGNORECASE)
            address_pattern = re.compile(r'\b\d{1,5}\s[\w\s]+(?:Street|St\.?|Avenue|Ave\.?|Road|Rd\.?|Drive|Dr\.?|Lane|Ln\.?|Court|Ct\.?|Boulevard|Blvd\.?|'
                                          r'Parkway|Pkwy\.?|Place|Pl\.?|Way|Circle|Cir\.?)\s[\w\s]+,\s\w{2}\s\d{5}\b')

            #lines = input_text.strip().split("\n")

            extracted_data = []
            current_case = {"Ref Num": "", "About": "", "Status": "", "Name": "", "Address": ""}
            capturing_about = False  # Flag to track multi-line "About" descriptions
            about_line_count = 0  # Counter to ensure "About" spans max two lines

            for i, line in enumerate(all_text):
                ref_num_match = ref_num_pattern.match(line)
                if ref_num_match:
                    # Save previous case if exists
                    if current_case["Ref Num"]:
                        extracted_data.append(current_case.copy())

                    # Start a new case
                    current_case = {
                        "Ref Num": ref_num_match.group(1),
                        "About": ref_num_match.group(2).strip(),
                        "Status": "",
                        "Name": "",
                        "Address": ""
                    }
                    capturing_about = True  # Start capturing multi-line About section
                    about_line_count = 1  # Reset line counter
                    continue

                # Continue capturing multi-line "About" text (max 2 lines)
                if capturing_about and about_line_count < 2:
                    status_match = status_pattern.search(line)
                    address_match = address_pattern.search(line)

                    if not status_match and not address_match:
                        current_case["About"] += " " + line.strip()
                        about_line_count += 1
                        continue  # Continue capturing About text

                capturing_about = False  # Stop capturing About after 2 lines

                # Capture Status if present
                status_match = status_pattern.search(line)
                if status_match:
                    current_case["Status"] = status_match.group()
                    line = line.replace(status_match.group(), "").strip()  # Remove status from line

                # Capture Name and Address
                address_match = address_pattern.search(line)
                if address_match:
                    current_case["Address"] = address_match.group()
                    current_case["Name"] = line.replace(address_match.group(), "").strip()  # Remove address from line
                else:
                    if current_case["Name"] == "":
                        current_case["Name"] = line.strip()

            # Save last case
            if current_case["Ref Num"]:
                extracted_data.append(current_case)

            # Convert extracted data into a DataFrame
            df = pd.DataFrame(extracted_data, columns=["Ref Num", "About", "Status", "Name", "Address"])

            # Save the extracted data to an Excel file
            os.makedirs(output_dir, exist_ok=True)  # Ensure output directory exists
            timestamp = datetime.now().strftime("%Y%m%d_%H%M")  # Generate timestamp for unique filename
            output_path = os.path.join(output_dir, f"DeKalb_County_{timestamp}.xlsx")

            # **Convert top headers to a DataFrame (for merging in Excel)**
            top_headers_df = pd.DataFrame(top_headers)
            
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                #df.to_excel(writer, index=False, sheet_name="Formatted Data")
                top_headers_df.to_excel(writer, index=False, header=False, sheet_name="Structured Data")  # Save merged headers
                df.to_excel(writer, index=False, header=True, startrow=len(top_headers) + 1, sheet_name="Structured Data")  # Save table below


            # **Apply Merging & Formatting in Excel**
            wb = load_workbook(output_path)
            ws = wb.active  # Get the first sheet

            # Merge the top three header rows across all five columns
            for row_num in range(1, 4):  # Excel row indexing starts from 1
                ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=5)
                merged_cell = ws.cell(row=row_num, column=1)
                merged_cell.alignment = Alignment(horizontal="center", vertical="center")

            # **Fix: Handle merged cells when adjusting column widths**
            for col_cells in ws.iter_cols(min_col=1, max_col=5, min_row=4, max_row=ws.max_row):  # Start from row 4 (column headers)
                col_letter = col_cells[0].column_letter  # Get column letter safely

                ws.column_dimensions[col_letter].width = 25  # Set a reasonable fixed width
                for cell in col_cells:
                    if cell.row < 4:  # Skip merged header cells
                        continue
                    cell.alignment = Alignment(wrapText=True, vertical="top")  # Enable wrap text

            wb.save(output_path)  # Save the formatted file

            print(f"Extracted and formatted data saved to {output_path}")
            
    except FileNotFoundError:
        print(f"Error: The file '{pdf_path}' was not found. Skipping to the next file...")
    except Exception as e:
        print(f"An unexpected error occurred with file '{pdf_path}': {e}. Skipping...")


def extract_bexar_county(pdf_path):
    """
    Extracts tables from a PDF file and saves them in an Excel file,
    ensuring that repeated headers are removed.
    """
    try:
        # Read tables from PDF using 'lattice' method (for structured tables)
        tables = camelot.read_pdf(pdf_path, pages="all", flavor="lattice")

        if len(tables) == 0:
            print(f"No tables found in {pdf_path}. Skipping...")
            return

        # Extract PDF file name
        pdf_name = os.path.basename(pdf_path).split('.')[0]

        os.makedirs(output_dir, exist_ok=True)

        # Get the current date and time in "YYYYMMDD_HHMM" format
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        output_path = os.path.join(output_dir, f"{pdf_name}_tables_{timestamp}.xlsx")

        # Initialize a list to store tables
        all_tables = []
        header = None  # Track the first occurrence of a header
        top_headers = []  # Store the first three rows as merged rows

        for i, table in enumerate(tables):
            df = table.df  # Extract table as DataFrame

            # **Store the first three rows separately to create merged rows**
            if i == 0:  # Only extract from the first table
                top_headers.append([' '.join(df.iloc[0].dropna().astype(str))])  # First merged row
                top_headers.append([' '.join(df.iloc[1].dropna().astype(str))])  # Second merged row
                top_headers.append([' '.join(df.iloc[2].dropna().astype(str))])  # Third merged row
                
                # Extract actual column headers from the fourth row
                header = df.iloc[3].tolist()

                df.columns = header  # Set column names
                df = df[4:].reset_index(drop=True)  # Remove the first four rows from data
            else:
                df.columns = header  # Assign the same header to all tables
                df = df[4:].reset_index(drop=True)  # Remove repeated headers

            # Append processed table to the list
            all_tables.append(df)

        # **Concatenate all tables into a single DataFrame**
        final_df = pd.concat(all_tables, ignore_index=True)

        # **Convert top headers to a DataFrame (for merging in Excel)**
        top_headers_df = pd.DataFrame(top_headers)


        # **Save the final structured data to an Excel file**
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            top_headers_df.to_excel(writer, index=False, header=False, sheet_name="Structured Data")  # Save merged headers
            final_df.to_excel(writer, index=False, header=True, startrow=len(top_headers) + 1, sheet_name="Structured Data")  # Save table below

        # **Apply Merging & Formatting in Excel**
        wb = load_workbook(output_path)
        ws = wb.active  # Get the first sheet

        # Merge the top three header rows across all five columns
        for row_num in range(1, 4):  # Excel row indexing starts from 1
            ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=5)
            merged_cell = ws.cell(row=row_num, column=1)
            merged_cell.alignment = Alignment(horizontal="center", vertical="center")

        # **Fix: Handle merged cells when adjusting column widths**
        for col_cells in ws.iter_cols(min_col=1, max_col=5, min_row=4, max_row=ws.max_row):  # Start from row 4 (column headers)
            col_letter = col_cells[0].column_letter  # Get column letter safely

            ws.column_dimensions[col_letter].width = 25  # Set a reasonable fixed width
            for cell in col_cells:
                if cell.row < 4:  # Skip merged header cells
                    continue
                cell.alignment = Alignment(wrapText=True, vertical="top")  # Enable wrap text

        wb.save(output_path)  # Save the formatted file
        print(f"Processed table saved as {output_path}")

    except FileNotFoundError:
        print(f"Error: The file '{pdf_path}' was not found. Skipping to the next file...")
    except Exception as e:
        print(f"An unexpected error occurred with file '{pdf_path}': {e}. Skipping...")


# Function to determine county name from PDF filename
def get_county_name_from_filename(pdf_path):
    filename = os.path.basename(pdf_path).lower()
    
    # Check for specific county names
    if "bell" in filename:
        return "bell"
    elif "dekalb" in filename:
        return "dekalb"
    elif "burnet" in filename:
        return "burnet"
    elif "bexar" in filename:
        return "bexar"
    else:
        return "unknown"

#----------------
# Main Execution
#----------------
pdf_paths = input("Enter PDF file paths separated by commas:\n").split(',')
pdf_paths = [path.strip() for path in pdf_paths]



for pdf_path in pdf_paths:
    print(f"\nProcessing {pdf_path}...")
    # Extract county name from filename
    county_name = get_county_name_from_filename(pdf_path)

    if county_name == "bell":  
        #print(f"Tables detected in {pdf_path}, extracting tables...")
        extract_tables_and_save(pdf_path)
    elif county_name == "dekalb":
        extract_dekalb_county(pdf_path)
    elif county_name == "bexar":
        extract_bexar_county(pdf_path)
    elif county_name == "burnet":
        #print(f"No tables found in {pdf_path}, extracting text data instead...")
        extract_text_and_save(pdf_path)
    else:
        print("Unknown county-No processing possible")

print("\nProcessing complete for all input files.")
