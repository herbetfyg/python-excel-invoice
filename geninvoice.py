import pandas as pd
import glob
import os
from fpdf import FPDF
from datetime import datetime

# --- CONFIGURATION ---
INPUT_FOLDER = 'data_franchise/'  # Folder containing the source Excel files
OUTPUT_FOLDER = 'invoices/'       # Folder to save the generated PDFs
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# --- STEP 1: DATA CONSOLIDATION ---
def consolidate_data(folder_path):
    """
    Reads all Excel files in the specified folder, iterates through every sheet,
    and merges them into a single pandas DataFrame.
    """
    all_data = []
    # Find all .xlsx files in the folder
    files = glob.glob(os.path.join(folder_path, "*.xlsx"))
    
    print(f"Found {len(files)} spreadsheet file(s).")
    
    for file in files:
        # Read all sheets within a file (sheet_name=None reads all tabs)
        try:
            xls = pd.read_excel(file, sheet_name=None)
            
            for sheet_name, df in xls.items():
                # Add source metadata for audit trails (optional but recommended)
                df['Source_File'] = os.path.basename(file)
                df['Source_Sheet'] = sheet_name
                all_data.append(df)
        except Exception as e:
            print(f"Error reading file {file}: {e}")
            
    # Concatenate all data into one Master DataFrame
    if all_data:
        master_df = pd.concat(all_data, ignore_index=True)
        return master_df
    else:
        return pd.DataFrame()

# --- STEP 2: PDF GENERATION ---
class PDFInvoice(FPDF):
    def header(self):
        # Logo placeholder (uncomment if a logo file exists)
        # self.image('logo.png', 10, 8, 33)
        self.set_font('Arial', 'B', 16)
        self.cell(0, 10, 'FRANCHISE INVOICE', 0, 1, 'C')
        self.ln(10)

    def footer(self):
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.cell(0, 10, f'Page {self.page_no()}', 0, 0, 'C')

    def invoice_body(self, franchisee_name, data):
        self.set_font('Arial', '', 12)
        self.cell(0, 10, f'To: {franchisee_name}', 0, 1)
        self.cell(0, 10, f'Date Generated: {datetime.now().strftime("%Y-%m-%d")}', 0, 1)
        self.ln(5)

        # Table Header
        self.set_font('Arial', 'B', 10)
        self.cell(80, 10, 'Item Description', 1)
        self.cell(30, 10, 'Qty', 1, 0, 'C')
        self.cell(40, 10, 'Unit Price', 1, 0, 'R')
        self.cell(40, 10, 'Total', 1, 1, 'R')

        # Table Rows
        self.set_font('Arial', '', 10)
        total_bill = 0
        
        for index, row in data.iterrows():
            item_name = str(row['Item Description'])
            qty = str(row['Qty'])
            # Formatting numbers (e.g., 5,000)
            price = f"{row['Unit Price']:,.0f}" 
            total = row['Total Amount']
            total_fmt = f"{total:,.0f}"
            
            self.cell(80, 10, item_name, 1)
            self.cell(30, 10, qty, 1, 0, 'C')
            self.cell(40, 10, price, 1, 0, 'R')
            self.cell(40, 10, total_fmt, 1, 1, 'R')
            
            total_bill += total

        # Grand Total
        self.ln(0)
        self.set_font('Arial', 'B', 10)
        self.cell(150, 10, 'GRAND TOTAL', 1, 0, 'R')
        self.cell(40, 10, f"{total_bill:,.0f}", 1, 1, 'R')

# --- MAIN EXECUTION ---
try:
    # 1. Load Data
    print("Reading and consolidating data...")
    df_master = consolidate_data(INPUT_FOLDER)
    
    if df_master.empty:
        print("No data found. Please ensure Excel files are in the input folder.")
        exit()

    # 2. Grouping by Franchisee
    # Assuming 'Franchisee Name' is the column to group by
    franchisees = df_master['Franchisee Name'].unique()
    print(f"Found {len(franchisees)} unique franchisee(s).")

    # 3. Generate Invoice Loop
    for franchise in franchisees:
        print(f"Generating invoice for: {franchise}")
        
        # Filter data for this specific franchise
        franchise_data = df_master[df_master['Franchisee Name'] == franchise]
        
        # Initialize PDF
        pdf = PDFInvoice()
        pdf.add_page()
        pdf.invoice_body(franchise, franchise_data)
        
        # Save PDF
        # Replacing spaces with underscores for safer filenames
        safe_filename = franchise.replace(' ', '_')
        filename = f"{OUTPUT_FOLDER}Invoice_{safe_filename}.pdf"
        pdf.output(filename)

    print("Process completed! All invoices have been generated in the output folder.")

except Exception as e:
    print(f"An unexpected error occurred: {e}")