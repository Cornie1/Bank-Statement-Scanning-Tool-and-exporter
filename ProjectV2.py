import pytesseract
from PIL import Image
import pandas as pd
import os
import re
from typing import Optional, List

# --- CONFIGURATION ---
pytesseract.pytesseract.tesseract_cmd = r'C:/Program Files/Tesseract-OCR/tesseract.exe'
COLUMNS = ['Date', 'Description', 'Reference/RefDate', 'Amount', 'Balance']

def clean_currency_to_float(value: str) -> float:
    """Helper to convert strings like '8,270.00Cr' to float 8270.0."""
    if not value or pd.isna(value):
        return 0.0
    # Remove commas and non-numeric labels
    cleaned = str(value).replace(',', '').replace('Cr', '').replace('Dr', '').strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0

def sanitize_text(raw_text: str) -> str:
    """Cleans OCR artifacts."""
    interference_pattern = re.compile(r'[}\]|_°\[\'\"“”]')
    cleaned_lines = []
    for line in raw_text.split('\n'):
        clean_line = interference_pattern.sub('', line).strip()
        if clean_line:
            cleaned_lines.append(clean_line)
    return '\n'.join(cleaned_lines)

def parse_cleaned_line(line: str) -> Optional[List[str]]:
    """Parses row structure: Date | Desc+Ref | Amount | Balance."""
    pattern = re.compile(
        r"^(\d{1,2}\s+[A-Za-z]{3})\s+"    # Date
        r"(.*?)\s+"                       # Middle section
        r"([\d\.,]+\s*(?:Cr|Dr)?)\s+"     # Amount
        r"([\d\.,]+\s*(?:Cr|Dr)?)$"       # Balance
        , re.IGNORECASE
    )
    match = pattern.search(line)
    if not match:
        return None

    date, middle, amount, balance = match.groups()
    
    # Separate Reference/Date from Description
    ref_match = re.search(r"(\d{6,}.*)$", middle)
    if ref_match:
        reference = ref_match.group(1)
        description = middle.replace(reference, "").strip()
    else:
        description, reference = middle.strip(), ""

    return [date, description, reference, amount.strip(), balance.strip()]

def process_ocr_and_excel(folder_path, output_filename="Bank_Statement_Analysis.xlsx"):
    if not os.path.exists(folder_path):
        print(f"Error: Folder {folder_path} not found.")
        return

    image_files = [f for f in os.listdir(folder_path) if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
    all_data = []

    for filename in image_files:
        print(f"Processing {filename}...")
        img = Image.open(os.path.join(folder_path, filename))
        
        # Use PSM 6 to ensure it reads the row properly instead of columns
        raw_text = pytesseract.image_to_string(img, config='--psm 6')
        cleaned_text = sanitize_text(raw_text)
        
        for line in cleaned_text.split('\n'):
            parsed = parse_cleaned_line(line)
            if parsed:
                all_data.append(parsed)

    if not all_data:
        print("No transactions found.")
        return

    # Create DataFrame
    df = pd.DataFrame(all_data, columns=COLUMNS)

    # --- STEP: ANALYZE INCOME VS EXPENSE ---
    
    # 1. Convert columns to numeric for calculation
    df['Balance_Num'] = df['Balance'].apply(clean_currency_to_float)
    
    # 2. Calculate the difference between current and previous balance
    df['Bal_Diff'] = df['Balance_Num'].diff()

    # 3. Categorization logic
    def get_type(row):
        # If balance increased, it's income
        if row['Bal_Diff'] > 0:
            return 'Income'
        # If balance decreased, it's expense
        elif row['Bal_Diff'] < 0:
            return 'Expense'
        # Fallback for the first row (where diff is NaN)
        else:
            if 'Cr' in str(row['Amount']):
                return 'Income'
            return 'Expense'

    df['Transaction Type'] = df.apply(get_type, axis=1)

    # Cleanup: Drop the helper numeric columns before saving
    final_df = df.drop(columns=['Balance_Num', 'Bal_Diff'])

    # Save to Excel
    final_df.to_excel(output_filename, index=False)
    print(f"Success! Spreadsheet saved as {output_filename}")

if __name__ == "__main__":
    # Update this to your image folder
    target_folder = r'C:/Users/ajkil/Documents/ProjectV2/Images' 
    process_ocr_and_excel(target_folder)