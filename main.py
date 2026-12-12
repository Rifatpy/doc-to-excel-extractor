import os
import re
import csv
import win32com.client as win32
import pythoncom
from pathlib import Path

def extract_info_from_text(text):
    """
    Parses the full text to extract Denumire, Beneficiar, and Adresa.
    Normalizes line endings to account for Word's \r formatting.
    """
    lines = [line.strip() for line in re.split(r'[\r\n]+', text) if line.strip()]
    
    denumire = ""
    beneficiar = ""
    adresa = ""
    
    for i, line in enumerate(lines):
        line_upper = line.upper()
        
        # 1. Extract Denumire
        if "EXPERTIZA TEHNICA" in line_upper and not denumire:
            if i + 1 < len(lines):
                denumire = lines[i+1]
                
        # 2. Extract Beneficiar
        elif "BENEFICIAR:" in line_upper and not beneficiar:
            parts = line_upper.split("BENEFICIAR:")
            if len(parts) > 1 and parts[1].strip():
                idx = line_upper.index("BENEFICIAR:") + 11
                beneficiar = line[idx:].strip()
            elif i + 1 < len(lines):
                beneficiar = lines[i+1]
                
        # 3. Extract Adresa
        elif ("STR." in line_upper or "MUN." in line_upper) and not adresa:
            adresa = line
            
    return denumire, beneficiar, adresa

def process_doc_files(input_folder, output_csv):
    exp_pattern = re.compile(r'(\d+)\s*/\s*([A-Za-z]+\.?\s*\d{4})')
    
    # Initialize COM safely for background execution
    pythoncom.CoInitialize()
    word = None
    
    try:
        # Launch isolated, invisible instance of Word
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        word.ScreenUpdating = False
        
        # Check if the target folder actually exists
        if not input_folder.exists() or not input_folder.is_dir():
            print(f"Error: The folder '{input_folder}' does not exist.")
            return

        with open(output_csv, mode='w', newline='', encoding='utf-8') as csv_file:
            # Enforce the vertical pipe delimiter for Excel
            csv_file.write("sep=|\n")
            
            writer = csv.writer(csv_file, delimiter='|')
            writer.writerow(['Nr. Crt.', 'Nr. EXP Teh.', 'Data', 'Denumire', 'Beneficiar', 'Adresa'])
            
            crt = 1
            
            for filename in os.listdir(input_folder):
                if filename.lower().endswith((".doc", ".docx")) and not filename.startswith("~"):
                    
                    # Create the full file path using pathlib
                    doc_path = input_folder / filename
                    print(f"Processing: {filename}...")
                    
                    doc = None 
                    try:
                        # Open document: win32com requires the Path object to be converted to a string
                        doc = word.Documents.Open(
                            FileName=str(doc_path.resolve()), 
                            ConfirmConversions=False, 
                            ReadOnly=True, 
                            Visible=False
                        )
                        
                        # Extract text
                        full_text = doc.Content.Text
                        for section in doc.Sections:
                            for header in section.Headers:
                                full_text = header.Range.Text + "\n" + full_text
                                
                        denumire, beneficiar, adresa = extract_info_from_text(full_text)
                        matches = exp_pattern.findall(full_text)
                        
                        for match in matches:
                            nr_exp = match[0].strip()
                            data_exp = match[1].strip()
                            writer.writerow([crt, nr_exp, data_exp, denumire, beneficiar, adresa])
                            crt += 1
                            
                    except Exception as e:
                        print(f"  -> Error reading {filename}: {e}")
                        
                    finally:
                        # Ensure the document closes to prevent freezing
                        if doc is not None:
                            try:
                                doc.Close(False)
                            except Exception as close_error:
                                print(f"  -> Could not close {filename}: {close_error}")
                                
    finally:
        # Ensure the Word process is terminated
        if word is not None:
            try:
                word.ScreenUpdating = True
                word.Quit()
            except:
                pass
        pythoncom.CoUninitialize()
        print(f"\nExtraction complete. Data saved to:\n{output_csv}")

# --- Execution Block ---
if __name__ == "__main__":
    
    # Establish the script's current directory
    SCRIPT_DIR = Path(__file__).parent.resolve()
    
    # Define folder and output paths dynamically
    FOLDER_PATH = SCRIPT_DIR / "my_docs"
    OUTPUT_CSV = SCRIPT_DIR / "output.csv"
    
    process_doc_files(FOLDER_PATH, OUTPUT_CSV)