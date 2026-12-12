# Doc to Excel Data Extractor

A Python automation script that batch-processes Microsoft Word documents (`.doc` and `.docx`) to extract structured technical report metadata and export it into an Excel-ready, pipe-delimited CSV file.

## Features

* **Legacy and Modern Word Support:** Uses Windows COM automation (`pywin32`) to read both `.doc` and `.docx` files via an invisible background instance of Microsoft Word.
* **Header and Body Scanning:** Extracts text from both the main document body and all section headers.
* **Automated Field Extraction:** Parses structured fields from Romanian technical expertise documents:
  * **Nr. EXP Teh. & Data:** Extracted via regular expression matching patterns like `123 / Ian. 2024`.
  * **Denumire:** Extracted from the line immediately following `EXPERTIZA TEHNICA`.
  * **Beneficiar:** Extracted inline after `BENEFICIAR:` or from the following line.
  * **Adresa:** Extracted from lines containing `STR.` or `MUN.`.
* **Excel-Ready CSV Output:** Automatically writes a `sep=|` directive at the top of the CSV file so Microsoft Excel opens the pipe-delimited columns cleanly without manual import steps.
* **Safe Resource Management:** Automatically ignores temporary Word lock files (`~*`), closes each document after reading, and terminates the background Word process on completion or error.

## Prerequisites

* **Operating System:** Windows (required for `win32com` / COM automation).
* **Microsoft Word:** Must be installed on the machine.
* **Python:** Python 3.7 or higher.

## Installation

Install the required `pywin32` package:

```bash
pip install pywin32
```

## Usage

1. Create a folder named `my_docs` in the same directory as `main_3.py`.
2. Place all target `.doc` and `.docx` files inside the `my_docs` folder.
3. Run the extraction script:

```bash
python main_3.py
```

4. Once finished, open the generated `output.csv` file directly in Microsoft Excel.

## Output Format

The script generates `output.csv` using a pipe (`|`) delimiter with the following columns:

| Nr. Crt. | Nr. EXP Teh. | Data | Denumire | Beneficiar | Adresa |
| :--- | :--- | :--- | :--- | :--- | :--- |
| Sequential row index | Report number | Report date | Project/report title | Beneficiary name | Street/municipality address |

## Project Structure

* `main_3.py`: Main Python script handling COM automation, text parsing, and CSV generation.
* `my_docs/`: Input directory where `.doc` and `.docx` files should be placed (create if not present).
* `output.csv` / `output_2.csv`: Generated pipe-delimited CSV output files.