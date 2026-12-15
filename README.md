# Interpol Red Notice Scraper

## 1. Project Overview

Interpol Red Notice Scraper is a Python-based web scraping and automation project that collects information about individuals listed on the Indian CBI Red Notice portal.

The project uses **curl_cffi, BeautifulSoup and the Interpol Public API** to extract personal information and export the collected records into a structured Excel file.

The scraper first collects the target list from the CBI portal and then uses the Interpol API to retrieve additional details about each individual.

If API extraction fails, the scraper uses a fallback mechanism to save the available basic information, such as the person's name and profile URL.

## 2. Features

- Extracts target names from the Indian CBI Red Notice portal.
- Retrieves individual profile URLs.
- Extracts identity numbers from the target records.
- Fetches additional information using the Interpol Public API.
- Collects personal details such as:
  - Full Name
  - First Name
  - Middle Name
  - Last Name
  - Gender
  - Date of Birth
  - Nationality
  - Identity Number
  - Alias
  - Height
  - Weight
  - Hair Colour
  - Eye Colour
  - Languages Spoken
  - Distinguishing Marks
  - Charges
  - Place of Birth
- Exports extracted information into a structured Excel file.
- Maintains a predefined 28-column Excel template.
- Supports incremental scraping.
- Skips previously extracted records using profile URLs.
- Uses a fallback mechanism when API extraction fails.
- Saves Excel records automatically during execution.
- Generates execution logs.
- Supports standalone Windows EXE generation.

## 3. Technologies Used

- Python 3
- curl_cffi
- BeautifulSoup4
- OpenPyXL
- Interpol Public API
- PyInstaller

## 4. Project Structure

```text
Red-Notice-Scraper/
│
├── Red_new.py
├── requirements.txt
└── README.md
```

## 5. Python Installation

Install Python 3 on your Windows computer.

Check the installation:

```powershell
python --version
```

## 6. Virtual Environment Setup

Open the project folder in VS Code.

Open the terminal using:

`Ctrl + ``

Create a virtual environment:

```powershell
python -m venv venv
```

Activate the virtual environment:

**PowerShell:**

```powershell
.\venv\Scripts\Activate.ps1
```

**Command Prompt:**

```cmd
venv\Scripts\activate.bat
```

After successful activation, `(venv)` will appear before your terminal path.

## 7. Install Requirements

Upgrade pip:

```powershell
python -m pip install --upgrade pip
```

Install all project dependencies:

```powershell
pip install -r requirements.txt
```

## 8. Run the Python Script

Execute the scraper using:

```powershell
python Red_new.py
```

The scraper will:

1. Fetch Interpol translation dictionaries.
2. Read the existing Excel file if available.
3. Fetch the target list from the CBI portal.
4. Check existing profile URLs to avoid duplicate records.
5. Extract individual details using the Interpol API.
6. Save the extracted records into Excel.
7. Generate execution logs.

## 9. Excel Output

The scraper automatically generates:

```text
Interpol_Red_Notice_Automated2.xlsx
```

The Excel file contains a predefined 28-column template.

The file is saved in the same directory as the Python script.

When the scraper runs again, it reads the existing Excel file and skips records whose profile URLs are already present.

New records are appended without intentionally removing previous records.

## 10. Logging System

The scraper automatically creates a folder named `logs`.

```text
logs/
│
└── Red_new.log
```

The log file records:

- Successful API extraction.
- API request failures.
- API retries.
- Duplicate records skipped.
- Fallback extraction.
- Excel saving operations.
- Errors and exception details.
- Scraping completion summary.

Logs are appended to the existing file during subsequent executions.

## 11. Generate a Standalone EXE

The project supports creating a standalone Windows executable using PyInstaller.

The executable can run on compatible Windows computers without requiring a separate Python installation or virtual environment.

### Step 1: Install PyInstaller

Activate your virtual environment and execute:

```powershell
pip install pyinstaller
```

### Step 2: Generate the EXE

Run the following command from the project directory:

```powershell
pyinstaller --clean --onefile --console --collect-all curl_cffi --name Red_new Red_new.py
```

### Step 3: Locate the EXE

After successful compilation, the executable will be available inside:

```text
dist/
│
└── Red_new.exe
```

### Step 4: Run the EXE

Copy `Red_new.exe` into a separate writable folder and execute it.

The executable automatically generates the Excel file and logs in the same folder as the EXE.

Expected output:

```text
Red_Notice_Scraper/
│
├── Red_new.exe
│
├── Interpol_Red_Notice_Automated2.xlsx
│
└── logs/
    └── Red_new.log
```

**Note:** Build the executable on Windows. The receiving computer needs internet access and a compatible Windows environment.

## 12. Important Notes

- Do not delete the existing Excel file if you want to retain previously collected records.
- Close the Excel file while the scraper is running to avoid file-locking issues.
- The scraper requires an active internet connection.
- API failures may result in basic name-only fallback records.
- The EXE should be kept in a writable folder.
- The virtual environment is not required on the receiving computer.

## 13. Author

**Project:** Interpol Red Notice Scraper

**Language:** Python

**Output:** Excel and execution logs