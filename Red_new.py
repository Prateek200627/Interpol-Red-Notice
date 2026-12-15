
from curl_cffi import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
import time
import os
import sys
import json
import html
import re
import logging
from datetime import datetime
from urllib.parse import urljoin


# ==========================================
# STRICT 28-COLUMN TEMPLATE HEADERS
# ==========================================

EXCEL_HEADERS = [
    "FULL_NAME", "CATEGORY", "F_NAME", "M_NAME", "L_NAME", "GENDER", "DOB",
    "ADD_CITY", "ADD_COUNTRY", "State", "Nationalities", "Address",
    "Identity Number", "Identity Type", "REF_DATE", "DETAILS", "WEB_LINK",
    "VIOLATION_ID", "SOURCE", "Alias", "Associates", "MainActivity",
    "Citizenship information", "Status", "Rem1", "Rem2", "Rem3", "Remarks"
]


# ==========================================
# LOGGING CONFIGURATION
# ==========================================

logger = logging.getLogger("Red_New_Scraper")


def setup_logging(script_dir):

    logs_folder = os.path.join(script_dir, "logs")
    os.makedirs(logs_folder, exist_ok=True)

    log_file = os.path.join(logs_folder, "Red_new.log")

    logger.setLevel(logging.INFO)
    logger.propagate = False

    for handler in logger.handlers[:]:
        handler.close()
        logger.removeHandler(handler)

    file_handler = logging.FileHandler(
        log_file,
        mode="a",
        encoding="utf-8"
    )

    formatter = logging.Formatter(
        "%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )

    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    logger.info("=" * 70)
    logger.info("RED NOTICE SCRAPER STARTED")
    logger.info("=" * 70)

    return log_file


# ==========================================
# SAFE EXCEL SAVE
# ==========================================

def safe_excel_save(workbook, filepath):

    while True:
        try:
            workbook.save(filepath)

            logger.info("Excel saved successfully: %s", filepath)
            break

        except PermissionError:

            logger.warning(
                "Excel file is open or locked: %s. Retrying in 5 seconds.",
                filepath
            )

            print("\n[WARNING] Excel file is open and locked!")
            print("[ACTION] Close Excel. Retrying in 5 seconds...")

            time.sleep(5)

        except Exception:
            logger.exception("Unexpected error while saving Excel.")
            raise


# ==========================================
# NAME PARSING
# ==========================================

def parse_name_strict(raw_name):

    parts = str(raw_name).strip().split()

    if not parts:
        return "", "", ""

    if len(parts) == 1:
        return parts[0], "", ""

    if len(parts) == 2:
        return parts[0], "", parts[1]

    return parts[0], " ".join(parts[1:-1]), parts[-1]


# ==========================================
# DOB AND AGE FORMATTING
# ==========================================

def format_dob_and_age(dob_str):

    if not dob_str:
        return "", "", False

    parts = dob_str.replace('-', '/').split('/')

    age_str = ""
    is_just_year = False
    formatted_dob = dob_str
    year = None

    try:

        if len(parts) == 1 and len(parts[0]) == 4:

            year = int(parts[0])
            is_just_year = True
            formatted_dob = parts[0]

        elif len(parts) == 3:

            if len(parts[0]) == 4:

                year = int(parts[0])
                formatted_dob = f"{parts[2]}/{parts[1]}/{parts[0]}"

            elif len(parts[2]) == 4:

                year = int(parts[2])
                formatted_dob = f"{parts[0]}/{parts[1]}/{parts[2]}"

        if year:
            age_str = str(datetime.now().year - year)

    except Exception:

        logger.exception("Error formatting DOB: %s", dob_str)

    return formatted_dob, age_str, is_just_year


# ==========================================
# FETCH INTERPOL REFERENCE DATA
# ==========================================

def fetch_reference_data(session):

    print("\n[INFO] Fetching live translation dictionaries from Interpol API...")

    logger.info("Fetching Interpol translation dictionaries.")

    url = "https://www.interpol.int/en/How-we-work/Notices/Red-Notices/View-Red-Notices"

    try:

        response = session.get(url, timeout=30)

        logger.info(
            "Reference page HTTP status: %s",
            response.status_code
        )

        match = re.search(
            r"data-references='(\{.*?\})'",
            response.text
        )

        if match:

            print("   [SUCCESS] Translation dictionaries loaded!")

            logger.info("Translation dictionaries loaded successfully.")

            return json.loads(html.unescape(match.group(1)))

        logger.warning("Translation dictionaries not found.")

    except Exception:

        logger.exception("Error fetching Interpol reference dictionaries.")

        print("   [ERROR] Error fetching dictionaries. Check logs.")

    return {}


# ==========================================
# MAIN SCRAPER
# ==========================================

def run_red_production_scraper():

    cbi_url = "https://cbi.gov.in/interpol-red-notice"

    interpol_base_url = "https://ws-public.interpol.int/notices/v1/red"

    # ==========================================
    # EXE / PYTHON DIRECTORY CONFIGURATION
    # ==========================================

    if getattr(sys, "frozen", False):
        script_dir = os.path.dirname(sys.executable)
    else:
        script_dir = os.path.dirname(os.path.abspath(__file__))

    # Initialize logging in the application directory

    log_file = setup_logging(script_dir)

    # Excel output path

    filename = os.path.join(
        script_dir,
        "Interpol_Red_Notice_Automated2.xlsx"
    )

    logger.info("Script directory: %s", script_dir)
    logger.info("Excel output: %s", filename)
    logger.info("Log output: %s", log_file)

    logger.info(
        "Execution mode: %s",
        "EXE" if getattr(sys, "frozen", False) else "Python"
    )

    # ==========================================
    # INITIALIZE SESSION
    # ==========================================

    session = requests.Session(impersonate="chrome120")

    logger.info("HTTP session initialized.")

    # Fetch reference dictionaries

    ref_data = fetch_reference_data(session)

    countries_dict = ref_data.get("countries", {})
    languages_dict = ref_data.get("language", {})
    hair_dict = ref_data.get("hairs", {})
    eye_dict = ref_data.get("eyesColors", {})

    logger.info("Reference dictionaries prepared.")

    # ==========================================
    # LOAD EXISTING EXCEL
    # ==========================================

    existing_links = set()

    if os.path.exists(filename):

        logger.info("Existing Excel file found.")

        wb = load_workbook(filename)
        ws = wb.active

        link_col_idx = EXCEL_HEADERS.index("WEB_LINK") + 1

        for row in ws.iter_rows(
            min_row=2,
            min_col=link_col_idx,
            max_col=link_col_idx,
            values_only=True
        ):

            if row[0]:
                existing_links.add(str(row[0]).strip())

        print(
            f"[INFO] Loaded {len(existing_links)} existing links from Excel to skip."
        )

        logger.info(
            "Loaded %s existing profile links.",
            len(existing_links)
        )

    else:

        logger.info("Creating new Excel workbook.")

        wb = Workbook()
        ws = wb.active

        ws.append(EXCEL_HEADERS)

        safe_excel_save(wb, filename)

        print(
            f"[INFO] Created a new structured Excel Workbook at: {filename}"
        )

    # ==========================================
    # FETCH CBI TARGET LIST
    # ==========================================

    print("\n" + "=" * 60)
    print("[START] Fetching Target List from Indian CBI Red Notice Portal...")
    print("=" * 60 + "\n")

    logger.info("Fetching CBI target list.")

    try:

        cbi_resp = session.get(
            cbi_url,
            verify=False,
            timeout=30
        )

        logger.info(
            "CBI HTTP response status: %s",
            cbi_resp.status_code
        )

    except Exception:

        logger.exception("Failed to connect to CBI portal.")
        raise

    if cbi_resp.status_code != 200:

        logger.error(
            "Failed to reach CBI. Status: %s",
            cbi_resp.status_code
        )

        print(
            f"[ERROR] Failed to reach CBI. Status: {cbi_resp.status_code}"
        )

        return

    soup = BeautifulSoup(cbi_resp.text, 'html.parser')

    notice_table = (
        soup.find('table', id='commonDataTable')
        or soup.find('table', class_='commonTable')
        or soup.find('table')
    )

    if not notice_table:

        logger.error("Could not find any table in CBI HTML.")

        print("[ERROR] Could not find ANY table in the CBI HTML.")

        return

    rows = (
        notice_table.find('tbody').find_all('tr')
        if notice_table.find('tbody')
        else notice_table.find_all('tr')
    )

    print(
        f"   [INFO] Found {len(rows)} targets. Beginning Extraction...\n"
    )

    logger.info("Total targets found: %s", len(rows))

    # Counters

    api_success_count = 0
    fallback_count = 0
    duplicate_count = 0

    # ==========================================
    # PROCESS EACH TARGET
    # ==========================================

    for index, row in enumerate(rows, 1):

        cols = row.find_all('td')

        if len(cols) < 2:

            logger.warning(
                "[%s] Skipping invalid table row.",
                index
            )

            continue

        name_tag = cols[1].find('a')

        if name_tag:

            cbi_name = name_tag.text.strip()
            raw_link = name_tag.get('href', '').strip()

        else:

            cbi_name = cols[1].text.strip()
            raw_link = ""

        if not cbi_name:

            logger.warning("[%s] Empty name. Skipping row.", index)

            continue

        full_link = (
            urljoin("https://cbi.gov.in", raw_link)
            if raw_link else ""
        )

        # ==========================================
        # DUPLICATE CHECK
        # ==========================================

        if full_link and full_link in existing_links:

            duplicate_count += 1

            logger.info(
                "[%s] Duplicate skipped: %s",
                index,
                cbi_name
            )

            continue

        logger.info(
            "[%s] Processing target: %s",
            index,
            cbi_name
        )

        row_raw_html = str(row)

        id_match = re.search(
            r'((?:19|20)\d{2})[-/](\d{3,7})',
            row_raw_html
        )

        identity_number = ""

        if id_match:

            identity_number = (
                f"{id_match.group(1)}-{id_match.group(2)}"
            )

            logger.info(
                "[%s] Identity number found: %s",
                index,
                identity_number
            )

        else:

            logger.warning(
                "[%s] No identity number found for %s.",
                index,
                cbi_name
            )

        api_success = False

        # ==========================================
        # PATH A: INTERPOL API EXTRACTION
        # ==========================================

        if identity_number:

            retry_count = 0

            while retry_count < 3:

                try:

                    detail_url = (
                        f"{interpol_base_url}/{identity_number}"
                    )

                    logger.info(
                        "[%s] API attempt %s/3 for ID %s.",
                        index,
                        retry_count + 1,
                        identity_number
                    )

                    api_resp = session.get(
                        detail_url,
                        timeout=20
                    )

                    logger.info(
                        "[%s] API response status: %s",
                        index,
                        api_resp.status_code
                    )

                    if api_resp.status_code == 200:

                        d = api_resp.json()

                        # Nationalities

                        raw_nats = d.get('nationalities', [])

                        if not isinstance(raw_nats, list):

                            raw_nats = (
                                [raw_nats] if raw_nats else []
                            )

                        nationalities_str = ", ".join([
                            countries_dict.get(nat, nat)
                            for nat in raw_nats
                        ])

                        # Languages

                        raw_langs = d.get('languages_spoken_ids', [])

                        if not isinstance(raw_langs, list):

                            raw_langs = (
                                [raw_langs] if raw_langs else []
                            )

                        languages_str = "/ ".join([
                            languages_dict.get(lang, lang)
                            for lang in raw_langs
                        ])

                        # Hair and eye colour

                        hair_str = ", ".join([
                            hair_dict.get(h, h)
                            for h in (d.get('hairs_id') or [])
                        ])

                        eyes_str = ", ".join([
                            eye_dict.get(e, e)
                            for e in (d.get('eyes_colors_id') or [])
                        ])

                        # Arrest warrants

                        arrest_warrants = d.get('arrest_warrants', [])

                        charges_list = [
                            w.get('charge')
                            for w in arrest_warrants
                            if w.get('charge')
                        ]

                        charges_str = " ; ".join(charges_list)

                        # ADD_COUNTRY mirrors Nationality exactly

                        add_country_val = nationalities_str

                        # DOB

                        dob_raw = d.get('date_of_birth', '')

                        formatted_dob, age_str, is_just_year = (
                            format_dob_and_age(dob_raw)
                        )

                        final_dob_col = ""
                        add_dob_to_details = False

                        if dob_raw:

                            if is_just_year:

                                add_dob_to_details = True

                            else:

                                final_dob_col = formatted_dob

                        # Additional details

                        marks_str = d.get('distinguishing_marks', '')

                        details_parts = []

                        if add_dob_to_details:

                            details_parts.append(
                                f"Date of birth - {formatted_dob}"
                            )

                        if age_str:

                            details_parts.append(
                                f"AGE - {age_str}"
                            )

                        if marks_str:

                            details_parts.append(
                                f"Distinguishing marks and characteristics-{marks_str}"
                            )

                        if d.get('height'):

                            details_parts.append(
                                f"Height-{d.get('height')} metres"
                            )

                        if d.get('weight'):

                            details_parts.append(
                                f"Weight-{d.get('weight')} kilograms"
                            )

                        if eyes_str:

                            details_parts.append(
                                f"Colour of eyes - {eyes_str}"
                            )

                        if hair_str:

                            details_parts.append(
                                f"Colour of hair - {hair_str}"
                            )

                        if languages_str:

                            details_parts.append(
                                f"LANGUAGE(S) SPOKEN - {languages_str}"
                            )

                        if charges_str:

                            details_parts.append(
                                f"Charges - {charges_str}"
                            )

                        details_string = " ; ".join(details_parts)

                        # Full name

                        final_full_name = (
                            f"{d.get('forename', '')} {d.get('name', '')}"
                            .strip()
                            or cbi_name
                        )

                        f_name, m_name, l_name = parse_name_strict(
                            final_full_name
                        )

                        # Aliases

                        aliases_raw = d.get('aliases', [])

                        alias_list = []

                        for a in aliases_raw:

                            if isinstance(a, dict):

                                a_name = (
                                    f"{a.get('forename', '')} {a.get('name', '')}"
                                    .strip()
                                )

                                if a_name:
                                    alias_list.append(a_name)

                            elif isinstance(a, str):

                                alias_list.append(a)

                        alias_str = ", ".join(alias_list)

                        # Place of birth

                        pob = d.get('place_of_birth', '')

                        cob_id = d.get('country_of_birth_id', '')

                        cob = countries_dict.get(cob_id, cob_id)

                        rem1_str = (
                            f"Place of birth - {pob} {cob}".strip()
                            if pob or cob else ""
                        )

                        # ==========================================
                        # FINAL RECORD
                        # ==========================================

                        record = {

                            "FULL_NAME": final_full_name,
                            "CATEGORY": "P",
                            "F_NAME": f_name,
                            "M_NAME": m_name,
                            "L_NAME": l_name,
                            "GENDER": "FEMALE" if d.get('sex_id') == "F" else "MALE",
                            "DOB": final_dob_col,
                            "ADD_CITY": "",
                            "ADD_COUNTRY": add_country_val,
                            "State": "",
                            "Nationalities": nationalities_str,
                            "Address": "",
                            "Identity Number": identity_number,
                            "Identity Type": "",
                            "REF_DATE": "",
                            "DETAILS": details_string,
                            "WEB_LINK": full_link,
                            "VIOLATION_ID": "",
                            "SOURCE": "Interpol Red Notices",
                            "Alias": alias_str,
                            "Associates": "",
                            "MainActivity": "",
                            "Citizenship information": "",
                            "Status": "",
                            "Rem1": rem1_str,
                            "Rem2": "",
                            "Rem3": "",
                            "Remarks": ""
                        }

                        row_data = [
                            record.get(col, "")
                            for col in EXCEL_HEADERS
                        ]

                        ws.append(row_data)

                        safe_excel_save(wb, filename)

                        existing_links.add(full_link)

                        api_success = True
                        api_success_count += 1

                        logger.info(
                            "[%s] API record saved: %s",
                            index,
                            record['FULL_NAME']
                        )

                        print(
                            f"   [SUCCESS] [{index}] API Red Data Extracted: "
                            f"{record['FULL_NAME']}"
                        )

                        break

                    elif api_resp.status_code in [403, 429]:

                        retry_count += 1

                        logger.warning(
                            "[%s] API returned %s. Retry %s/3.",
                            index,
                            api_resp.status_code,
                            retry_count
                        )

                        time.sleep(5)

                    else:

                        logger.warning(
                            "[%s] API error %s for ID %s. Falling back.",
                            index,
                            api_resp.status_code,
                            identity_number
                        )

                        print(
                            f"   [WARN] [{index}] API Error "
                            f"{api_resp.status_code} for ID: "
                            f"{identity_number}. Falling back."
                        )

                        break

                except Exception:

                    retry_count += 1

                    logger.exception(
                        "[%s] API request failed. Attempt %s/3 for ID %s.",
                        index,
                        retry_count,
                        identity_number
                    )

                    time.sleep(5)

            time.sleep(0.5)

        # ==========================================
        # PATH B: FALLBACK NAME-ONLY ROUTE
        # ==========================================

        if not api_success:

            f_name, m_name, l_name = parse_name_strict(cbi_name)

            record = {

                "FULL_NAME": cbi_name,
                "CATEGORY": "P",
                "F_NAME": f_name,
                "M_NAME": m_name,
                "L_NAME": l_name,
                "WEB_LINK": full_link,
                "SOURCE": "Interpol Red Notices"
            }

            row_data = [
                record.get(col, "")
                for col in EXCEL_HEADERS
            ]

            ws.append(row_data)

            safe_excel_save(wb, filename)

            existing_links.add(full_link)

            fallback_count += 1

            logger.warning(
                "[%s] Name-only fallback saved: %s",
                index,
                cbi_name
            )

            print(
                f"   [SUCCESS] [{index}] Basic Red Name Extracted: "
                f"{cbi_name}"
            )

    # ==========================================
    # FINAL SUMMARY
    # ==========================================

    logger.info("=" * 70)
    logger.info("SCRAPING COMPLETED")
    logger.info("API records saved: %s", api_success_count)
    logger.info("Fallback records saved: %s", fallback_count)
    logger.info("Duplicates skipped: %s", duplicate_count)
    logger.info("Unique profile links: %s", len(existing_links))
    logger.info("Excel output: %s", filename)
    logger.info("=" * 70)

    print("\n" + "=" * 60)
    print("[COMPLETE] Script Complete! Excel file updated.")
    print(f"API records: {api_success_count}")
    print(f"Fallback records: {fallback_count}")
    print(f"Duplicates skipped: {duplicate_count}")
    print(f"Log file: {log_file}")
    print("=" * 60)


# ==========================================
# ENTRY POINT
# ==========================================

if __name__ == "__main__":

    try:

        run_red_production_scraper()

    except Exception:

        # Initialize logging even if an error occurs before
        # the main scraper initializes it.

        if not logger.handlers:

            if getattr(sys, "frozen", False):
                app_dir = os.path.dirname(sys.executable)
            else:
                app_dir = os.path.dirname(os.path.abspath(__file__))

            setup_logging(app_dir)

        logger.exception(
            "FATAL ERROR: Scraper execution stopped."
        )

        print(
            "\n[FATAL ERROR] Scraper stopped. Check logs/Red_new.log"
        )

        raise

    finally:

        for handler in logger.handlers[:]:

            handler.flush()
            handler.close()
            logger.removeHandler(handler)
