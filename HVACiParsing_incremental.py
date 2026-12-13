import json
import re
from pathlib import Path

import fitz
import pandas as pd
import os
import time
from datetime import datetime


# ============================================================
# 1. CONFIGURATION
# ============================================================

BASE_DIR = OUTPUT_DIR = Path(r"C:/Users/XG676/OneDrive - Erie Insurance/Documents/HVACi Project")

INPUT_DIR = BASE_DIR / "inputall"
OUTPUT_DIR = BASE_DIR / "output"
RULES_FILE = BASE_DIR / "extraction_rules.json"

INPUT_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

EXCEL_FILE = OUTPUT_DIR / "hvaci_extracted_data.xlsx"
TEXT_DIR = OUTPUT_DIR / "extracted_text"

# Try OCR when a page contains very little text.
OCR_THRESHOLD = 40

# True means search input subfolders as well.
INCLUDE_SUBFOLDERS = True

# Incremental processing switch:
# True  = Process only PDFs not already recorded in the existing workbook.
# False = Process every PDF and rebuild the workbook from scratch.
RUN_ONLY_NEW_PDFS = True


# ============================================================
# 2. READ USER-DEFINED EXTRACTION RULES
# ============================================================

def load_rules():
    if not RULES_FILE.exists():
        raise FileNotFoundError(
            f"Rules file not found: {RULES_FILE}"
        )

    with open(RULES_FILE, "r", encoding="utf-8") as file:
        config = json.load(file)

    fields = config.get("fields", [])

    if not fields:
        raise ValueError(
            "No extraction fields found in extraction_rules.json"
        )

    names = [field.get("name") for field in fields]

    if any(not name for name in names):
        raise ValueError(
            "Every configured field must have a non-empty name."
        )

    if len(names) != len(set(names)):
        raise ValueError(
            "Each configured field name must be unique."
        )

    return fields


# ============================================================
# 3. EXTRACT TEXT FROM A PDF
# ============================================================

def extract_pdf_text(pdf_path):
    page_texts = []
    warnings = []

    with fitz.open(pdf_path) as document:
        page_count = len(document)

        for page_index, page in enumerate(document):
            page_number = page_index + 1

            text = page.get_text("text", sort=True)
            method = "Text extraction"

            # print(f"\nPage: {page_number}")
            # print(f"Normal extraction characters: {len(text.strip())}")
            # print(f"OCR threshold: {OCR_THRESHOLD}")

            # OCR fallback for scanned or image-heavy pages.
            if len(text.strip()) < OCR_THRESHOLD:
                try:
                    text_page = page.get_textpage_ocr(
                        language="eng",
                        dpi=200,
                        full=True
                    )

                    ocr_text = page.get_text(
                        "text",
                        textpage=text_page,
                        sort=True
                    )
                    # print(f"OCR extraction characters: {len(ocr_text.strip())}")

                    if len(ocr_text.strip()) > len(text.strip()):
                        text = ocr_text
                        method = "OCR"

                except Exception as error:
                    warnings.append(
                        f"Page {page_number}: OCR failed or is "
                        f"not installed: {error}"
                    )
                    # print(f"OCR ERROR on page {page_number}: {error}")

            text = text.replace("\xa0", " ")
            text = re.sub(r"[ \t]+", " ", text)
            text = text.strip()

            if not text:
                warnings.append(
                    f"Page {page_number}: no text extracted."
                )

            page_texts.append({
                "page_number": page_number,
                "method": method,
                "text": text
            })

    return page_count, page_texts, warnings


# ============================================================
# 4. EXTRACT A FIELD USING REGEX OR KEYWORDS
# ============================================================

def extract_field(field_config, full_text):

    field_name = field_config.get("name")
    # Type 1: Do not extract another column when Brand is blank.
    if field_name == "manufacturer":
        type1_table = (
            "Existing HVAC Equipment Demographic Information" in full_text
            and re.search(r"\bBRAND\b.*\bMODEL\b", full_text, re.IGNORECASE | re.DOTALL)
        )

        if type1_table:
            blank_brand = re.search(
                r"\b00[1-9]\s+UNAVAILABLE\s+UNAVAILABLE\b",
                full_text,
                re.IGNORECASE
            )
        #     print("Yes,ITS WORKING")
        #     if blank_brand:
        #         return None
    patterns = field_config.get("patterns", [])
        
    if isinstance(patterns, str):
        patterns = [patterns]

    normalized_text = re.sub(r"\s+", " ", full_text)

    texts_to_search = [full_text, normalized_text]

    for pattern in patterns:
        try:
            for text in texts_to_search:

                matches = re.finditer(
                    pattern,
                    text,
                    flags=re.IGNORECASE
                )

                for match in matches:

                    if match.lastindex:
                        value = match.group(1)
                    else:
                        value = match.group(0)

                    value = clean_value(value)

                    if not value:
                        continue

                    # Specific validation for equipment model
                    if field_name == "equipment_model":

                        invalid_values = [
                            "SERIAL",
                            "SERIAL#",
                            "S/N",
                            "MODEL",
                            "MODEL #",
                            "MODEL#"
                        ]

                        if value.upper() in invalid_values:
                            continue

                    return value

        except re.error as error:
            raise ValueError(
                f"Invalid regex for field "
                f"{field_name}: {error}"
            )

    return None

# Type 2 Insured Quote columns Extraction
def extract_type2_cost_summary(section):

    # Keep original line breaks for description extraction
    original_text = section

    # Normalize whitespace for total extraction
    text = re.sub(r"\s+", " ", section)

    costs = {
        "insured_quoted_manufacturer": None,
        "insured_quote_total": None,
        "insured_market_parts_cost": None,
        "insured_market_labour_cost": None,
        "insured_market_pricing_total": None,
    }

    # ------------------------------------------------
    # 1. INSURED'S QUOTE SECTION
    # ------------------------------------------------

    insured_match = re.search(
        r"Insured[’']s\s+Quote(.*?)(?=iCheck\s+Market\s+Pricing|$)",
        text,
        re.IGNORECASE
    )

    if insured_match:

        insured_text = insured_match.group(1)

        # Extract Quote Total
        quote_total_match = re.search(
            r"Quote\s+Total\s*:?\s*\$?\s*([\d,]+\.\d{2})",
            insured_text,
            re.IGNORECASE
        )

        if quote_total_match:
            costs["insured_quote_total"] = float(
                quote_total_match.group(1).replace(",", "")
            )

        # Extract first line-item description from Insured Quote table

        insured_description_match = re.search(
            r"V?\s*Insured['’]?s\s+Quote"
            r".*?LINE\s+ITEM\s+DESCRIPTION"
            r".*?W/TAX\s+COST\s+"
            r"([A-Za-z0-9][A-Za-z0-9&.,'()/ _-]*?)"
            r"\s+\$[\d,]+\.\d{2}",
            insured_text,
            re.IGNORECASE | re.DOTALL
        )

        if insured_description_match:

            description = insured_description_match.group(1).strip()

            costs["insured_quoted_manufacturer"] = description

        else:

            costs["insured_quoted_manufacturer"] = None

    # ------------------------------------------------
    # 2. ICHECK MARKET PRICING SECTION
    # ------------------------------------------------

    market_match = re.search(
        r"iCheck\s+Market\s+Pricing(.*)",
        text,
        re.IGNORECASE
    )

    if market_match:

        market_text = market_match.group(1)

        # Extract System Total: Parts Cost and Labor Cost
        system_total_match = re.search(
            r"System\s+Total\s*:?\s*"
            r"\$?\s*([\d,]+\.\d{2})\s+"
            r"[\d,.]+\s+"
            r"\$?\s*([\d,]+\.\d{2})",
            market_text,
            re.IGNORECASE
        )

        if system_total_match:

            costs["insured_market_parts_cost"] = float(
                system_total_match.group(1).replace(",", "")
            )

            costs["insured_market_labour_cost"] = float(
                system_total_match.group(2).replace(",", "")
            )

        # Extract Market Pricing Total
        market_total_match = re.search(
            r"Market\s+Pricing\s+Total\s*:?\s*"
            r"\$?\s*([\d,]+\.\d{2})",
            market_text,
            re.IGNORECASE
        )

        if market_total_match:

            costs["insured_market_pricing_total"] = float(
                market_total_match.group(1).replace(",", "")
            )

        # Extract first line-item description from iCheck table
        # market_description_match = re.search(
        #     r"LINE\s+ITEM\s+LABOR\s+LINE\s+ITEM\s+DESCRIPTION"
        #     r".*?"
        #     r"([A-Za-z][A-Za-z0-9&.,'()/ -]*?)\s+"
        #     r"\$[\d,]+\.\d{2}\s+"
        #     r"[\d.]+\s+"
        #     r"\$[\d,]+\.\d{2}\s+"
        #     r"\$[\d,]+\.\d{2}",
        #     market_text,
        #     re.IGNORECASE
        # )

        # if market_description_match:

        #     costs["market_pricing_description"] = (
        #         market_description_match.group(1).strip()
        #     )

    return costs

def extract_type2_equipment(full_text):

    equipment_records = []

    # Split at each numbered equipment section
    sections = re.split(
        r'(?=\b\d{2}\s*Date\s*Make\s*:)',
        full_text,
        flags=re.IGNORECASE
    )

    for section in sections:

        number_match = re.search(
            r'\b(\d{2})\s*Date\s*Make\s*:',
            section,
            re.IGNORECASE
        )

        if not number_match:
            continue

        manufacturer_match = re.search(
        r'Date\s*Make\s*:\s*of\s*(American\s+Standard|[A-Za-z][A-Za-z0-9& .\'-]*?)\s*Manufacture\s*:',
        section,
        re.IGNORECASE
        )

        if manufacturer_match:
            manufacturer = manufacturer_match.group(1).strip()

            if manufacturer.lower() == "american":
                manufacturer = "American Standard"

        year_match = re.search(
            r'Manufacture\s*:\s*(?:Standard\s*)?(\d{4})\b',
            section,
            re.IGNORECASE
        )

        model_match = re.search(
            r'\bModel\s*:\s*([A-Za-z0-9./_-]+)',
            section,
            re.IGNORECASE
        )

        #cost columns extraction
        cost_summary = extract_type2_cost_summary(section)

        equipment_records.append({
            "equipment_number": number_match.group(1),
            "manufacturer": (
                manufacturer_match.group(1).strip()
                if manufacturer_match else None
            ),
            "equipment_year": (
                int(year_match.group(1))
                if year_match else None
            ),
            "equipment_model": (
                model_match.group(1).strip()
                if model_match else None
            ),

            **cost_summary
        })

    return equipment_records


def clean_value(value):
    value = str(value).strip()
    value = re.sub(r"\s+", " ", value)

    return value if value else None


# ============================================================
# 5. FIND ALL PDFs
# ============================================================

def find_pdfs():
    if not INPUT_DIR.exists():
        raise FileNotFoundError(
            f"Input folder does not exist: {INPUT_DIR}"
        )

    if INCLUDE_SUBFOLDERS:
        pdf_files = INPUT_DIR.rglob("*")
    else:
        pdf_files = INPUT_DIR.glob("*")

    return sorted(
        path for path in pdf_files
        if path.is_file() and path.suffix.lower() == ".pdf"
    )

#Table extraction for multile & single rows for demographic information
def extract_equipment_table(pdf_path):

    equipment_rows = []

    doc = fitz.open(pdf_path)

    # Store the previous equipment table's column mapping.
    # This is used when a table continues onto the next page
    # without repeating its headers.
    last_column_map = None

    try:

        for page_number, page in enumerate(doc):

            tables = page.find_tables()

            for table in tables.tables:

                data = table.extract()

                # print(f"\nPage: {page_number + 1}")
                # print("Table rows:", data[:3])

                if not data:
                    continue

                header_index = None
                headers = []

                # --------------------------------------------------
                # 1. Identify the equipment table header
                # --------------------------------------------------

                for i, row in enumerate(data):

                    current_headers = [
                        re.sub(
                            r"[^a-z0-9]",
                            "",
                            str(cell or "").lower()
                        )
                        for cell in row
                    ]

                    # Required columns
                    has_required_columns = all(
                        any(
                            required in header
                            for header in current_headers
                        )
                        for required in [
                            "brand",
                            "model",
                            "serial",
                            "age"
                        ]
                    )

                    # Skip tables containing Damage Type
                    has_damage_type = any(
                        "damagetype" in header
                        for header in current_headers
                    )

                    if has_required_columns and not has_damage_type:

                        header_index = i
                        headers = current_headers
                        break

                # --------------------------------------------------
                # 2. Build column mapping
                # --------------------------------------------------

                if header_index is not None:

                    column_map = {}

                    for index, header in enumerate(headers):

                        if header == "brand":
                            column_map["manufacturer"] = index

                        elif header == "model":
                            column_map["equipment_model"] = index

                        elif header == "age":
                            column_map["equipment_year"] = index

                        elif header == "causeofloss":
                            column_map[
                                "equipment_cause_of_loss"
                            ] = index

                        elif header == "recommendation":
                            column_map[
                                "equipment_recommendation"
                            ] = index


                    # Save mapping for continuation pages
                    last_column_map = column_map.copy()

                    start_index = header_index + 1

                # --------------------------------------------------
                # 3. Handle continuation tables
                # --------------------------------------------------

                else:

                    # No previous equipment table structure:
                    # Find the first valid equipment row in the continuation table

                    # This table may be a continuation of the previous page.
                    # Reuse the previous page's column mapping.

                    if last_column_map is None:
                        continue

                    column_map = last_column_map.copy()

                    start_index = None

                    for row_index, row in enumerate(data):
                        if not row:
                            continue

                        first_id = str(row[0] or "").strip()

                        if re.fullmatch(r"\d{3}", first_id):
                            start_index = row_index
                            break

    

                    # If no equipment ID is found, skip this table
                    if start_index is None:
                        continue

                # --------------------------------------------------
                # 4. Process equipment rows
                # --------------------------------------------------
                
                continuation_column_map = {
                    "manufacturer": 1,
                    "equipment_model": 2,
                    "equipment_year": 5,
                    "equipment_recommendation": 8
                }
                for row in data[start_index:]:

                    if not row:
                        continue

                    equipment_id = str(row[0] or "").strip()

                    if not re.fullmatch(r"\d{3}", equipment_id):
                        continue

                    record = {}

                    # Select mapping based on table structure
                    if len(row) <= 9:
                        row_column_map = continuation_column_map
                    else:
                        row_column_map = column_map

                    # Extract mapped columns
                    for field, index in row_column_map.items():

                        if index < len(row):
                            value = str(row[index] or "").strip()
                        else:
                            value = ""

                        record[field] = value

                    # --------------------------------------------------
                    # 5. Keep valid equipment rows
                    # --------------------------------------------------
                    # Do not require manufacturer.
                    # Keep the row if at least one other useful
                    # equipment field contains information.

                    useful_fields = [
                        "equipment_model",
                        "equipment_year",
                        "equipment_cause_of_loss",
                        "equipment_recommendation",
                    ]

                    has_equipment_information = any(
                        record.get(field)
                        and record.get(field).strip().lower()
                        not in ["unavailable", "n/a", "none", "null", "-"]
                        for field in useful_fields
                    )

                    if not has_equipment_information:
                        continue

                    # Add equipment ID and source page
                    record["equipment_id"] = equipment_id

                    equipment_rows.append(record)

    finally:
        doc.close()

    return equipment_rows


#Creating column that identifies type of pdf and creates a new column
def detect_pdf_type(full_text):

    # Type 3: HVAC Market Pricing Report
    if re.search(
        r"\bHVAC\s+MARKET\s+PRICING\s+REPORT\b",
        full_text,
        re.IGNORECASE
    ):
        return "HVAC MARKET PRICING REPORT"
    
    # Type 2: On-site Assessment Report
    if re.search(
    r"\bON[\s-]*SITE\s+ASSESSMENT\s+REPORT\b",
    full_text,
    re.IGNORECASE
    ):
        return "ONSITE ASSESSMENT REPORT"

    # Type 1: Desktop Review Report
    elif re.search(
        r"DESKTOP\s+REVIEW\s+REPORT",
        full_text,
        re.IGNORECASE
    ):
        return "DESKTOP REVIEW REPORT"

    else:
        return "Others"


#Repair and Recommended cost extraction from table extract system id and system total row TYPE 1

import re


def extract_repair_replacement_costs(full_text, equipment_rows):
    """
    Extract costs separately and map them to equipment IDs.

    Repair cost:
        Recommended Cost Breakdown -> Repair Costs

    Replacement cost:
        LKQ Replacement Cost Reference

    Only populate repair_cost when equipment_recommendation is Repair.
    Replacement cost is extracted from the LKQ section.
    """

    results = {}

    # Initialize each equipment ID with blank costs.
    recommendations = {}

    for equipment in equipment_rows:
        equipment_id = str(
            equipment.get("equipment_id", "")
        ).strip()

        if not equipment_id:
            continue

        recommendation = str(
            equipment.get("equipment_recommendation", "")
        ).strip().lower()

        recommendations[equipment_id] = recommendation

        results[equipment_id] = {
            "repair_cost": None,
            "replacement_cost": None
        }

    # Normalize text while preserving section boundaries.
    text = full_text.replace("\r", "\n")

    # --------------------------------------------------
    # Helper 1: Extract system sections using equipment ID
    # --------------------------------------------------
    def extract_system_sections(section_text):

        system_pattern = re.compile(
            r"\bSystem\s*#?\s*:?\s*(\d{3})\b",
            re.IGNORECASE
        )

        matches = list(system_pattern.finditer(section_text))
        sections = {}

        for index, match in enumerate(matches):

            equipment_id = match.group(1)

            start = match.start()

            if index + 1 < len(matches):
                end = matches[index + 1].start()
            else:
                end = len(section_text)

            sections[equipment_id] = section_text[start:end]

        return sections

    # --------------------------------------------------
    # Helper 2: Extract System Total W/Tax amount
    # --------------------------------------------------
    def extract_system_total(system_text):

        total_match = re.search(
            r"System\s+Total\s*(?:W\s*/\s*Tax|With\s*Tax)"
            r"\s*:?\s*(.*?)(?=\n|$)",
            system_text,
            re.IGNORECASE
        )

        if not total_match:
            # Fallback for PDF text where total and amount
            # are separated by line breaks.
            total_match = re.search(
                r"System\s+Total\s*(?:W\s*/\s*Tax|With\s*Tax)"
                r"\s*:?\s*((?:.|\n){0,150})",
                system_text,
                re.IGNORECASE
            )

        if not total_match:
            return None

        amounts = re.findall(
            r"\$?\s*([\d,]+\.\d{2})",
            total_match.group(1)
        )

        if not amounts:
            return None

        # The final amount is the line-item total including tax.
        return float(amounts[-1].replace(",", ""))

    # --------------------------------------------------
    # 1. REPAIR COSTS
    #    Only read the Repair Costs subsection.
    # --------------------------------------------------
    recommended_match = re.search(
        r"Recommended\s+Cost\s+Breakdown",
        text,
        re.IGNORECASE
    )

    if recommended_match:

        recommended_text = text[recommended_match.end():]

        repair_match = re.search(
            r"\bRepair\s+Costs\b",
            recommended_text,
            re.IGNORECASE
        )

        replacement_match = re.search(
            r"\bReplacement\s+Costs\b",
            recommended_text,
            re.IGNORECASE
        )

        if repair_match:

            # Stop at Replacement Costs, if present.
            if (
                replacement_match
                and replacement_match.start() > repair_match.end()
            ):
                repair_section = recommended_text[
                    repair_match.end():replacement_match.start()
                ]
            else:
                # If no Replacement Costs heading exists,
                # stop at the next major section.
                repair_section = recommended_text[repair_match.end():]

                next_section = re.search(
                    r"\n\s*(?:LKQ\s+Replacement\s+Cost\s+Reference|"
                    r"Depreciation\s+Schedule|Insured\s+Quote|"
                    r"iCheck\s+Market\s+Pricing)\b",
                    repair_section,
                    re.IGNORECASE
                )

                if next_section:
                    repair_section = repair_section[:next_section.start()]

            repair_systems = extract_system_sections(repair_section)

            for equipment_id, system_text in repair_systems.items():

                recommendation = recommendations.get(
                    equipment_id, ""
                )

                # Do not assign a repair cost to Replace equipment.
                if "repair" not in recommendation:
                    continue

                repair_cost = extract_system_total(system_text)

                if repair_cost is not None:
                    if equipment_id in results:
                        results[equipment_id]["repair_cost"] = repair_cost

    # --------------------------------------------------
    # 2. REPLACEMENT COSTS
    #    Read only LKQ Replacement Cost Reference.
    # --------------------------------------------------
    lkq_match = re.search(
        r"LKQ\s+Replacement\s+Cost\s+Reference",
        text,
        re.IGNORECASE
    )

    if lkq_match:

        lkq_text = text[lkq_match.end():]

        # Stop at the next major section.
        next_section = re.search(
            r"\n\s*(?:Recommended\s+Cost\s+Breakdown|"
            r"Depreciation\s+Schedule|Insured\s+Quote|"
            r"iCheck\s+Market\s+Pricing)\b",
            lkq_text,
            re.IGNORECASE
        )

        if next_section:
            lkq_text = lkq_text[:next_section.start()]

        lkq_systems = extract_system_sections(lkq_text)

        for equipment_id, system_text in lkq_systems.items():

            replacement_cost = extract_system_total(system_text)

            if replacement_cost is not None:
                if equipment_id in results:
                    results[equipment_id]["replacement_cost"] = (
                        replacement_cost
                    )

    return results

# ============================================================
# 6. PROCESS ONE PDF
# ============================================================

def process_pdf(pdf_path, fields):
    page_count, page_records, warnings = extract_pdf_text(
        pdf_path
    )

    full_text = "\n\n".join(
        f"--- PAGE {record['page_number']} ---\n"
        f"{record['text']}"
        for record in page_records
    )
  
    pdf_type = detect_pdf_type(full_text)

    processed_timestamp = datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")

    result = {
        "source_pdf": str(pdf_path.relative_to(INPUT_DIR)),
        "processed_datetime": processed_timestamp,
        "pages_processed": page_count,
        "Report_type":pdf_type
    }

    missing_fields = []

    # Each configured field automatically becomes an Excel column.
    for field_config in fields:
        field_name = field_config["name"]

        try:
            value = extract_field(field_config, full_text)
        except Exception as error:
            value = None
            warnings.append(str(error))

        result[field_name] = value

        if value is None:
            missing_fields.append(field_name)

    # Save extracted text separately for troubleshooting.
    TEXT_DIR.mkdir(parents=True, exist_ok=True)

    relative_path = pdf_path.relative_to(INPUT_DIR)
    text_filename = "__".join(relative_path.parts)
    text_filename = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        text_filename
    )

    text_path = TEXT_DIR / f"{text_filename}.txt"

    text_path.write_text(
        full_text,
        encoding="utf-8"
    )

    # Record quality checks.
    qa = {
        "source_pdf": str(relative_path),
        "status": (
            "REVIEW" if missing_fields or warnings else "OK"
        ),
        "missing_fields": ", ".join(missing_fields),
        "warnings": " | ".join(warnings),
        "extracted_text_file": str(text_path)
    }
    
# Type 1: Equipment table extraction
        
    equipment_rows = extract_equipment_table(pdf_path)

    if equipment_rows:

        # Extract repair and replacement costs (#repaircost replacement function call)
        cost_results = extract_repair_replacement_costs(
            full_text,
            equipment_rows
        )

        # Map costs to the corresponding equipment ID
        for equipment in equipment_rows:

            equipment_id = str(
                equipment.get("equipment_id", "")
            ).strip()

            costs = cost_results.get(equipment_id, {})

            equipment.update(costs)

        # Create final records
        final_results = []

        for equipment in equipment_rows:
            record = result.copy()
            record.update(equipment)
            final_results.append(record)

        return final_results, qa


    # Type 2: Numbered equipment extraction
    type2_equipment = extract_type2_equipment(full_text)

    if type2_equipment:

        final_results = []

        for equipment in type2_equipment:
            record = result.copy()
            record.update(equipment)
            final_results.append(record)

        return final_results, qa

    return [result], qa


# ============================================================
# 7. EXPORT RESULTS TO EXCEL
# ============================================================


def save_excel(results, qa_results, existing_data=None, existing_qa=None):

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # --------------------------------------------------
    # 1. CREATE DATAFRAMES
    # --------------------------------------------------

    data_df = pd.DataFrame(results)
    qa_df = pd.DataFrame(qa_results)

    # --------------------------------------------------
    # 2. COMBINE EQUIPMENT ID AND EQUIPMENT NUMBER
    # --------------------------------------------------

    def get_equipment_reference(row):

        equipment_id = row.get("equipment_id")
        equipment_number = row.get("equipment_number")

        if pd.notna(equipment_id) and str(equipment_id).strip():
            return str(equipment_id).strip()

        if pd.notna(equipment_number) and str(equipment_number).strip():
            return str(equipment_number).strip()

        return None

    if "equipment_id" in data_df.columns or "equipment_number" in data_df.columns:
        data_df["equipment_reference_number"] = data_df.apply(
            get_equipment_reference,
            axis=1
        )

    # Remove original columns
    data_df.drop(
        columns=["equipment_id", "equipment_number"],
        errors="ignore",
        inplace=True
    )

    # --------------------------------------------------
    # 3. COMBINE EQUIPMENT RECOMMENDATION AND LKQ CERTIFICATION
    # --------------------------------------------------

    def combine_equipment_assessment(row):

        recommendation = row.get("equipment_recommendation")
        lkq = row.get("lkq_certification")

        recommendation = (
            str(recommendation).strip()
            if pd.notna(recommendation) else ""
        )

        lkq = (
            str(lkq).strip()
            if pd.notna(lkq) else ""
        )

        if recommendation and lkq:
            return f"{recommendation} - {lkq}"

        if recommendation:
            return recommendation

        if lkq:
            return lkq

        return None

    if (
        "equipment_recommendation" in data_df.columns
        or "lkq_certification" in data_df.columns
    ):
        data_df["Equipment_Assessment"] = data_df.apply(
            combine_equipment_assessment,
            axis=1
        )

    # Remove original columns
    data_df.drop(
        columns=[
            "equipment_recommendation",
            "lkq_certification"
        ],
        errors="ignore",
        inplace=True
    )

    # --------------------------------------------------
    # 4. CREATE replacement_required FROM Equipment_Assessment
    # --------------------------------------------------

    if "Equipment_Assessment" in data_df.columns:
        assessment = (
            data_df["Equipment_Assessment"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
        )

        data_df["replacement_required"] = assessment.apply(
            lambda value: "Yes" if "replace" in value else "No"
        )

    # --------------------------------------------------
    # 5. CALCULATE UNIT AGE
    # --------------------------------------------------

    if (
        "date_of_loss" in data_df.columns
        and "equipment_year" in data_df.columns
    ):

        loss_year = pd.to_datetime(
            data_df["date_of_loss"],
            errors="coerce"
        ).dt.year

        equipment_year = pd.to_numeric(
            data_df["equipment_year"],
            errors="coerce"
        )

        data_df["unit_age"] = loss_year - equipment_year

        # Remove negative ages
        data_df.loc[
            data_df["unit_age"] < 0,
            "unit_age"
        ] = None

    else:

        if "unit_age" not in data_df.columns:
            data_df["unit_age"] = None

    # --------------------------------------------------
    # 6. APPEND PREVIOUSLY EXTRACTED WORKBOOK DATA
    # --------------------------------------------------

    if existing_data is not None and not existing_data.empty:
        data_df = pd.concat(
            [existing_data, data_df],
            ignore_index=True,
            sort=False
        )

    if existing_qa is not None and not existing_qa.empty:
        qa_df = pd.concat(
            [existing_qa, qa_df],
            ignore_index=True,
            sort=False
        )

    # --------------------------------------------------
    # 7. CONVERT NUMERIC COLUMNS
    # --------------------------------------------------

    numeric_columns = [
        "equipment_year",
        "equipment_age",
        "unit_age",
        "repair_cost",
        "replacement_cost",
        "Total_repair_cost",
        "Total_replacement_cost",
        "insured_quote_total",
        "insured_market_pricing_total",
        "insured_market_parts_cost",
        "insured_market_labour_cost"
    ]

    for col in numeric_columns:

        if col in data_df.columns:

            data_df[col] = pd.to_numeric(
                data_df[col]
                .astype(str)
                .str.replace(r"[$,]", "", regex=True)
                .str.strip(),
                errors="coerce"
            )

    # --------------------------------------------------
    # 8. ARRANGE EXCEL COLUMNS
    # --------------------------------------------------

    column_order = [
        "source_pdf",
        "processed_datetime",
        "pages_processed",
        "Report_type",
        "report_date",
        "date_of_loss",
        "claim_number",
        "hvaci_file_number",

        "equipment_reference_number",
        "manufacturer",
        "equipment_model",
        "equipment_year",
        "equipment_age",
        "unit_age",

        "equipment_cause_of_loss",
        "insured_quoted_manufacturer",
        "insured_stated_cause_of_loss",
        "Equipment_Assessment",
        "replacement_required",
        

        "repair_cost",
        "replacement_cost",
        "Total_replacement_cost",

        "insured_quote_total",
        "insured_market_pricing_total",
        "insured_market_parts_cost",
        "insured_market_labour_cost"
    ]

    # Keep only columns that exist
    existing_columns = [
        col for col in column_order
        if col in data_df.columns
    ]

    # Retain additional dynamically generated columns
    remaining_columns = [
        col for col in data_df.columns
        if col not in existing_columns
    ]

    data_df = data_df[
        existing_columns + remaining_columns
    ]

    # --------------------------------------------------
    # 9. WRITE EXCEL WORKBOOK
    # --------------------------------------------------

    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl"
    ) as writer:

        data_df.to_excel(
            writer,
            sheet_name="Extracted_Data",
            index=False
        )

        qa_df.to_excel(
            writer,
            sheet_name="QA_Log",
            index=False
        )

        # --------------------------------------------------
        # 10. FORMAT EXCEL WORKSHEETS
        # --------------------------------------------------

        for worksheet in writer.book.worksheets:

            if worksheet.title == "Extracted_Data":

                currency_columns = [
                    "repair_cost",
                    "replacement_cost",
                    "Total_replacement_cost",
                    "insured_quote_total",
                    "insured_market_pricing_total",
                    "insured_market_parts_cost",
                    "insured_market_labour_cost"
                ]

                headers = {
                    cell.value: cell.column
                    for cell in worksheet[1]
                }

                # Apply currency formatting
                for col_name in currency_columns:

                    if col_name in headers:

                        col_num = headers[col_name]

                        for row_num in range(
                            2,
                            worksheet.max_row + 1
                        ):

                            worksheet.cell(
                                row=row_num,
                                column=col_num
                            ).number_format = '$#,##0.00'

            # --------------------------------------------------
            # 11. ADJUST COLUMN WIDTHS
            # --------------------------------------------------

            for cells in worksheet.columns:

                header = str(cells[0].value or "")
                column_letter = cells[0].column_letter

                if header in [
                    "warnings",
                    "missing_fields",
                    "extracted_text_file"
                ]:

                    width = 45

                else:

                    max_length = max(
                        len(str(cell.value or ""))
                        for cell in cells
                    )

                    width = min(
                        max(max_length + 2, 14),
                        35
                    )

                worksheet.column_dimensions[
                    column_letter
                ].width = width

    print(
        f"\nExcel workbook created:\n{EXCEL_FILE}"
    )

# ============================================================
# 8. MAIN PROGRAM
# ============================================================

def normalize_source_pdf(value):
    """Normalize a relative PDF path for case-insensitive comparisons."""
    if pd.isna(value):
        return ""
    return str(value).replace("\\", "/").strip().casefold()


def load_existing_workbook():
    """
    Read the existing output sheets when incremental processing is enabled.
    Returns previous extracted data, previous QA data, and processed PDF paths.
    """
    if not EXCEL_FILE.exists():
        return pd.DataFrame(), pd.DataFrame(), set()

    try:
        existing_data = pd.read_excel(
            EXCEL_FILE,
            sheet_name="Extracted_Data",
            dtype={"source_pdf": str}
        )
    except ValueError:
        existing_data = pd.DataFrame()

    try:
        existing_qa = pd.read_excel(
            EXCEL_FILE,
            sheet_name="QA_Log",
            dtype={"source_pdf": str}
        )
    except ValueError:
        existing_qa = pd.DataFrame()

    processed_files = set()

    # QA_Log is the preferred source because it records one status per PDF.
    if not existing_qa.empty and "source_pdf" in existing_qa.columns:
        for _, row in existing_qa.iterrows():
            status = str(row.get("status", "")).strip().upper()

            # Failed PDFs are not considered successfully processed.
            # They will be retried in the next run.
            if status != "FAILED":
                key = normalize_source_pdf(row.get("source_pdf"))
                if key:
                    processed_files.add(key)

    # Fallback for older workbooks where QA_Log or its source_pdf column
    # is missing. If QA_Log exists, FAILED files remain eligible for retry.
    qa_is_usable = (
        not existing_qa.empty
        and "source_pdf" in existing_qa.columns
        and "status" in existing_qa.columns
    )

    if not qa_is_usable and not existing_data.empty:
        if "source_pdf" in existing_data.columns:
            processed_files.update(
                key for key in (
                    normalize_source_pdf(value)
                    for value in existing_data["source_pdf"].dropna()
                )
                if key
            )

    return existing_data, existing_qa, processed_files


def main():
    run_start = time.perf_counter()

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    fields = load_rules()
    all_pdf_files = find_pdfs()

    if not all_pdf_files:
        print(f"No PDF files found in:\\n{INPUT_DIR}")
        print("Place your PDFs in the input folder and try again.")
        return

    existing_data = None
    existing_qa = None
    processed_before = set()

    if RUN_ONLY_NEW_PDFS:
        existing_data, existing_qa, processed_before = load_existing_workbook()

        pdf_files = [
            pdf_path for pdf_path in all_pdf_files
            if normalize_source_pdf(pdf_path.relative_to(INPUT_DIR))
            not in processed_before
        ]

        print(f"PDFs found in input folder: {len(all_pdf_files)}")
        print(f"Previously processed PDFs: {len(processed_before)}")
        print(f"New PDFs to process: {len(pdf_files)}")
        print("Incremental processing is ON.")

        # If a PDF failed in an earlier run, remove its old failed placeholder
        # before adding the retry result, preventing duplicate/stale rows.
        retry_keys = {
            normalize_source_pdf(pdf_path.relative_to(INPUT_DIR))
            for pdf_path in pdf_files
        }

        if existing_data is not None and not existing_data.empty:
            if "source_pdf" in existing_data.columns:
                existing_data = existing_data[
                    ~existing_data["source_pdf"].apply(
                        lambda value: normalize_source_pdf(value) in retry_keys
                    )
                ]

        if existing_qa is not None and not existing_qa.empty:
            if "source_pdf" in existing_qa.columns:
                existing_qa = existing_qa[
                    ~existing_qa["source_pdf"].apply(
                        lambda value: normalize_source_pdf(value) in retry_keys
                    )
                ]
    else:
        pdf_files = all_pdf_files
        print(f"PDFs found: {len(pdf_files)}")
        print("Incremental processing is OFF. All PDFs will be reprocessed.")

    print(f"Configured columns: {len(fields)}")

    results = []
    qa_results = []

    for index, pdf_path in enumerate(pdf_files, start=1):
        relative_pdf = str(pdf_path.relative_to(INPUT_DIR))
        print(
            f"[{index}/{len(pdf_files)}] "
            f"Processing: {relative_pdf}"
        )

        try:
            pdf_results, qa = process_pdf(pdf_path, fields)

        except Exception as error:
            failed_timestamp = datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")
            pdf_results = [{
                "source_pdf": relative_pdf,
                "processed_datetime": failed_timestamp,
                "pages_processed": None
            }]

            for field_config in fields:
                pdf_results[0][field_config["name"]] = None

            qa = {
                "source_pdf": relative_pdf,
                "status": "FAILED",
                "missing_fields": ", ".join(
                    field["name"] for field in fields
                ),
                "warnings": str(error),
                "extracted_text_file": None
            }

        results.extend(pdf_results)
        qa_results.append(qa)

    # In incremental mode, preserve old workbook rows and append new results.
    # In full mode, pass no existing data so the workbook is rebuilt.
    if RUN_ONLY_NEW_PDFS:
        save_excel(
            results,
            qa_results,
            existing_data=existing_data,
            existing_qa=existing_qa
        )
    else:
        save_excel(results, qa_results)

    successful = sum(
        1 for row in qa_results
        if row["status"] != "FAILED"
    )

    failed = sum(
        1 for row in qa_results
        if row["status"] == "FAILED"
    )

    review = sum(
        1 for row in qa_results
        if row["status"] == "REVIEW"
    )

    print("\\n========== SUMMARY ==========")
    print(f"PDFs in input folder:       {len(all_pdf_files)}")
    print(f"Previously processed:       {len(processed_before) if RUN_ONLY_NEW_PDFS else 0}")
    print(f"New PDFs attempted:         {len(pdf_files)}")
    print(f"Successfully processed:     {successful}")
    print(f"Failed:                     {failed}")
    print(f"Needs review:               {review}")
    print(f"Excel output:                {EXCEL_FILE}")

    total_runtime = time.perf_counter() - run_start
    hours, remainder = divmod(total_runtime, 3600)
    minutes, seconds = divmod(remainder, 60)
    print(f"Total runtime:               {int(hours):02d}:{int(minutes):02d}:{seconds:05.2f} (HH:MM:SS)")

    if RUN_ONLY_NEW_PDFS and not pdf_files:
        print("No new PDFs found. Existing workbook was retained.")


if __name__ == "__main__":
    main()
