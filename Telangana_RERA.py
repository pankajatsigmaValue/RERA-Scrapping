"""Standalone Python script converted from Telangana_RERA.ipynb.

Launches Chrome, opens the Telangana RERA search page with Advanced Search
expanded, pauses for manual CAPTCHA entry and search submission, optionally
jumps to a configured starting page, and scrapes project details + PDFs across
the configured page batch.
"""

from __future__ import annotations

import argparse
from collections import defaultdict
import json
import logging
import os
import re
import time
from time import sleep
import warnings

from bs4 import BeautifulSoup
import pandas as pd
import PyPDF2
import requests
from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    InvalidSessionIdException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


warnings.filterwarnings("ignore")
logging.basicConfig(
    filename="scrape_log.txt",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
)

SEARCH_URL = "https://rerait.telangana.gov.in/SearchList/Search"


def extract_building_names(fsoup):
    building_names = []
    tables = fsoup.find_all("table", class_="table table-bordered table-responsive table-striped")

    for table in tables:
        for row in table.find_all("tr"):
            columns = row.find_all("td")
            if len(columns) == 11:
                part1 = columns[2].text.strip()
                part2 = columns[3].text.strip()
                name = f"{part1} - {part2}" if part2 else part1
                if name:
                    building_names.append(name)
    return building_names


def extract_label_value_pairs(section, prefix, data):
    rows = section.find_all("div", class_="row")
    for row in rows:
        children = row.find_all("div", class_="col-md-3 col-sm-3")
        label = None
        for div in children:
            label_tag = div.find("label")
            text = div.get_text(strip=True)
            if label_tag:
                label = label_tag.get_text(strip=True).rstrip(":")
            elif label and text:
                full_key = f"{prefix}{label}"
                data[full_key] = text
                label = None


def extract_bhk_wise_Saleable_area_per_building(fsoup):
    building_Saleable_list = []
    building_panels = fsoup.find_all("div", class_="x_panel")

    for panel in building_panels:
        if not panel.find("h2", string=lambda s: s and "Building Details" in s):
            continue

        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            cols = rows[i].find_all("td")

            if len(cols) == 11:
                bhk_map = defaultdict(list)

                if i + 1 < len(rows):
                    nested_table = rows[i + 1].find("table")
                    if nested_table:
                        headers = [th.get_text(strip=True).lower() for th in nested_table.find_all("th")]
                        if "apartment type" in headers and (
                            "Saleable area (in sqmts)" in headers or "saleable area (in sqmts)" in headers
                        ):
                            apt_idx = None
                            area_idx = None
                            for idx, header in enumerate(headers):
                                if "apartment type" in header:
                                    apt_idx = idx
                                elif "Saleable area" in header or "saleable area" in header:
                                    area_idx = idx

                            if apt_idx is not None and area_idx is not None:
                                for row in nested_table.find_all("tr"):
                                    sub_cols = row.find_all("td")
                                    if len(sub_cols) > max(apt_idx, area_idx):
                                        apt = sub_cols[apt_idx].get_text(strip=True).lower().replace(" ", "")
                                        area = sub_cols[area_idx].get_text(strip=True)
                                        if area.replace(".", "", 1).isdigit():
                                            bhk_map[apt].append(area)

                if bhk_map:
                    unique_bhk_map = {k: sorted(set(v), key=v.index) for k, v in bhk_map.items()}
                    building_Saleable_list.append(unique_bhk_map)

                i += 2
            else:
                i += 1

    return building_Saleable_list


def extract_Saleable_wise_total_sold_per_building(fsoup):
    result = []
    building_panels = fsoup.find_all("div", class_="x_panel")

    for panel in building_panels:
        if not panel.find("h2", string=lambda s: s and "Building Details" in s):
            continue

        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            row = rows[i]
            cols = row.find_all("td")

            if len(cols) == 11:
                Saleable_map = defaultdict(dict)

                if i + 1 < len(rows):
                    nested_table = rows[i + 1].find("table")
                    if nested_table:
                        headers = [th.get_text(strip=True).lower() for th in nested_table.find_all("th")]
                        try:
                            apt_idx = headers.index("apartment type")
                            area_idx = headers.index("saleable area (in sqmts)")
                            total_idx = headers.index("number of apartment")
                            booked_idx = headers.index("number of booked apartment")
                        except ValueError:
                            i += 2
                            continue

                        for apt_row in nested_table.find_all("tr"):
                            cells = apt_row.find_all("td")
                            if len(cells) > max(apt_idx, area_idx, total_idx, booked_idx):
                                apt = cells[apt_idx].get_text(strip=True).lower().replace(" ", "")
                                area = cells[area_idx].get_text(strip=True)
                                total = cells[total_idx].get_text(strip=True)
                                booked = cells[booked_idx].get_text(strip=True)

                                if not (apt and area and total.isdigit() and booked.isdigit()):
                                    continue

                                if area not in Saleable_map[apt]:
                                    Saleable_map[apt][area] = [0, 0]

                                Saleable_map[apt][area][0] += int(total)
                                Saleable_map[apt][area][1] += int(booked)

                result.append(dict(Saleable_map))
                i += 2
            else:
                i += 1

    return result


def extract_building_info_separate_columns(fsoup):
    names, floors, basements, plinths, podiums = [], [], [], [], []
    stilts, open_parkings, closed_parkings, bhk_summaries = [], [], [], []

    try:
        building_panels = fsoup.find_all("div", class_="x_panel")
        for panel in building_panels:
            title = panel.find("h2")
            if not title or "Building Details" not in title.text:
                continue

            main_table = panel.find("table", class_="table")
            if not main_table:
                continue

            rows = main_table.find_all("tr")
            for i in range(len(rows)):
                cols = rows[i].find_all("td")
                if len(cols) == 11:
                    names.append(cols[2].get_text(strip=True))
                    basements.append(cols[4].get_text(strip=True))
                    plinths.append(cols[5].get_text(strip=True))
                    podiums.append(cols[6].get_text(strip=True))
                    floors.append(
                        int(cols[7].get_text(strip=True)) if cols[7].get_text(strip=True).isdigit() else "NA"
                    )
                    stilts.append(cols[8].get_text(strip=True))
                    open_parkings.append(cols[9].get_text(strip=True))
                    closed_parkings.append(cols[10].get_text(strip=True))

                    bhk_summary = {}
                    if i + 1 < len(rows):
                        nested_tables = rows[i + 1].find_all("table")
                        for nt in nested_tables:
                            headers = [th.get_text(strip=True).lower() for th in nt.find_all("th")]
                            if "apartment type" in headers and (
                                "saleable area (in sqmts)" in headers or "Saleable area (in sqmts)" in headers
                            ):
                                try:
                                    apt_idx = headers.index("apartment type")
                                    area_idx = (
                                        headers.index("saleable area (in sqmts)")
                                        if "saleable area (in sqmts)" in headers
                                        else headers.index("Saleable area (in sqmts)")
                                    )
                                    total_idx = headers.index("number of apartment")
                                    sold_idx = headers.index("number of booked apartment")
                                except Exception:
                                    continue

                                for sub_row in nt.find_all("tr")[1:]:
                                    sub_cols = sub_row.find_all("td")
                                    if len(sub_cols) > max(apt_idx, area_idx, total_idx, sold_idx):
                                        apt = sub_cols[apt_idx].get_text(strip=True)
                                        area = sub_cols[area_idx].get_text(strip=True)
                                        total = sub_cols[total_idx].get_text(strip=True)
                                        sold = sub_cols[sold_idx].get_text(strip=True)
                                        try:
                                            area_float = float(re.sub(r"\.{2,}", ".", area.split("+")[0]))
                                            total_int = int(total)
                                            sold_int = int(sold)
                                        except Exception:
                                            continue

                                        if apt not in bhk_summary:
                                            bhk_summary[apt] = {"total": 0, "sold": 0, "areas": []}
                                        bhk_summary[apt]["total"] += total_int
                                        bhk_summary[apt]["sold"] += sold_int
                                        bhk_summary[apt]["areas"].append(area_float)

                    for v in bhk_summary.values():
                        v["avg_area"] = round(sum(v["areas"]) / len(v["areas"]), 2) if v["areas"] else 0.0
                        del v["areas"]

                    bhk_summaries.append(bhk_summary)

    except Exception as e:
        logging.error(f"[ERROR] in extract_building_info: {e}")

    return {
        "Building Names": names,
        "Number of Slab of Super Structure": floors,
        "Number of Basement": basements,
        "Number of Plinth": plinths,
        "Number of Podium": podiums,
        "Number of Stilts": stilts,
        "Number of Open Parking": open_parkings,
        "Total Parking Area (In sqmts)": closed_parkings,
        "BHK Summary": bhk_summaries,
    }


def extract_building_wise_total_sold(fsoup):
    sold_totals = []
    building_panels = fsoup.find_all("div", class_="x_panel")

    for panel in building_panels:
        if not panel.find("h2", string=lambda s: s and "Building Details" in s):
            continue

        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            cols = rows[i].find_all("td")
            if len(cols) == 11:
                name = cols[2].get_text(strip=True)
                total_units = 0
                total_sold = 0
                if i + 1 < len(rows):
                    nested_table = rows[i + 1].find("table")
                    if nested_table:
                        headers = [th.get_text(strip=True).lower() for th in nested_table.find_all("th")]
                        try:
                            total_idx = headers.index("number of apartment")
                            sold_idx = headers.index("number of booked apartment")
                        except ValueError:
                            i += 2
                            continue

                        for row in nested_table.find_all("tr"):
                            cells = row.find_all("td")
                            if len(cells) > max(total_idx, sold_idx):
                                try:
                                    total_units += int(cells[total_idx].get_text(strip=True))
                                    total_sold += int(cells[sold_idx].get_text(strip=True))
                                except Exception:
                                    continue

                sold_totals.append([name, total_units, total_sold])
                i += 2
            else:
                i += 1

    return sold_totals


def extract_plot_details(fsoup):
    try:
        headers = [h.text.strip() for h in fsoup.find_all("h2")]
        if "Plot Details" not in headers:
            return "NA"

        all_tables = fsoup.find_all("table", class_="table table-bordered table-responsive table-striped")
        plot_table = None
        for table in all_tables:
            headers_row = table.find("tr")
            if headers_row and any("Plot" in th.text for th in headers_row.find_all("th")):
                plot_table = table
                break
        if plot_table:
            return [[cell.text.strip() for cell in row.find_all("td")] for row in plot_table.find_all("tr")[1:]]
        return "NA"
    except (AttributeError, IndexError) as e:
        logging.error(f"Error parsing Plot Details: {e}")
        return "NA"


def extract_building_wise_full_data(fsoup):
    building_data = []
    building_panels = fsoup.find_all("div", class_="x_panel")

    for panel in building_panels:
        if not panel.find("h2", string=lambda s: s and "Building Details" in s):
            continue

        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            cols = rows[i].find_all("td")
            if len(cols) == 11 and i + 1 < len(rows):
                nested_table = rows[i + 1].find("table")
                if nested_table:
                    full_dict = {}
                    data_rows = nested_table.find_all("tr")[1:]
                    for row in data_rows:
                        cells = row.find_all("td")
                        if len(cells) == 7:
                            try:
                                sr_no = int(cells[0].get_text(strip=True))
                                floor_id = int(cells[1].get_text(strip=True))
                                mortgage = cells[2].get_text(strip=True)
                                apt_type = cells[3].get_text(strip=True)
                                area = float(cells[4].get_text(strip=True))
                                total = int(cells[5].get_text(strip=True))
                                full_dict[sr_no] = [floor_id, mortgage, apt_type, area, total]
                            except Exception:
                                continue
                    building_data.append(full_dict)
                i += 2
            else:
                i += 1

    return building_data


def consolidate_promoter_details(df):
    """Store promoter fields as a JSON object and drop the duplicate project-name field."""
    promoter_columns = [
        col for col in df.columns if "promoter" in str(col).lower() and str(col) != "Promoter Details"
    ]

    if "Promoter Details" not in df.columns:
        df["Promoter Details"] = "{}"

    for index, row in df.iterrows():
        promoter_details = {}
        existing = row.get("Promoter Details")

        if isinstance(existing, dict):
            promoter_details.update(existing)
        elif isinstance(existing, str) and existing.strip():
            try:
                parsed = json.loads(existing)
            except json.JSONDecodeError as exc:
                raise ValueError(f"Invalid Promoter Details JSON at row {index}") from exc
            if not isinstance(parsed, dict):
                raise ValueError(f"Promoter Details must be a JSON object at row {index}")
            promoter_details.update(parsed)
        elif existing is not None and not (isinstance(existing, float) and pd.isna(existing)):
            raise TypeError(f"Promoter Details must be a dictionary or JSON object at row {index}")

        for col in promoter_columns:
            value = row[col]
            if isinstance(value, float) and pd.isna(value):
                continue
            if value is None or (isinstance(value, str) and value.strip() == ""):
                continue
            if isinstance(value, (dict, list)) and not value:
                continue
            promoter_details[str(col)] = value

        df.at[index, "Promoter Details"] = json.dumps(promoter_details, ensure_ascii=False)

    columns_to_drop = promoter_columns + ["Project - Project Name"]
    return df.drop(columns=columns_to_drop, errors="ignore")


def extract_past_experience_table(fsoup):
    try:
        experience_div = fsoup.find("div", id="DivExp")
        if not experience_div:
            return []

        content_div = experience_div.find("div", class_="top-mgr-15")
        if not content_div:
            return []

        table = content_div.find("table", class_="table table-striped grid-table")
        if not table:
            return []

        headers = [th.get_text(strip=True) for th in table.find_all("th")]
        experience_list = []

        for row in table.find_all("tr"):
            cols = row.find_all("td")
            if len(cols) == len(headers):
                row_data = {headers[i]: cols[i].get_text(strip=True) for i in range(len(headers))}
                experience_list.append(row_data)

        return experience_list
    except Exception as e:
        logging.error(f"Failed to extract past experience table: {str(e)}")
        return []


def rera_data(fsoup, project_id=None):
    data = {}
    try:
        promoter_section = fsoup.find("div", id="DivPInfo")
        if promoter_section:
            for panel in promoter_section.find_all("div", class_="x_panel"):
                extract_label_value_pairs(panel, prefix="Promoter - ", data=data)
        project_section = fsoup.find("div", id="DivProject")
        if project_section:
            for panel in project_section.find_all("div", class_="x_panel"):
                extract_label_value_pairs(panel, prefix="Project - ", data=data)
        rename_map = {
            "Promoter - Name": "Promoter - Organization Name",
            "Promoter - Do you have any Past Experience ?": "Promoter - Past Experience",
            "Promoter - Any criminal or police case/ cases pending ?": "Promoter - Criminal Case Pending",
            "Promoter - Does Applicant have GST Number ?": "Promoter - GST Declaration",
            "Promoter - GST Number": "Promoter - GST Number",
        }
        for old_key, new_key in rename_map.items():
            if old_key in data:
                data[new_key] = data.pop(old_key)

        data["Building wise completion date"] = extract_building_names(fsoup)
        data["BHK-wise Saleable Area"] = extract_bhk_wise_Saleable_area_per_building(fsoup)
        data["Saleable-wise Total/Sold"] = extract_Saleable_wise_total_sold_per_building(fsoup)
        data["Building_wise_total_sold"] = extract_building_wise_total_sold(fsoup)
        data["Plot_Details"] = extract_plot_details(fsoup)
        data["Promoter - Past Experience Table"] = extract_past_experience_table(fsoup)
        building_data = extract_building_info_separate_columns(fsoup)
        data.update(building_data)

        df = pd.DataFrame([data])

        if "BHK Summary" in df.columns:
            bhk_json = json.dumps(df.at[0, "BHK Summary"], ensure_ascii=False)
            bhk_chunks = [bhk_json[i : i + 30000] for i in range(0, len(bhk_json), 30000)]
            for idx, chunk in enumerate(bhk_chunks, start=1):
                df[f"BHK Summary {idx}"] = chunk
            del df["BHK Summary"]

        if "Saleable-wise Total/Sold" in df.columns:
            Saleable_json = json.dumps(df.at[0, "Saleable-wise Total/Sold"], ensure_ascii=False)
            Saleable_chunks = [Saleable_json[i : i + 30000] for i in range(0, len(Saleable_json), 30000)]
            for idx, chunk in enumerate(Saleable_chunks, start=1):
                df[f"Saleable-wise Total/Sold {idx}"] = chunk
            del df["Saleable-wise Total/Sold"]

        building_full_data = extract_building_wise_full_data(fsoup)
        building_full_json = json.dumps(building_full_data, ensure_ascii=False)
        building_full_chunks = [building_full_json[i : i + 30000] for i in range(0, len(building_full_json), 30000)]
        for idx, chunk in enumerate(building_full_chunks, start=1):
            df[f"Building_Wise_Full_Details_{idx}"] = chunk

        past_exp_json = json.dumps(data["Promoter - Past Experience Table"], ensure_ascii=False)
        past_exp_chunks = [past_exp_json[i : i + 30000] for i in range(0, len(past_exp_json), 30000)]
        for idx, chunk in enumerate(past_exp_chunks, start=1):
            df[f"Past Experience Table {idx}"] = chunk
        del df["Promoter - Past Experience Table"]

        return df

    except Exception as e:
        pid_msg = f" for Project ID: {project_id}" if project_id else ""
        logging.error(f"Failed to process project{pid_msg} due to: {str(e)}")
        return pd.DataFrame([{}])


def project_detail_page(driver):
    WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
    return BeautifulSoup(driver.page_source, "html.parser")


def extract_certificate_dates(pdf_path):
    commencing_from = ""
    ending_with = ""
    bottom_left = ""
    rera_id = ""
    try:
        with open(pdf_path, "rb") as file:
            reader = PyPDF2.PdfReader(file)
            all_text = ""
            for page in reader.pages:
                text = page.extract_text()
                if text:
                    all_text += " " + re.sub(r"\s+", " ", text)
            cfrom = re.findall(r"commencing from (\d{2}/\d{2}/\d{4})", all_text, flags=re.IGNORECASE)
            end = re.findall(r"ending with (\d{2}/\d{2}/\d{4})", all_text, flags=re.IGNORECASE)
            any_dates = re.findall(r"Dated: (\d{2}/\d{2}/\d{4})", all_text)
            rera_id_match = re.search(
                r"project registration number\s*[:\-]?\s*([A-Z0-9]+)", all_text, flags=re.IGNORECASE
            )
            if cfrom:
                commencing_from = cfrom[0]
            if end:
                ending_with = end[0]
            if any_dates:
                bottom_left = any_dates[-1]
            if rera_id_match:
                rera_id = rera_id_match.group(1)
        return commencing_from, ending_with, bottom_left, rera_id
    except Exception as e:
        print(f"Error reading PDF: {e}")
        return "", "", "", ""


def download_pdf(pdf_url, out_path):
    try:
        r = requests.get(pdf_url, verify=False, timeout=30)
        r.raise_for_status()
        with open(out_path, "wb") as f:
            f.write(r.content)
        return True
    except Exception as e:
        print(f"❌ Error downloading PDF: {e}")
        return False


ILLEGAL_EXCEL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def sanitize_excel_value(value):
    if isinstance(value, (list, dict)):
        value = json.dumps(value, ensure_ascii=False)
    if isinstance(value, str):
        return ILLEGAL_EXCEL_CHARS_RE.sub("", value)
    return value


def get_jsonl_path(excel_path):
    stem, _ = os.path.splitext(excel_path)
    return f"{stem}.jsonl"


def load_resume_state(excel_path, projects_per_page=10):
    """Load previously saved records, serials, URLs, and last page from JSONL (or non-empty Excel)."""
    jsonl_path = get_jsonl_path(excel_path)
    records = []
    seen_serials = set()
    seen_urls = set()
    last_page = None

    def _track_record(rec):
        nonlocal last_page
        serial_str = re.sub(r"\D+", "", str(rec.get("Serial_Number") or ""))
        if serial_str:
            seen_serials.add(int(serial_str))
        view_url = str(rec.get("View_Details_URL") or "").strip()
        if view_url:
            seen_urls.add(view_url)
        page_val = rec.get("Scraped_Page")
        if isinstance(page_val, (int, float)) and not pd.isna(page_val):
            p = int(page_val)
            last_page = p if last_page is None else max(last_page, p)

    if os.path.exists(jsonl_path) and os.path.getsize(jsonl_path) > 0:
        with open(jsonl_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    rec = json.loads(line)
                    records.append(rec)
                    _track_record(rec)
                except json.JSONDecodeError:
                    continue
    elif os.path.exists(excel_path) and os.path.getsize(excel_path) > 0:
        try:
            existing_df = pd.read_excel(excel_path)
            records = existing_df.fillna("").to_dict(orient="records")
            for rec in records:
                _track_record(rec)
        except Exception as e:
            print("⚠️ Could not read existing Excel:", e)

    if last_page is None and seen_serials:
        last_page = ((max(seen_serials) - 1) // projects_per_page) + 1
    return records, seen_serials, seen_urls, last_page


def append_record_jsonl(jsonl_path, record):
    parent_dir = os.path.dirname(os.path.abspath(jsonl_path))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)
    with open(jsonl_path, "a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")
        f.flush()
        os.fsync(f.fileno())


def export_excel_atomic(records, file_path, standard_columns):
    if not records:
        return standard_columns

    df = pd.DataFrame(records).fillna("")
    for col in df.columns:
        if standard_columns is None:
            standard_columns = df.columns.tolist()
        elif col not in standard_columns:
            standard_columns.append(col)

    for col in standard_columns:
        if col not in df.columns:
            df[col] = ""

    df = df[standard_columns]
    for col in df.columns:
        df[col] = df[col].apply(sanitize_excel_value)

    parent_dir = os.path.dirname(os.path.abspath(file_path))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)

    tmp_path = f"{file_path}.tmp.xlsx"
    df.to_excel(tmp_path, index=False, engine="openpyxl")
    os.replace(tmp_path, file_path)
    print(f"✅ Saved {len(df)} rows | Columns: {len(standard_columns)} -> {file_path}")
    return standard_columns


def process_project(driver, result, i, standard_columns):
    try:
        try:
            close_btn = WebDriverWait(driver, 2).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, ".modal-footer button.btn.btn-default"))
            )
            close_btn.click()
            WebDriverWait(driver, 5).until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "#pdfDocShowModal"))
            )
        except Exception:
            try:
                driver.execute_script("$('.modal').modal('hide');")
                sleep(1)
            except Exception:
                pass

        cells = result.find_elements(By.TAG_NAME, "td")

        if len(cells) >= 6:
            project_name = cells[1].text.strip() if len(cells) > 1 else ""
            promoter_name = cells[2].text.strip() if len(cells) > 2 else ""

            certificate_link = None
            if len(cells) > 5:
                try:
                    certificate_link = cells[5].find_element(By.CSS_SELECTOR, 'a.btn-success, a[onclick*="showFile"]')
                except Exception:
                    try:
                        certificate_link = cells[5].find_element(By.TAG_NAME, "a")
                    except Exception:
                        pass

            project_link = None
            if len(cells) > 3:
                try:
                    view_links = cells[3].find_elements(By.TAG_NAME, "a")
                    for link in view_links:
                        href = link.get_attribute("href")
                        if "PrintPreview" in href or "view" in href.lower():
                            project_link = link
                            print(f"  ✅ Found View Details link: {href}")
                            break
                except Exception as e:
                    print(f"  ⚠️ Error finding view link: {e}")

            base_data = {
                "Project Name": project_name,
                "Promoter Name": promoter_name,
                "Serial_Number": cells[0].text.strip() if len(cells) > 0 else "",
                "Last_Modified_Date": cells[4].text.strip() if len(cells) > 4 else "",
                "View_Details_URL": project_link.get_attribute("href").strip() if project_link else "",
            }

            detail_df = pd.DataFrame()
            if project_link:
                try:
                    href = project_link.get_attribute("href")
                    print("  🔗 Opening project details page...")
                    driver.execute_script("window.open(arguments[0]);", href)
                    sleep(2)
                    driver.switch_to.window(driver.window_handles[-1])
                    fsoup = project_detail_page(driver)
                    detail_df = rera_data(fsoup, project_id=f"Project_{i + 1}")
                    print("  ✅ Project details extracted successfully")
                    driver.close()
                    driver.switch_to.window(driver.window_handles[0])
                except Exception as e:
                    print(f"  ⚠️ Error extracting project details: {e}")
                    if len(driver.window_handles) > 1:
                        driver.close()
                        driver.switch_to.window(driver.window_handles[0])
            else:
                print(f"  ⚠️ No View Details link found for project {i + 1}")

            pdf_data = {}
            if certificate_link:
                for attempt in range(3):
                    try:
                        driver.execute_script("arguments[0].scrollIntoView(true);", certificate_link)
                        sleep(0.5)
                        certificate_link.click()
                        print("  🔗 Clicked certificate button")
                        break
                    except Exception as e:
                        print(f"  Attempt {attempt + 1} for certificate button: {e}")
                        driver.execute_script("$('.modal').modal('hide');")
                        sleep(1)
                else:
                    print("  ⚠️ Certificate button not clickable after retries")

                try:
                    WebDriverWait(driver, 8).until(
                        EC.visibility_of_element_located((By.XPATH, '//*[@id="divDocumentShowPopUp"]/iframe'))
                    )
                    iframe = driver.find_element(By.XPATH, '//*[@id="divDocumentShowPopUp"]/iframe')
                    pdf_src = iframe.get_attribute("src")
                    base_url = driver.current_url.split("/SearchList")[0]
                    pdf_url = pdf_src if pdf_src.startswith("http") else base_url + pdf_src

                    serial_digits = re.sub(r"\D+", "", base_data["Serial_Number"])
                    cert_suffix = serial_digits or str(i + 1)
                    pdf_file = f"certificates/certificate_{cert_suffix}.pdf"
                    os.makedirs(os.path.dirname(pdf_file), exist_ok=True)
                    pdf_status = download_pdf(pdf_url, pdf_file)

                    commencing_from, ending_with, bottom_left, rera_id = ("", "", "", "")
                    if pdf_status:
                        commencing_from, ending_with, bottom_left, rera_id = extract_certificate_dates(pdf_file)
                        print("  ✅ Certificate downloaded and processed")

                    pdf_data = {
                        "Certificate_File": pdf_file if pdf_status else "",
                        "Commencing_From": commencing_from,
                        "Ending_With": ending_with,
                        "Certificate_BottomLeft_Date": bottom_left,
                        "RERA_ID": rera_id,
                    }

                    try:
                        close_btn = WebDriverWait(driver, 3).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, ".modal-footer button.btn.btn-default"))
                        )
                        close_btn.click()
                        WebDriverWait(driver, 6).until(
                            EC.invisibility_of_element_located((By.CSS_SELECTOR, "#pdfDocShowModal"))
                        )
                    except Exception:
                        driver.execute_script("$('.modal').modal('hide');")
                        sleep(1)
                except TimeoutException:
                    print("  ⚠️ Certificate modal timeout")
            else:
                print("  ⚠️ No certificate button found")

            df_final = pd.DataFrame([base_data])
            if not detail_df.empty:
                detail_df = detail_df.reset_index(drop=True)
                df_final = pd.concat([df_final, detail_df], axis=1)
            if pdf_data:
                pdf_df = pd.DataFrame([pdf_data])
                df_final = pd.concat([df_final, pdf_df], axis=1)

            df_final = consolidate_promoter_details(df_final)
            if standard_columns is None:
                standard_columns = df_final.columns.tolist()
            else:
                for col in df_final.columns:
                    if col not in standard_columns:
                        standard_columns.append(col)

            return df_final, f"✅ Project {i + 1} processed", standard_columns
        return None, f"❌ Error processing project {i + 1}: Not enough cells in row (found {len(cells)})", standard_columns

    except Exception as e:
        try:
            driver.execute_script("$('.modal').modal('hide');")
            sleep(1)
        except Exception:
            pass
        return None, f"❌ Error processing project {i + 1}: {str(e)}", standard_columns


def get_page_signature(d):
    result_table = d.find_element(By.ID, "projectTable")
    results = result_table.find_elements(By.XPATH, ".//tbody/tr")
    results = [r for r in results if r.find_elements(By.TAG_NAME, "td")]
    return tuple(row.text for row in results)


def get_current_page_number(d):
    """Read current page number from footer 'Page: X of Y' if visible."""
    try:
        body_text = d.find_element(By.TAG_NAME, "body").text
        match = re.search(r"Page\s*:\s*(\d+)\s*of\s*\d+", body_text, flags=re.IGNORECASE)
        if match:
            return int(match.group(1))
    except Exception:
        pass
    return None


def click_next_page(d, current_page, prev_signature, retries=2):
    """Click #btnNext and wait for non-empty new table rows. Return True if advanced."""
    for attempt in range(retries + 1):
        next_buttons = d.find_elements(By.ID, "btnNext")
        if not next_buttons:
            print(f"\n⚠️ Next button unavailable at page {current_page}.")
            return False

        next_button = next_buttons[0]
        next_class = (next_button.get_attribute("class") or "").lower().split()
        parent_class = (next_button.find_element(By.XPATH, "..").get_attribute("class") or "").lower().split()
        if (
            not next_button.is_enabled()
            or next_button.get_attribute("aria-disabled") == "true"
            or "disabled" in next_class
            or "disabled" in parent_class
        ):
            print(f"\n⚠️ Next is disabled at page {current_page}.")
            return False

        try:
            d.execute_script("arguments[0].scrollIntoView({block: 'center'});", next_button)
            try:
                next_button.click()
            except ElementClickInterceptedException:
                d.execute_script("arguments[0].click();", next_button)

            def _page_changed(driver_ref):
                sig = get_page_signature(driver_ref)
                return bool(sig) and sig != prev_signature

            WebDriverWait(d, 30, ignored_exceptions=(StaleElementReferenceException,)).until(_page_changed)
            return True
        except (TimeoutException, StaleElementReferenceException):
            if attempt < retries:
                print(f"⚠️ Retrying Next click from page {current_page} (attempt {attempt + 2}/{retries + 1})...")
                sleep(1)
            else:
                print(f"\n⚠️ Next did not load new results within 30 seconds at page {current_page}.")
                return False
    return False


def advance_to_start_page(d, target_page):
    """Advance from the current page to target_page by clicking #btnNext."""
    current_page = get_current_page_number(d) or 1
    if current_page >= target_page:
        print(f"Already at page {current_page}; starting scraping.")
        return current_page

    print(f"Advancing from page {current_page} to page {target_page} using Next button...")
    while current_page < target_page:
        prev_signature = get_page_signature(d)
        if not click_next_page(d, current_page, prev_signature):
            raise RuntimeError(
                f"Stopped while advancing to page {target_page}: pagination ended or timed out at page {current_page}."
            )
        detected_page = get_current_page_number(d)
        current_page = detected_page if detected_page and detected_page > current_page else current_page + 1
        if current_page % 10 == 0 or current_page == target_page:
            print(f"⏭️ Reached page {current_page}/{target_page}")
    return current_page


def parse_args():
    parser = argparse.ArgumentParser(description="Standalone Telangana RERA page-batch scraper.")
    parser.add_argument("--start-page", type=int, default=501, help="Start page number (default: 501).")
    parser.add_argument("--end-page", type=int, default=1150, help="End page number (default: 1150).")
    parser.add_argument(
        "--min-serial",
        type=int,
        default=5001,
        help="Skip rows with Serial_Number below this value (default: 5001).",
    )
    parser.add_argument(
        "--output",
        default=os.path.join(os.getcwd(), "Telangana_Rera_501_1150.xlsx"),
        help="Output Excel file path (default: ./Telangana_Rera_501_1150.xlsx).",
    )

    return parser.parse_args()


def main():
    args = parse_args()
    start_time = time.time()
    projects_per_page = 10
    batch_start_page = args.start_page
    batch_end_page = args.end_page
    min_serial = args.min_serial
    file_path = args.output
    jsonl_path = get_jsonl_path(file_path)
    records, seen_serials, seen_urls, last_page = load_resume_state(file_path, projects_per_page)
    standard_columns = list(records[0].keys()) if records else None
    effective_start_page = (
        max(batch_start_page, last_page) if last_page is not None and last_page <= batch_end_page else batch_start_page
    )
    if records:
        last_rec = records[-1]
        print(
            f"♻️ Resuming with {len(records)} saved records from {jsonl_path} | "
            f"Last scraped: Page {last_page}, Serial #{last_rec.get('Serial_Number', '?')} "
            f"({last_rec.get('Project Name', '')}) -> jumping to Page {effective_start_page}."
        )

    option = webdriver.ChromeOptions()
    driver = webdriver.Chrome(options=option)
    driver.maximize_window()

    project_count = 0
    try:
        driver.get(SEARCH_URL)
        wait = WebDriverWait(driver, 15)
        wait.until(EC.element_to_be_clickable((By.ID, "Promoter"))).click()
        wait.until(EC.element_to_be_clickable((By.ID, "btnAdvance"))).click()

        print("Search page ready. Select District/filters if needed, enter the CAPTCHA in Chrome, and click Search.")
        input("After the search results table loads in Chrome, press Enter here to continue...")

        while not driver.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td"):
            choice = input(
                "No search results loaded yet. Enter CAPTCHA & click Search in Chrome, then press Enter (or type 'quit' to stop): "
            ).strip().lower()
            if choice == "quit":
                raise RuntimeError("Stopped by user before search results were loaded.")

        page_count = advance_to_start_page(driver, effective_start_page)
        print(f"Starting scraping from page {page_count} (min serial: {min_serial}) through page {batch_end_page}.")
        seen_pages = set()

        while True:
            try:
                WebDriverWait(driver, 15).until(
                    lambda d: d.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td")
                    or "no records found" in d.find_element(By.TAG_NAME, "body").text.lower()
                )
            except TimeoutException:
                page_text = driver.find_element(By.TAG_NAME, "body").text
                if "no records found" in page_text.lower():
                    print("No project records found.")
                    break
                raise RuntimeError("Timed out waiting for the project results table after search.")

            if (
                "no records found" in driver.find_element(By.TAG_NAME, "body").text.lower()
                and not driver.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td")
            ):
                print("No project records found.")
                break

            result_table = driver.find_element(By.ID, "projectTable")
            results = result_table.find_elements(By.XPATH, ".//tbody/tr")
            results = [r for r in results if r.find_elements(By.TAG_NAME, "td")]
            page_signature = tuple(row.text for row in results)
            if page_signature in seen_pages:
                print(
                    f"\n⚠️ Pagination repeated an earlier page at page {page_count}; stopping to avoid duplicate projects."
                )
                break
            seen_pages.add(page_signature)

            print(f"\n🔁 Scraping Page {page_count}... Found {len(results)} projects")

            for idx in range(min(projects_per_page, len(results))):
                current_rows = [
                    r
                    for r in driver.find_element(By.ID, "projectTable").find_elements(By.XPATH, ".//tbody/tr")
                    if r.find_elements(By.TAG_NAME, "td")
                ]
                if idx >= len(current_rows):
                    break

                row_cells = current_rows[idx].find_elements(By.TAG_NAME, "td")
                serial_digits = re.sub(r"\D+", "", row_cells[0].text.strip()) if row_cells else ""
                serial_num = int(serial_digits) if serial_digits else None
                row_view_url = ""
                if len(row_cells) > 3:
                    for link in row_cells[3].find_elements(By.TAG_NAME, "a"):
                        href = (link.get_attribute("href") or "").strip()
                        if "PrintPreview" in href or "view" in href.lower():
                            row_view_url = href
                            break
                if (
                    (serial_num is not None and (serial_num < min_serial or serial_num in seen_serials))
                    or (row_view_url and row_view_url in seen_urls)
                ):
                    print(f"  ⏭️ Skipping Serial #{serial_num} (already scraped / below min_serial={min_serial})")
                    continue

                df, status, standard_columns = process_project(driver, current_rows[idx], project_count, standard_columns)
                print(status)

                if df is not None and not df.empty:
                    rec = {k: sanitize_excel_value(v) for k, v in df.iloc[0].to_dict().items()}
                    rec["Scraped_Page"] = page_count
                    append_record_jsonl(jsonl_path, rec)
                    records.append(rec)
                    if serial_num is not None:
                        seen_serials.add(serial_num)
                    if row_view_url:
                        seen_urls.add(row_view_url)

                project_count += 1

            standard_columns = export_excel_atomic(records, file_path, standard_columns)

            if page_count >= batch_end_page:
                print(f"\nCompleted requested page batch {batch_start_page}-{batch_end_page}.")
                break

            if not click_next_page(driver, page_count, page_signature):
                print(f"Stopping pagination at page {page_count} (batch end: {batch_end_page}).")
                break
            page_count += 1

        elapsed_time = time.time() - start_time
        print(f"\n✅ Total Time Taken to Scrape {project_count} Projects: {elapsed_time:.2f} seconds")
        print(f"📁 Data saved to: {file_path}")
    except (InvalidSessionIdException, WebDriverException) as exc:
        print(f"\n❌ Browser session error: {exc}")
    except KeyboardInterrupt:
        print("\n⏹️ Interrupted by user; saving collected records...")
    finally:
        export_excel_atomic(records, file_path, standard_columns)
        try:
            driver.quit()
        except Exception:
            pass


if __name__ == "__main__":
    main()
