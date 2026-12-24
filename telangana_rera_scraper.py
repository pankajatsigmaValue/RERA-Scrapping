"""Standalone district-wise Telangana RERA scraper with manual CAPTCHA entry.

Designed to split Telangana's 33 districts across multiple PCs (pc1, pc2, pc3, or
custom district lists/ranges), keep CAPTCHA entry manual in the visible Chrome
window, and persist scraped rows safely using append-only JSONL + atomic Excel
exports.
"""

from __future__ import annotations

import argparse
from collections import defaultdict
import json
import logging
import os
import re
import time
from typing import Any
import warnings

from bs4 import BeautifulSoup
import pandas as pd
import requests
from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    InvalidSessionIdException,
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait
import urllib3

try:
    import PyPDF2 as pdf_reader_lib
except ImportError:  # pragma: no cover - fallback for newer pypdf installs
    import pypdf as pdf_reader_lib  # type: ignore[no-redef]


SEARCH_URL = "https://rerait.telangana.gov.in/SearchList/Search"
EXCEL_CELL_LIMIT = 30000
ILLEGAL_EXCEL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# Balanced 3-PC split (~3,810 projects per PC based on district project counts)
PC_DISTRICT_SPLITS: dict[str, list[str]] = {
    "pc1": [
        "Ranga Reddy",
        "Mancherial",
        "Bhadradri Kothagudem",
        "Adilabad",
        "Wanaparthy",
        "Jayashankar Bhupalpally",
        "Kumuram Bheem Asifabad",
    ],
    "pc2": [
        "Medchal-Malkajgiri",
        "Mahabubnagar",
        "Nizamabad",
        "Karimnagar",
        "Suryapet",
        "Nagarkurnool",
        "Medak",
        "Jangaon",
        "Mahabubabad",
        "Jogulamba Gadwal",
        "Rajanna Sircilla",
        "Mulugu",
    ],
    "pc3": [
        "Sangareddy",
        "Hyderabad",
        "Warangal Urban",
        "Yadadri Bhuvanagiri",
        "Khammam",
        "Vikarabad",
        "Nalgonda",
        "Siddipet",
        "Kamareddy",
        "Jagtial",
        "Peddapalli",
        "Nirmal",
        "Warangal Rural",
        "Narayanpet",
    ],
}

# Common spelling/naming aliases between user lists and portal dropdown labels
DISTRICT_ALIASES: dict[str, list[str]] = {
    "rangareddy": ["ranga reddy", "rangareddy"],
    "medchalmalkajgiri": ["medchal malkajgiri", "medchal-malkajgiri", "medchal"],
    "warangalurbanhanumakonda": ["warangal urban", "hanumakonda", "hanamkonda"],
    "warangalurban": ["warangal urban", "hanumakonda", "hanamkonda"],
    "hanumakonda": ["hanumakonda", "warangal urban", "hanamkonda"],
    "warangalruralwarangal": ["warangal rural", "warangal"],
    "warangalrural": ["warangal rural", "warangal"],
    "jagityal": ["jagtial", "jagityal"],
    "jagtial": ["jagtial", "jagityal"],
    "kumurambheemasifabad": ["kumuram bheem asifabad", "komaram bheem asifabad", "komaram bheem"],
    "komarambheemasifabad": ["komaram bheem asifabad", "kumuram bheem asifabad", "komaram bheem"],
    "yadradribhuvanagiri": ["yadadri bhuvanagiri", "yadadri"],
    "yadadribhuvanagiri": ["yadadri bhuvanagiri", "yadadri"],
    "jogulambagadwal": ["jogulamba gadwal", "gadwal"],
    "jayashankarbhupalpally": ["jayashankar bhupalpally", "bhupalpally"],
    "bhadradrikothagudem": ["bhadradri kothagudem", "kothagudem"],
    "rajannasircilla": ["rajanna sircilla", "sircilla"],
}


def setup_logging(log_path: str = "scrape_log.txt") -> None:
    """Configure file logging and suppress urllib3 insecure-SSL warnings."""
    warnings.filterwarnings("ignore")
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    log_dir = os.path.dirname(os.path.abspath(log_path))
    if log_dir:
        os.makedirs(log_dir, exist_ok=True)
    logging.basicConfig(
        filename=log_path,
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def sanitize_filename(name: str) -> str:
    """Return a filesystem-safe version of a district or project label."""
    cleaned = re.sub(r"[^a-zA-Z0-9_-]+", "_", name.strip()).strip("_")
    return cleaned or "unknown"


def sanitize_excel_text(value: Any) -> Any:
    """Remove control characters rejected by openpyxl and serialize lists/dicts."""
    if isinstance(value, (list, dict)):
        value = json.dumps(value, ensure_ascii=False)
    if isinstance(value, str):
        return ILLEGAL_EXCEL_CHARS_RE.sub("", value)
    return value


def normalize_district_key(name: str) -> str:
    """Normalize a district name for fuzzy matching against dropdown options."""
    base = re.sub(r"\([^)]*\)", "", name)
    return re.sub(r"[^a-z0-9]", "", base.lower())


def match_district_option(target: str, options: list[str]) -> str | None:
    """Find the best matching dropdown option text for a requested district name."""
    target_norm = normalize_district_key(target)
    if not target_norm:
        return None

    option_map = {normalize_district_key(opt): opt for opt in options}
    if target_norm in option_map:
        return option_map[target_norm]

    full_norm = re.sub(r"[^a-z0-9]", "", target.lower())
    for alias in DISTRICT_ALIASES.get(full_norm, []) + DISTRICT_ALIASES.get(target_norm, []):
        alias_norm = normalize_district_key(alias)
        if alias_norm in option_map:
            return option_map[alias_norm]

    for opt_norm, opt_text in option_map.items():
        if target_norm in opt_norm or opt_norm in target_norm:
            return opt_text
    return None


def _is_building_panel(panel: BeautifulSoup) -> bool:
    """Return True if an x_panel contains the Building Details section."""
    return bool(panel.find("h2", string=lambda s: s and "Building Details" in s))


def _find_apartment_column_indices(
    headers: list[str], require_counts: bool = False
) -> dict[str, int] | None:
    """Locate apartment table column indices case-insensitively."""
    indices: dict[str, int] = {}
    for idx, header in enumerate(headers):
        h = header.lower()
        if "apartment type" in h:
            indices["apt"] = idx
        elif "saleable area" in h:
            indices["area"] = idx
        elif h == "number of apartment":
            indices["total"] = idx
        elif h == "number of booked apartment":
            indices["booked"] = idx

    required = ("total", "booked") if require_counts else ("apt", "area")
    if require_counts and ("apt" not in indices or "area" not in indices):
        return None
    if not all(key in indices for key in required):
        return None
    return indices


def extract_building_names(fsoup: BeautifulSoup) -> list[str]:
    """Extract building names from Building Details main table rows."""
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


def extract_label_value_pairs(section: BeautifulSoup, prefix: str, data: dict[str, Any]) -> None:
    """Extract Bootstrap label/value column pairs from a RERA detail section."""
    for row in section.find_all("div", class_="row"):
        children = row.find_all("div", class_="col-md-3 col-sm-3")
        label = None
        for div in children:
            label_tag = div.find("label")
            text = div.get_text(strip=True)
            if label_tag:
                label = label_tag.get_text(strip=True).rstrip(":")
            elif label and text:
                data[f"{prefix}{label}"] = text
                label = None


def extract_bhk_wise_saleable_area_per_building(fsoup: BeautifulSoup) -> list[dict[str, list[str]]]:
    """Extract unique saleable areas grouped by apartment type for each building."""
    building_saleable_list = []
    for panel in fsoup.find_all("div", class_="x_panel"):
        if not _is_building_panel(panel):
            continue
        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            cols = rows[i].find_all("td")
            if len(cols) == 11:
                bhk_map: dict[str, list[str]] = defaultdict(list)
                if i + 1 < len(rows):
                    nested_table = rows[i + 1].find("table")
                    if nested_table:
                        headers = [th.get_text(strip=True).lower() for th in nested_table.find_all("th")]
                        idx_map = _find_apartment_column_indices(headers, require_counts=False)
                        if idx_map:
                            apt_idx, area_idx = idx_map["apt"], idx_map["area"]
                            for sub_row in nested_table.find_all("tr"):
                                sub_cols = sub_row.find_all("td")
                                if len(sub_cols) > max(apt_idx, area_idx):
                                    apt = sub_cols[apt_idx].get_text(strip=True).lower().replace(" ", "")
                                    area = sub_cols[area_idx].get_text(strip=True)
                                    if area.replace(".", "", 1).isdigit():
                                        bhk_map[apt].append(area)
                if bhk_map:
                    building_saleable_list.append(
                        {k: sorted(set(v), key=v.index) for k, v in bhk_map.items()}
                    )
                i += 2
            else:
                i += 1
    return building_saleable_list


def extract_saleable_wise_total_sold_per_building(
    fsoup: BeautifulSoup,
) -> list[dict[str, dict[str, list[int]]]]:
    """Extract [total, booked] apartment counts per BHK and saleable area."""
    result = []
    for panel in fsoup.find_all("div", class_="x_panel"):
        if not _is_building_panel(panel):
            continue
        main_table = panel.find("table", class_="table")
        if not main_table:
            continue

        rows = main_table.find_all("tr")
        i = 0
        while i < len(rows):
            cols = rows[i].find_all("td")
            if len(cols) == 11:
                saleable_map: dict[str, dict[str, list[int]]] = defaultdict(dict)
                if i + 1 < len(rows):
                    nested_table = rows[i + 1].find("table")
                    if nested_table:
                        headers = [th.get_text(strip=True).lower() for th in nested_table.find_all("th")]
                        idx_map = _find_apartment_column_indices(headers, require_counts=True)
                        if idx_map:
                            for apt_row in nested_table.find_all("tr"):
                                cells = apt_row.find_all("td")
                                if len(cells) > max(idx_map.values()):
                                    apt = cells[idx_map["apt"]].get_text(strip=True).lower().replace(" ", "")
                                    area = cells[idx_map["area"]].get_text(strip=True)
                                    total = cells[idx_map["total"]].get_text(strip=True)
                                    booked = cells[idx_map["booked"]].get_text(strip=True)
                                    if apt and area and total.isdigit() and booked.isdigit():
                                        if area not in saleable_map[apt]:
                                            saleable_map[apt][area] = [0, 0]
                                        saleable_map[apt][area][0] += int(total)
                                        saleable_map[apt][area][1] += int(booked)
                result.append(dict(saleable_map))
                i += 2
            else:
                i += 1
    return result


def extract_building_info_separate_columns(fsoup: BeautifulSoup) -> dict[str, list[Any]]:
    """Extract structural building attributes and aggregated BHK summaries."""
    names, floors, basements, plinths, podiums = [], [], [], [], []
    stilts, open_parkings, closed_parkings, bhk_summaries = [], [], [], []

    try:
        for panel in fsoup.find_all("div", class_="x_panel"):
            if not _is_building_panel(panel):
                continue
            main_table = panel.find("table", class_="table")
            if not main_table:
                continue

            rows = main_table.find_all("tr")
            for i, row in enumerate(rows):
                cols = row.find_all("td")
                if len(cols) != 11:
                    continue

                names.append(cols[2].get_text(strip=True))
                basements.append(cols[4].get_text(strip=True))
                plinths.append(cols[5].get_text(strip=True))
                podiums.append(cols[6].get_text(strip=True))
                floor_text = cols[7].get_text(strip=True)
                floors.append(int(floor_text) if floor_text.isdigit() else "NA")
                stilts.append(cols[8].get_text(strip=True))
                open_parkings.append(cols[9].get_text(strip=True))
                closed_parkings.append(cols[10].get_text(strip=True))

                bhk_summary: dict[str, dict[str, Any]] = {}
                if i + 1 < len(rows):
                    for nt in rows[i + 1].find_all("table"):
                        headers = [th.get_text(strip=True).lower() for th in nt.find_all("th")]
                        idx_map = _find_apartment_column_indices(headers, require_counts=True)
                        if not idx_map:
                            continue
                        for sub_row in nt.find_all("tr")[1:]:
                            sub_cols = sub_row.find_all("td")
                            if len(sub_cols) <= max(idx_map.values()):
                                continue
                            apt = sub_cols[idx_map["apt"]].get_text(strip=True)
                            area = sub_cols[idx_map["area"]].get_text(strip=True)
                            total = sub_cols[idx_map["total"]].get_text(strip=True)
                            sold = sub_cols[idx_map["booked"]].get_text(strip=True)
                            try:
                                area_float = float(re.sub(r"\.{2,}", ".", area.split("+")[0]))
                                total_int = int(total)
                                sold_int = int(sold)
                            except ValueError:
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
    except Exception as exc:
        logging.error("[ERROR] in extract_building_info: %s", exc)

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


def extract_building_wise_total_sold(fsoup: BeautifulSoup) -> list[list[Any]]:
    """Extract [building_name, total_units, total_sold] for each building."""
    sold_totals = []
    for panel in fsoup.find_all("div", class_="x_panel"):
        if not _is_building_panel(panel):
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
                            for row in nested_table.find_all("tr"):
                                cells = row.find_all("td")
                                if len(cells) > max(total_idx, sold_idx):
                                    try:
                                        total_units += int(cells[total_idx].get_text(strip=True))
                                        total_sold += int(cells[sold_idx].get_text(strip=True))
                                    except ValueError:
                                        continue
                        except ValueError:
                            pass
                sold_totals.append([name, total_units, total_sold])
                i += 2
            else:
                i += 1
    return sold_totals


def extract_plot_details(fsoup: BeautifulSoup) -> list[list[str]] | str:
    """Extract plot details table rows if present."""
    try:
        headers = [h.text.strip() for h in fsoup.find_all("h2")]
        if "Plot Details" not in headers:
            return "NA"
        all_tables = fsoup.find_all("table", class_="table table-bordered table-responsive table-striped")
        for table in all_tables:
            headers_row = table.find("tr")
            if headers_row and any("Plot" in th.text for th in headers_row.find_all("th")):
                return [[cell.text.strip() for cell in row.find_all("td")] for row in table.find_all("tr")[1:]]
        return "NA"
    except (AttributeError, IndexError) as exc:
        logging.error("Error parsing Plot Details: %s", exc)
        return "NA"


def extract_building_wise_full_data(fsoup: BeautifulSoup) -> list[dict[int, list[Any]]]:
    """Extract raw row dictionaries from each building's nested apartment table."""
    building_data = []
    for panel in fsoup.find_all("div", class_="x_panel"):
        if not _is_building_panel(panel):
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
                    full_dict: dict[int, list[Any]] = {}
                    for row in nested_table.find_all("tr")[1:]:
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
                            except ValueError:
                                continue
                    building_data.append(full_dict)
                i += 2
            else:
                i += 1
    return building_data


def extract_past_experience_table(fsoup: BeautifulSoup) -> list[dict[str, str]]:
    """Extract promoter past experience rows from #DivExp."""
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
                experience_list.append({headers[idx]: cols[idx].get_text(strip=True) for idx in range(len(headers))})
        return experience_list
    except Exception as exc:
        logging.error("Failed to extract past experience table: %s", exc)
        return []


def split_json_field_for_excel(
    row_dict: dict[str, Any], value: Any, column_prefix: str, sep: str = " "
) -> None:
    """Serialize a complex field as JSON and split into <=30k-character chunks."""
    serialized = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)
    chunks = [serialized[i : i + EXCEL_CELL_LIMIT] for i in range(0, len(serialized), EXCEL_CELL_LIMIT)] or [""]
    for idx, chunk in enumerate(chunks, start=1):
        row_dict[f"{column_prefix}{sep}{idx}"] = chunk


def consolidate_promoter_details(row_dict: dict[str, Any]) -> dict[str, Any]:
    """Bundle 'Promoter - *' fields into a single JSON string while keeping 'Promoter Name'."""
    promoter_keys = [
        k
        for k in list(row_dict.keys())
        if "promoter" in k.lower() and k not in ("Promoter Details", "Promoter Name")
    ]
    promoter_details: dict[str, Any] = {}
    existing = row_dict.get("Promoter Details")
    if isinstance(existing, dict):
        promoter_details.update(existing)
    elif isinstance(existing, str) and existing.strip():
        try:
            parsed = json.loads(existing)
            if isinstance(parsed, dict):
                promoter_details.update(parsed)
        except json.JSONDecodeError:
            pass

    for key in promoter_keys:
        val = row_dict.pop(key)
        if val is None or (isinstance(val, str) and not val.strip()):
            continue
        if isinstance(val, (dict, list)) and not val:
            continue
        promoter_details[key] = val

    row_dict.pop("Project - Project Name", None)
    row_dict["Promoter Details"] = json.dumps(promoter_details, ensure_ascii=False)
    return row_dict


def parse_rera_detail_soup(fsoup: BeautifulSoup, project_id: str | None = None) -> tuple[dict[str, Any], str]:
    """Parse a PrintPreview BeautifulSoup document into a flat record dict and status."""
    data: dict[str, Any] = {}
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

        data["Building Names List"] = extract_building_names(fsoup)
        data["BHK-wise Saleable Area"] = extract_bhk_wise_saleable_area_per_building(fsoup)
        data["Building_wise_total_sold"] = extract_building_wise_total_sold(fsoup)
        data["Plot_Details"] = extract_plot_details(fsoup)

        building_info = extract_building_info_separate_columns(fsoup)
        bhk_summary = building_info.pop("BHK Summary", [])
        data.update(building_info)

        split_json_field_for_excel(data, bhk_summary, "BHK Summary", sep=" ")
        split_json_field_for_excel(
            data, extract_saleable_wise_total_sold_per_building(fsoup), "Saleable-wise Total/Sold", sep=" "
        )
        split_json_field_for_excel(
            data, extract_building_wise_full_data(fsoup), "Building_Wise_Full_Details", sep="_"
        )
        split_json_field_for_excel(
            data, extract_past_experience_table(fsoup), "Past Experience Table", sep=" "
        )
        return data, "OK"
    except Exception as exc:
        pid_msg = f" for Project ID: {project_id}" if project_id else ""
        logging.error("Failed to process project%s due to: %s", pid_msg, exc)
        return {}, f"ERROR: {exc}"


def extract_certificate_dates(pdf_path: str) -> tuple[str, str, str, str]:
    """Extract commencing/ending dates, bottom-left date, and RERA ID from a PDF."""
    commencing_from = ""
    ending_with = ""
    bottom_left = ""
    rera_id = ""
    try:
        with open(pdf_path, "rb") as file:
            reader = pdf_reader_lib.PdfReader(file)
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
    except Exception as exc:
        logging.error("Error reading PDF %s: %s", pdf_path, exc)
        return "", "", "", ""


def download_pdf(
    pdf_url: str, out_path: str, driver: webdriver.Chrome | None = None, timeout: int = 30
) -> bool:
    """Download a PDF with browser cookies, explicit timeout, and retry."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    session = requests.Session()
    if driver is not None:
        try:
            for cookie in driver.get_cookies():
                session.cookies.set(cookie["name"], cookie["value"], domain=cookie.get("domain"))
            user_agent = driver.execute_script("return navigator.userAgent;")
            if user_agent:
                session.headers.update({"User-Agent": user_agent})
        except WebDriverException:
            pass

    for attempt in range(2):
        try:
            resp = session.get(pdf_url, verify=False, timeout=timeout)
            resp.raise_for_status()
            with open(out_path, "wb") as f:
                f.write(resp.content)
            return True
        except Exception as exc:
            if attempt == 1:
                logging.error("Error downloading PDF %s: %s", pdf_url, exc)
                print(f"  ❌ Error downloading PDF: {exc}")
            time.sleep(1)
    return False


def enforce_excel_cell_limits(row_dict: dict[str, Any]) -> dict[str, Any]:
    """Ensure every string/list cell fits Excel's 32,767-character limit safely."""
    safe_row: dict[str, Any] = {}
    for key, val in row_dict.items():
        cleaned = sanitize_excel_text(val)
        if isinstance(cleaned, str) and len(cleaned) > EXCEL_CELL_LIMIT:
            split_json_field_for_excel(safe_row, cleaned, key, sep="_part")
        else:
            safe_row[key] = cleaned
    return safe_row


def append_jsonl_record(jsonl_path: str, record: dict[str, Any]) -> None:
    """Append a single record safely to a JSONL file and flush immediately."""
    os.makedirs(os.path.dirname(os.path.abspath(jsonl_path)), exist_ok=True)
    with open(jsonl_path, "a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")
        f.flush()
        os.fsync(f.fileno())


def load_existing_keys_and_records(jsonl_path: str) -> tuple[list[dict[str, Any]], set[str]]:
    """Load already-scraped records and deduplication keys from JSONL for resume."""
    records: list[dict[str, Any]] = []
    seen_keys: set[str] = set()
    if not os.path.exists(jsonl_path):
        return records, seen_keys

    with open(jsonl_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except json.JSONDecodeError:
                continue
            records.append(rec)
            key = make_record_key(rec)
            if key:
                seen_keys.add(key)
    return records, seen_keys


def make_record_key(record: dict[str, Any]) -> str:
    """Build a deterministic deduplication key for a project record."""
    view_url = str(record.get("View_Details_URL") or "").strip()
    if view_url:
        return view_url
    return "|".join(
        [
            str(record.get("District") or "").strip(),
            str(record.get("Project Name") or "").strip(),
            str(record.get("Promoter Name") or "").strip(),
            str(record.get("Last_Modified_Date") or "").strip(),
        ]
    )


def export_records_to_excel_atomic(records: list[dict[str, Any]], excel_path: str) -> None:
    """Write all collected records to Excel atomically via a temporary file."""
    if not records:
        return
    parent_dir = os.path.dirname(os.path.abspath(excel_path))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)

    df = pd.DataFrame(records).fillna("")
    for col in df.columns:
        df[col] = df[col].apply(sanitize_excel_text)

    tmp_path = f"{excel_path}.tmp.xlsx"
    df.to_excel(tmp_path, index=False, engine="openpyxl")
    os.replace(tmp_path, excel_path)
    print(f"💾 Exported {len(df)} rows ({len(df.columns)} columns) -> {excel_path}")


def close_any_modal(driver: webdriver.Chrome) -> None:
    """Close any open certificate/document Bootstrap modal if visible."""
    try:
        close_btn = WebDriverWait(driver, 2).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, ".modal-footer button.btn.btn-default"))
        )
        close_btn.click()
        WebDriverWait(driver, 5).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, "#pdfDocShowModal"))
        )
    except Exception:
        try:
            driver.execute_script("$('.modal').modal('hide');")
            time.sleep(0.5)
        except WebDriverException:
            pass


def find_district_select(driver: webdriver.Chrome) -> Select:
    """Locate the District <select> dropdown after Advanced Search is expanded."""
    candidate_selectors = [
        "select#District",
        "select#ddlDistrict",
        "select[id*='District' i]",
        "select[name*='District' i]",
    ]
    for selector in candidate_selectors:
        elements = driver.find_elements(By.CSS_SELECTOR, selector)
        for el in elements:
            if el.is_displayed():
                return Select(el)

    known_markers = {"adilabad", "hyderabad", "karimnagar", "khammam", "sangareddy"}
    for el in driver.find_elements(By.TAG_NAME, "select"):
        if not el.is_displayed():
            continue
        sel = Select(el)
        opts_lower = {opt.text.strip().lower() for opt in sel.options}
        if len(opts_lower & known_markers) >= 2:
            return sel

    raise RuntimeError("Could not locate the District dropdown after expanding Advanced Search.")


def prepare_district_search_page(driver: webdriver.Chrome) -> Select:
    """Load the Telangana RERA search page and expand Advanced Search."""
    driver.get(SEARCH_URL)
    WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, "btnAdvance")))
    try:
        promoter_radio = driver.find_element(By.ID, "Promoter")
        if promoter_radio.is_displayed() and not promoter_radio.is_selected():
            promoter_radio.click()
    except NoSuchElementException:
        pass

    adv_btn = driver.find_element(By.ID, "btnAdvance")
    try:
        find_district_select(driver)
    except RuntimeError:
        adv_btn.click()
        WebDriverWait(driver, 10).until(lambda d: find_district_select(d))
    return find_district_select(driver)


def wait_for_manual_captcha_and_results(driver: webdriver.Chrome, district_name: str) -> str:
    """Pause so the user can enter CAPTCHA manually in Chrome and verify results loaded."""
    while True:
        print("\n" + "=" * 68)
        print(f"District selected: {district_name}")
        print("1. Check Chrome: enter the CAPTCHA and click 'Search'.")
        print("2. Wait until the results table (or 'No records found') appears.")
        user_cmd = input("Press [Enter] to start scraping this district (or type 'skip' to skip): ").strip()
        if user_cmd.lower() == "skip":
            return "skip"

        try:
            WebDriverWait(driver, 15).until(
                lambda d: d.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td")
                or "no records found" in d.find_element(By.TAG_NAME, "body").text.lower()
            )
        except TimeoutException:
            print("⚠️ Results table did not load yet. Please check CAPTCHA/Search in Chrome and try again.")
            continue

        has_rows = bool(driver.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td"))
        if not has_rows and "no records found" in driver.find_element(By.TAG_NAME, "body").text.lower():
            print(f"ℹ️ No records found for {district_name}.")
            return "empty"
        return "ready"


def get_footer_totals(driver: webdriver.Chrome) -> tuple[int | None, int | None]:
    """Parse 'Total Records: N' and 'Page: X of Y' from the page text if present."""
    body_text = driver.find_element(By.TAG_NAME, "body").text
    rec_match = re.search(r"Total Records\s*:\s*(\d+)", body_text, flags=re.IGNORECASE)
    page_match = re.search(r"Page\s*:\s*\d+\s*of\s*(\d+)", body_text, flags=re.IGNORECASE)
    total_records = int(rec_match.group(1)) if rec_match else None
    total_pages = int(page_match.group(1)) if page_match else None
    return total_records, total_pages


def get_result_rows(driver: webdriver.Chrome) -> list[Any]:
    """Return data rows from #projectTable tbody."""
    table = driver.find_element(By.ID, "projectTable")
    rows = table.find_elements(By.XPATH, ".//tbody/tr")
    return [r for r in rows if r.find_elements(By.TAG_NAME, "td")]


def get_page_signature(driver: webdriver.Chrome) -> tuple[str, ...]:
    """Return tuple of row texts for pagination change/loop detection."""
    return tuple(row.text for row in get_result_rows(driver))


def extract_cell_link(cell: Any) -> str:
    """Return first anchor href/onclick hint in a table cell if present."""
    anchors = cell.find_elements(By.TAG_NAME, "a")
    for anchor in anchors:
        href = (anchor.get_attribute("href") or "").strip()
        if href and href != "#" and not href.lower().startswith("javascript"):
            return href
        onclick = (anchor.get_attribute("onclick") or "").strip()
        if onclick:
            return onclick
    return ""


def process_project_row(
    driver: webdriver.Chrome,
    row_index: int,
    district_name: str,
    project_serial: int,
    cert_dir: str,
    seen_keys: set[str],
    skip_pdf: bool = False,
) -> tuple[dict[str, Any] | None, str]:
    """Scrape a single row's View Details tab and Certificate PDF."""
    try:
        close_any_modal(driver)
        rows = get_result_rows(driver)
        if row_index >= len(rows):
            return None, f"⚠️ Row {row_index + 1} vanished before processing"

        cells = rows[row_index].find_elements(By.TAG_NAME, "td")
        if len(cells) < 6:
            return None, f"❌ Row {row_index + 1} has only {len(cells)} cells"

        sr_no = cells[0].text.strip()
        project_name = cells[1].text.strip()
        promoter_name = cells[2].text.strip()
        last_modified = cells[4].text.strip()

        view_url = ""
        for link in cells[3].find_elements(By.TAG_NAME, "a"):
            href = (link.get_attribute("href") or "").strip()
            if "PrintPreview" in href or "view" in href.lower():
                view_url = href
                break

        record: dict[str, Any] = {
            "District": district_name,
            "Serial_Number": sr_no,
            "Project Name": project_name,
            "Promoter Name": promoter_name,
            "Last_Modified_Date": last_modified,
            "View_Details_URL": view_url,
            "Extension_Certificate": extract_cell_link(cells[6]) if len(cells) > 6 else "",
            "Spl_Extension_4M": extract_cell_link(cells[7]) if len(cells) > 7 else "",
            "Map_URL": extract_cell_link(cells[8]) if len(cells) > 8 else "",
            "Directions_URL": extract_cell_link(cells[9]) if len(cells) > 9 else "",
        }

        dedup_key = make_record_key(record)
        if dedup_key in seen_keys:
            return None, f"⏭️ Skipped already-scraped project: {project_name}"

        # Step 1: Open View Details in a new tab
        if view_url:
            main_window = driver.current_window_handle
            before_handles = set(driver.window_handles)
            new_handle = None
            try:
                driver.execute_script("window.open(arguments[0], '_blank');", view_url)
                WebDriverWait(driver, 10).until(lambda d: len(set(d.window_handles) - before_handles) > 0)
                new_handle = next(iter(set(driver.window_handles) - before_handles))
                driver.switch_to.window(new_handle)

                WebDriverWait(driver, 15).until(
                    lambda d: d.find_elements(By.ID, "DivPInfo")
                    or d.find_elements(By.ID, "DivProject")
                    or d.find_elements(By.TAG_NAME, "body")
                )
                fsoup = BeautifulSoup(driver.page_source, "html.parser")
                detail_dict, detail_status = parse_rera_detail_soup(
                    fsoup, project_id=f"{district_name}_{project_serial + 1}"
                )
                record["Detail_Extraction_Status"] = detail_status
                record.update(detail_dict)
            except Exception as exc:
                record["Detail_Extraction_Status"] = f"ERROR: {exc}"
                logging.error("Detail tab error for %s: %s", project_name, exc)
            finally:
                if new_handle and new_handle in driver.window_handles:
                    driver.switch_to.window(new_handle)
                    driver.close()
                if main_window in driver.window_handles:
                    driver.switch_to.window(main_window)
        else:
            record["Detail_Extraction_Status"] = "NO_VIEW_LINK"

        # Step 2: Download Certificate PDF from modal iframe
        if not skip_pdf:
            cert_btn = None
            for selector in ('a.btn-success, a[onclick*="showFile"]', "a"):
                try:
                    cert_btn = cells[5].find_element(By.CSS_SELECTOR, selector)
                    break
                except NoSuchElementException:
                    continue

            if cert_btn is not None:
                clicked = False
                for _ in range(3):
                    try:
                        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", cert_btn)
                        time.sleep(0.3)
                        cert_btn.click()
                        clicked = True
                        break
                    except Exception:
                        close_any_modal(driver)
                        time.sleep(0.5)

                if clicked:
                    try:
                        iframe_xpath = '//*[@id="divDocumentShowPopUp"]/iframe'
                        WebDriverWait(driver, 10).until(
                            lambda d: (
                                d.find_elements(By.XPATH, iframe_xpath)
                                and (d.find_element(By.XPATH, iframe_xpath).get_attribute("src") or "").strip()
                                not in ("", "about:blank")
                            )
                        )
                        iframe = driver.find_element(By.XPATH, iframe_xpath)
                        pdf_src = iframe.get_attribute("src").strip()
                        base_url = driver.current_url.split("/SearchList")[0]
                        pdf_url = pdf_src if pdf_src.startswith("http") else base_url + pdf_src

                        safe_dist = sanitize_filename(district_name)
                        pdf_file = os.path.join(cert_dir, safe_dist, f"cert_{project_serial + 1}.pdf")
                        if download_pdf(pdf_url, pdf_file, driver=driver):
                            cfrom, cend, bleft, rera_id = extract_certificate_dates(pdf_file)
                            record.update(
                                {
                                    "Certificate_File": pdf_file,
                                    "Commencing_From": cfrom,
                                    "Ending_With": cend,
                                    "Certificate_BottomLeft_Date": bleft,
                                    "RERA_ID": rera_id,
                                }
                            )
                    except TimeoutException:
                        logging.warning("Certificate modal timeout for %s (%s)", project_name, district_name)
                    finally:
                        close_any_modal(driver)

        record = consolidate_promoter_details(record)
        record = enforce_excel_cell_limits(record)
        return record, f"✅ [{district_name}] {project_name} ({record.get('Detail_Extraction_Status', '')})"

    except Exception as exc:
        close_any_modal(driver)
        return None, f"❌ Error on row {row_index + 1} ({district_name}): {exc}"


def click_next_page(driver: webdriver.Chrome, prev_signature: tuple[str, ...]) -> bool:
    """Click #btnNext if enabled and wait for table contents to change. Return True if advanced."""
    next_buttons = driver.find_elements(By.ID, "btnNext")
    if not next_buttons:
        return False

    next_btn = next_buttons[0]
    next_class = (next_btn.get_attribute("class") or "").lower().split()
    parent_class = (next_btn.find_element(By.XPATH, "..").get_attribute("class") or "").lower().split()
    if (
        not next_btn.is_enabled()
        or next_btn.get_attribute("aria-disabled") == "true"
        or "disabled" in next_class
        or "disabled" in parent_class
    ):
        return False

    for attempt in range(2):
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", next_btn)
            time.sleep(0.3)
            try:
                next_btn.click()
            except ElementClickInterceptedException:
                driver.execute_script("arguments[0].click();", next_btn)

            WebDriverWait(driver, 30, ignored_exceptions=(StaleElementReferenceException,)).until(
                lambda d: get_page_signature(d) != prev_signature
            )
            return True
        except TimeoutException:
            if attempt == 0:
                print("⚠️ Next page slow to load, retrying...")
                next_btn = driver.find_element(By.ID, "btnNext")
            else:
                print("⚠️ Next did not load new results after retry; stopping pagination for this district.")
                return False
    return False


def scrape_district(
    driver: webdriver.Chrome,
    district_name: str,
    records: list[dict[str, Any]],
    seen_keys: set[str],
    jsonl_path: str,
    excel_path: str,
    cert_dir: str,
    skip_pdf: bool = False,
) -> int:
    """Scrape all pages and projects for the currently loaded district results."""
    expected_records, expected_pages = get_footer_totals(driver)
    print(
        f"📊 {district_name}: Total Records={expected_records or '?'}, "
        f"Total Pages={expected_pages or '?'}"
    )

    page_count = 1
    district_scraped = 0
    seen_pages: set[tuple[str, ...]] = set()

    while True:
        try:
            WebDriverWait(driver, 15).until(
                lambda d: d.find_elements(By.CSS_SELECTOR, "#projectTable tbody tr td")
                or "no records found" in d.find_element(By.TAG_NAME, "body").text.lower()
            )
        except TimeoutException:
            print(f"⚠️ Timed out waiting for #projectTable on page {page_count} of {district_name}.")
            break

        rows = get_result_rows(driver)
        if not rows:
            print(f"ℹ️ No rows on page {page_count} of {district_name}.")
            break

        page_signature = tuple(row.text for row in rows)
        if page_signature in seen_pages:
            print(f"⚠️ Pagination repeated at page {page_count} in {district_name}; stopping district.")
            break
        seen_pages.add(page_signature)

        print(f"\n🔁 [{district_name}] Page {page_count}/{expected_pages or '?'} ({len(rows)} rows)")
        for idx in range(len(rows)):
            rec, status = process_project_row(
                driver=driver,
                row_index=idx,
                district_name=district_name,
                project_serial=len(records),
                cert_dir=cert_dir,
                seen_keys=seen_keys,
                skip_pdf=skip_pdf,
            )
            print(f"  {status}")
            if rec is not None:
                append_jsonl_record(jsonl_path, rec)
                records.append(rec)
                seen_keys.add(make_record_key(rec))
                district_scraped += 1

        export_records_to_excel_atomic(records, excel_path)

        if not click_next_page(driver, page_signature):
            break
        page_count += 1

    print(
        f"✅ Finished {district_name}: newly scraped={district_scraped}, "
        f"expected total={expected_records or '?'}"
    )
    return district_scraped


def resolve_target_districts(
    available_options: list[str],
    pc: str | None,
    districts_arg: str | None,
    from_district: str | None,
    to_district: str | None,
) -> list[str]:
    """Resolve CLI/config district selection against actual dropdown options."""
    valid_options = [opt for opt in available_options if opt and "select" not in opt.lower()]

    if districts_arg:
        if districts_arg.strip().upper() == "ALL":
            return valid_options
        requested = [d.strip() for d in districts_arg.split(",") if d.strip()]
    elif pc:
        requested = PC_DISTRICT_SPLITS[pc.lower()]
    elif from_district or to_district:
        start_idx = 0
        end_idx = len(valid_options) - 1
        if from_district:
            if from_district.isdigit():
                start_idx = max(0, int(from_district) - 1)
            else:
                matched = match_district_option(from_district, valid_options)
                if not matched:
                    raise ValueError(f"Could not match --from-district '{from_district}' in {valid_options}")
                start_idx = valid_options.index(matched)
        if to_district:
            if to_district.isdigit():
                end_idx = min(len(valid_options) - 1, int(to_district) - 1)
            else:
                matched = match_district_option(to_district, valid_options)
                if not matched:
                    raise ValueError(f"Could not match --to-district '{to_district}' in {valid_options}")
                end_idx = valid_options.index(matched)
        return valid_options[start_idx : end_idx + 1]
    else:
        return valid_options

    resolved: list[str] = []
    for req in requested:
        matched = match_district_option(req, valid_options)
        if matched:
            if matched not in resolved:
                resolved.append(matched)
        else:
            print(f"⚠️ Requested district '{req}' was not found in dropdown options: {valid_options}")
    return resolved


def parse_args() -> argparse.Namespace:
    """Parse CLI arguments for PC/district selection and output locations."""
    parser = argparse.ArgumentParser(
        description="District-wise Telangana RERA scraper (manual CAPTCHA entry in Chrome)."
    )
    parser.add_argument(
        "--pc",
        choices=sorted(PC_DISTRICT_SPLITS.keys()),
        help="Use a balanced 3-PC district preset (pc1, pc2, or pc3).",
    )
    parser.add_argument(
        "--districts",
        help="Comma-separated district names to scrape, or ALL.",
    )
    parser.add_argument(
        "--from-district",
        help="Start district name or 1-based dropdown index.",
    )
    parser.add_argument(
        "--to-district",
        help="End district name or 1-based dropdown index.",
    )
    parser.add_argument(
        "--output-dir",
        default="output",
        help="Directory for JSONL/Excel outputs (default: ./output).",
    )
    parser.add_argument(
        "--cert-dir",
        default="certificates",
        help="Directory for downloaded certificate PDFs (default: ./certificates).",
    )
    parser.add_argument(
        "--skip-pdf",
        action="store_true",
        help="Skip downloading and parsing certificate PDFs.",
    )
    return parser.parse_args()


def main() -> None:
    """Run the district-wise manual-CAPTCHA scraping workflow."""
    args = parse_args()
    tag = args.pc or "custom"
    setup_logging(os.path.join(args.output_dir, f"scrape_log_{tag}.txt"))

    jsonl_path = os.path.join(args.output_dir, f"Telangana_Rera_{tag}.jsonl")
    excel_path = os.path.join(args.output_dir, f"Telangana_Rera_{tag}.xlsx")
    records, seen_keys = load_existing_keys_and_records(jsonl_path)
    if records:
        print(f"♻️ Resuming with {len(records)} already-scraped records from {jsonl_path}")

    options = webdriver.ChromeOptions()
    driver = webdriver.Chrome(options=options)
    driver.maximize_window()

    start_time = time.time()
    try:
        district_select = prepare_district_search_page(driver)
        available_options = [opt.text.strip() for opt in district_select.options]
        target_districts = resolve_target_districts(
            available_options=available_options,
            pc=args.pc,
            districts_arg=args.districts,
            from_district=args.from_district,
            to_district=args.to_district,
        )
        if not target_districts:
            raise RuntimeError("No matching districts resolved to scrape.")

        print(f"📋 Assigned districts ({len(target_districts)}): {target_districts}")

        for idx, district_name in enumerate(target_districts, start=1):
            print(f"\n[{idx}/{len(target_districts)}] Preparing district: {district_name}")
            if idx > 1:
                district_select = prepare_district_search_page(driver)

            district_select.select_by_visible_text(district_name)
            state = wait_for_manual_captcha_and_results(driver, district_name)
            if state in ("skip", "empty"):
                continue

            scrape_district(
                driver=driver,
                district_name=district_name,
                records=records,
                seen_keys=seen_keys,
                jsonl_path=jsonl_path,
                excel_path=excel_path,
                cert_dir=args.cert_dir,
                skip_pdf=args.skip_pdf,
            )
    except (InvalidSessionIdException, WebDriverException) as exc:
        print(f"\n❌ Browser error: {exc}")
    except KeyboardInterrupt:
        print("\n⏹️ Interrupted by user; saving collected records before exit...")
    finally:
        export_records_to_excel_atomic(records, excel_path)
        elapsed = time.time() - start_time
        print(f"\n✅ Total records saved: {len(records)} in {elapsed:.1f}s -> {excel_path}")
        try:
            driver.quit()
        except Exception:
            pass


if __name__ == "__main__":
    main()
