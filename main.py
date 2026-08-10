"""
SMVEC Exam Results Fetcher & Exporter

Fetches end-semester exam results from Sri Manakula Vinayagar Engineering College (SMVEC)
portal, parses student details and subject breakdown, and generates formatted text, markdown,
and CSV exports separated by student batch.
"""

import argparse
import csv
import json
import os
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TARGET_URL = "https://exam.smvec.ac.in/exam_result_ug_pg_apr2026_regular/"

# --- Student Batches ---

BATCH_1_STUDENTS = [
    ("24UCC001", "06/06/2007"),
    ("24UCC002", "23/09/2006"),
    ("24UCC004", "22/06/2007"),
    ("24UCC005", "15/08/2006"),
    ("24UCC006", "30/09/2006"),
    ("24UCC007", "22/02/2007"),
    ("24UCC008", "14/03/2007"),
    ("24UCC009", "25/07/2007"),
    ("24UCC010", "04/11/2006"),
    ("24UCC011", "09/06/2006"),
    ("24UCC012", "14/01/2007"),
    ("24UCC014", "20/07/2007"),
    ("24UCC015", "16/09/2006"),
    ("24UCC016", "01/08/2007"),
    ("24UCC017", "23/10/2006"),
    ("24UCC018", "17/07/2006"),
    ("24UCC019", "21/02/2005"),
    ("24UCC020", "01/03/2007"),
    ("24UCC021", "07/02/2007"),
    ("24UCC022", "08/05/2007"),
    ("24UCC023", "08/11/2006"),
    ("24UCC024", "10/05/2007"),
    ("24UCC025", "23/11/2006"),
    ("24UCC026", "18/04/2007"),
    ("24UCC027", "22/02/2007"),
    ("24UCC028", "30/08/2006"),
    ("24UCC029", "03/02/2007"),
    ("24UCC030", "21/06/2007"),
    ("24UCC031", "24/05/2007"),
    ("24UCC032", "14/01/2007"),
    ("24UCC033", "27/09/2006"),
    ("24UCC034", "11/05/2007"),
    ("24UCC035", "23/11/2006"),
    ("24UCC036", "14/01/2007"),
    ("24UCC037", "07/05/2007"),
    ("24UCC038", "05/06/2006"),
    ("24UCC039", "05/06/2006"),
    ("24UCC040", "12/06/2006"),
    ("24UCC041", "01/04/2007"),
    ("24UCC042", "08/08/2005"),
    ("24UCC043", "22/10/2006"),
    ("24UCC044", "18/10/2006"),
    ("24UCC045", "09/03/2007"),
    ("24UCC046", "16/12/2006"),
    ("24UCC047", "23/10/2006"),
    ("24UCC048", "09/09/2006"),
    ("24UCC049", "05/12/2006"),
    ("24UCC050", "20/05/2007"),
    ("24UCC051", "21/05/2005"),
    ("24UCC052", "08/10/2006"),
    ("24UCC053", "18/04/2007"),
    ("24UCC054", "26/12/2006"),
    ("24UCC056", "28/06/2007"),
    ("24UCC057", "22/11/2006"),
    ("24UCC058", "29/09/2006"),
]

BATCH_2_STUDENTS = [
    ("25UCC001", "18/04/2008"),
    ("25UCC002", "02/07/2008"),
    ("25UCC003", "22/12/2007"),
    ("25UCC004", "08/05/2008"),
    ("25UCC005", "19/03/2008"),
    ("25UCC006", "27/10/2007"),
    ("25UCC007", "10/01/2008"),
    ("25UCC008", "22/01/2008"),
    ("25UCC009", "29/02/2008"),
    ("25UCC010", "19/05/2008"),
    ("25UCC011", "24/07/2008"),
    ("25UCC012", "08/01/2008"),
    ("25UCC013", "22/04/2008"),
    ("25UCC014", "24/12/2007"),
    ("25UCC015", "22/01/2008"),
    ("25UCC016", "20/04/2008"),
    ("25UCC017", "13/12/2007"),
    ("25UCC018", "18/07/2008"),
    ("25UCC019", "02/12/2007"),
    ("25UCC020", "26/11/2007"),
    ("25UCC021", "15/12/2007"),
    ("25UCC022", "06/08/2007"),
    ("25UCC023", "02/12/2007"),
    ("25UCC024", "19/08/2008"),
    ("25UCC025", "30/12/2007"),
    ("25UCC026", "05/11/2007"),
    ("25UCC027", "26/01/2008"),
    ("25UCC028", "21/08/2007"),
    ("25UCC029", "23/04/2008"),
    ("25UCC030", "20/05/2008"),
    ("25UCC031", "16/10/2007"),
    ("25UCC032", "30/06/2007"),
    ("25UCC033", "01/01/2008"),
    ("25UCC034", "29/03/2008"),
    ("25UCC035", "18/08/2007"),
    ("25UCC036", "20/08/2007"),
    ("25UCC037", "12/10/2007"),
    ("25UCC038", "03/04/2007"),
    ("25UCC039", "20/01/2008"),
    ("25UCC040", "10/08/2007"),
    ("25UCC041", "06/09/2007"),
    ("25UCC042", "24/06/2008"),
    ("25UCC043", "15/04/2008"),
    ("25UCC044", "17/08/2007"),
    ("25UCC045", "01/01/2008"),
    ("25UCC046", "26/10/2007"),
    ("25UCC047", "24/09/2007"),
    ("25UCC048", "21/08/2007"),
    ("25UCC049", "02/05/2008"),
    ("25UCC050", "24/09/2007"),
    ("25UCC051", "28/06/2008"),
    ("25UCC052", "04/07/2008"),
    ("25UCC053", "11/03/2008"),
    ("25UCC054", "07/06/2007"),
    ("25UCC055", "21/07/2008"),
    ("25UCC056", "14/03/2008"),
    ("25UCC057", "15/05/2007"),
    ("25UCC058", "03/01/2008"),
    ("25UCC059", "10/12/2007"),
    ("25UCC060", "07/01/2008"),
    ("24UCC003", "19/07/2006"),
]

BATCH_1_SUBJECTS = [
    ("U23CCB401", "U23CCB401-OS"),
    ("U23CCC492", "U23CCC492-CYBER SEC"),
    ("U23CCE401", "U23CCE401-MCN"),
    ("U23CCM404", "U23CCM404-RTI"),
    ("U23CCP403", "U23CCP403-CCN LAB"),
    ("U23CCS402", "U23CCS402-HARDWARE"),
    ("U23CCT406", "U23CCT406-CCN"),
    ("U23CSPC03", "U23CSPC03-DBMS LAB"),
    ("U23CSTC04", "U23CSTC04-DBMS"),
    ("U23ENPC02", "U23ENPC02-GP II"),
    ("U23ITPC02", "U23ITPC02-JAVA LAB"),
    ("U23ITTC02", "U23ITTC02-JAVA"),
    ("U23MATC05", "U23MATC05-DISCRETE MATH"),
]

BATCH_2_SUBJECTS = [
    ("U23ADPC01", "U23ADPC01-PYTHON LAB"),
    ("U23ADTC01", "U23ADTC01-PYTHON"),
    ("U23BSTC01", "U23BSTC01-PSE"),
    ("U23CCM202", "U23CCM202-SPORTS YOGA"),
    ("U23CCP201", "U23CCP201-DE LAB"),
    ("U23CCT201", "U23CCT201-DE"),
    ("U23CSPC02", "U23CSPC02-DS LAB"),
    ("U23CSTC03", "U23CSTC03-DS"),
    ("U23ENBC02", "U23ENBC02-ENG II"),
    ("U23ESPC02", "U23ESPC02-IDEA LAB"),
    ("U23MATC02", "U23MATC02-MATHS II"),
]


def fetch_student(reg_no: str, dob: str) -> dict:
    """Submits a POST request to fetch single student result details."""
    payload = {
        "txtRollNo": reg_no,
        "txtDoB": dob,
        "txtcatcha": "abc",
        "ExamsResultUGPGAPR2026Regular": "Get Result",
    }
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Content-Type": "application/x-www-form-urlencoded",
    }

    for attempt in range(3):
        try:
            resp = requests.post(TARGET_URL, data=payload, headers=headers, timeout=15)
            if resp.status_code == 200:
                soup = BeautifulSoup(resp.text, "html.parser")

                name = "N/A"
                sgpa = "N/A"

                for b in soup.find_all("b"):
                    text = b.get_text(strip=True)
                    if "Name of the Candidate:" in text and b.next_sibling:
                        name = str(b.next_sibling).strip()
                    elif "SGPA:" in text and b.next_sibling:
                        sgpa = str(b.next_sibling).strip()

                table = soup.find("table")
                subjects = []
                failed_subjects = []
                total_subjects = 0
                pass_count = 0

                if table:
                    rows = table.find_all("tr")
                    for row in rows[1:]:
                        cols = [c.get_text(strip=True) for c in row.find_all(["td", "th"])]
                        if len(cols) >= 6:
                            sem, code, s_name, point, grade, result = cols[:6]
                            total_subjects += 1
                            if result.upper() == "PASS":
                                pass_count += 1
                            else:
                                failed_subjects.append(f"{code} ({s_name})")

                            subjects.append({
                                "sem": sem,
                                "code": code,
                                "name": s_name,
                                "point": point,
                                "grade": grade,
                                "result": result,
                            })

                if total_subjects > 0:
                    status = "PASS" if len(failed_subjects) == 0 else "FAIL"
                else:
                    status = "NO_DATA"

                return {
                    "reg_no": reg_no,
                    "dob": dob,
                    "name": name,
                    "sgpa": sgpa,
                    "status": status,
                    "total_subjects": total_subjects,
                    "passed_subjects": pass_count,
                    "failed_count": len(failed_subjects),
                    "failed_subjects": failed_subjects,
                    "subjects": subjects,
                }
        except Exception:
            time.sleep(1)

    return {
        "reg_no": reg_no,
        "dob": dob,
        "name": "ERROR",
        "sgpa": "ERROR",
        "status": "ERROR",
        "total_subjects": 0,
        "passed_subjects": 0,
        "failed_count": 0,
        "failed_subjects": [],
        "subjects": [],
    }


def add_excel_summary_block(ws, num_students, num_subjects, result_col_letter):
    """Adds subject-wise & overall summary analysis formulas and signature block."""
    start_row = 13
    end_row = start_row + num_students - 1

    merged_to_remove = [m for m in list(ws.merged_cells.ranges) if m.min_row >= end_row + 1]
    for m in merged_to_remove:
        try:
            ws.unmerge_cells(range_string=str(m))
        except Exception:
            pass

    font_bold = Font(name="Calibri", size=10, bold=True)
    font_norm = Font(name="Calibri", size=10, bold=False)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    thin_border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    r_hdr = end_row + 4
    r_strength = r_hdr + 1
    r_appeared = r_hdr + 2
    r_pass = r_hdr + 3
    r_absent = r_hdr + 4
    r_fail = r_hdr + 5
    r_pass_pct = r_hdr + 6
    r_overall_pass = r_hdr + 7
    r_overall_fail = r_hdr + 8
    r_overall_pass_pct = r_hdr + 9
    r_sig_title = r_hdr + 13
    r_sig_name = r_hdr + 14

    for sub_idx in range(num_subjects):
        col = 5 + sub_idx
        hdr_val = ws.cell(10, col).value
        cell = ws.cell(r_hdr, col, hdr_val)
        cell.font = font_bold
        cell.alignment = align_center
        cell.border = thin_border

    labels = [
        (r_strength, "TOTAL STRENGTH"),
        (r_appeared, "TOTAL APPEARED"),
        (r_pass, "TOTAL PASS"),
        (r_absent, "TOTAL ABSENT"),
        (r_fail, "TOTAL FAIL"),
        (r_pass_pct, "PASS %"),
        (r_overall_pass, "OVERALL TOTAL PASS"),
        (r_overall_fail, "OVERALL TOTAL FAIL"),
        (r_overall_pass_pct, "PASS %"),
    ]

    for r_num, lbl in labels:
        cell = ws.cell(r_num, 4, lbl)
        cell.font = font_bold
        cell.alignment = align_left
        cell.border = thin_border

    for sub_idx in range(num_subjects):
        col = 5 + sub_idx
        col_let = get_column_letter(col)

        ws.cell(r_strength, col, num_students).font = font_norm
        ws.cell(r_strength, col).alignment = align_center
        ws.cell(r_strength, col).border = thin_border

        ws.cell(r_appeared, col, f'=COUNTIFS({col_let}13:{col_let}{end_row},"<>")').font = font_norm
        ws.cell(r_appeared, col).alignment = align_center
        ws.cell(r_appeared, col).border = thin_border

        ws.cell(
            r_pass,
            col,
            f'=COUNTIFS({col_let}13:{col_let}{end_row},"<>") - COUNTIF({col_let}13:{col_let}{end_row},"F") -'
            f' COUNTIF({col_let}13:{col_let}{end_row},"FA")',
        ).font = font_norm
        ws.cell(r_pass, col).alignment = align_center
        ws.cell(r_pass, col).border = thin_border

        ws.cell(
            r_absent,
            col,
            f'=COUNTIF({col_let}13:{col_let}{end_row},"FA") + COUNTIF({col_let}13:{col_let}{end_row},"AB")',
        ).font = font_norm
        ws.cell(r_absent, col).alignment = align_center
        ws.cell(r_absent, col).border = thin_border

        ws.cell(r_fail, col, f'=COUNTIF({col_let}13:{col_let}{end_row},"F")').font = font_norm
        ws.cell(r_fail, col).alignment = align_center
        ws.cell(r_fail, col).border = thin_border

        c_pct = ws.cell(r_pass_pct, col, f"=IFERROR({col_let}{r_pass}/{col_let}{r_appeared},0)")
        c_pct.font = font_bold
        c_pct.alignment = align_center
        c_pct.number_format = "0.00%"
        c_pct.border = thin_border

    f_let = "F"

    ws.cell(r_overall_pass, 6, f'=COUNTIF({result_col_letter}13:{result_col_letter}{end_row},"PASS")').font = font_bold
    ws.cell(r_overall_pass, 6).alignment = align_center
    ws.cell(r_overall_pass, 6).border = thin_border

    ws.cell(r_overall_fail, 6, f'=COUNTIF({result_col_letter}13:{result_col_letter}{end_row},"FAIL")').font = font_bold
    ws.cell(r_overall_fail, 6).alignment = align_center
    ws.cell(r_overall_fail, 6).border = thin_border

    c_ov_pct = ws.cell(
        r_overall_pass_pct,
        6,
        f"=IFERROR({f_let}{r_overall_pass}/({f_let}{r_overall_pass}+{f_let}{r_overall_fail}),0)",
    )
    c_ov_pct.font = font_bold
    c_ov_pct.alignment = align_center
    c_ov_pct.number_format = "0.00%"
    c_ov_pct.border = thin_border

    ws.cell(r_sig_title, 6, "Class Advisor").font = font_bold
    ws.cell(r_sig_title, 6).alignment = align_left
    ws.cell(r_sig_name, 6, "Mrs.T.Sivaranjani").font = font_norm
    ws.cell(r_sig_name, 6).alignment = align_left

    hod_col = 14 if num_subjects >= 11 else 12
    ws.cell(r_sig_title, hod_col, "HOD/CCE").font = font_bold
    ws.cell(r_sig_title, hod_col).alignment = align_left
    ws.cell(r_sig_name, hod_col, "DR.R.SARAVANAN").font = font_norm
    ws.cell(r_sig_name, hod_col).alignment = align_left


def export_excel(filename: str, sheet_title: str, year_title: str, batch_title: str, results: list, subject_mapping: list):
    """Exports batch results into a formatted Excel workbook matching template styling."""
    try:
        wb = openpyxl.load_workbook("Template.xlsx")
    except Exception:
        wb = openpyxl.Workbook()

    if sheet_title in wb.sheetnames:
        del wb[sheet_title]

    ws = wb.create_sheet(title=sheet_title)
    wb.active = wb.sheetnames.index(sheet_title)
    ws.views.sheetView[0].showGridLines = True

    # Remove extra sheets
    for s in list(wb.sheetnames):
        if s != sheet_title:
            del wb[s]

    font_title = Font(name="Calibri", size=14, bold=True)
    font_subtitle = Font(name="Calibri", size=12, bold=True)
    font_header = Font(name="Calibri", size=10, bold=True)
    font_data = Font(name="Calibri", size=10)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")

    thin_border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    ws.cell(6, 1, "DEPARTMENT OF COMPUTER AND COMMUNICATION ENGINEERING").font = font_title
    ws.cell(7, 1, year_title).font = font_subtitle
    ws.cell(8, 1, batch_title).font = font_subtitle

    headers = (
        ["Sl.No", "Enroll Number", "Reg No", "Name of the Student"]
        + [m[1] for m in subject_mapping]
        + ["HONOURS", "", "TOTAL ARREAR", "SGPA", "RESULT"]
    )

    for col_idx, text in enumerate(headers, 1):
        cell = ws.cell(10, col_idx, text)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = thin_border

    for col_idx in range(5, 5 + len(subject_mapping) + 1):
        cell = ws.cell(11, col_idx, "GRADE")
        cell.font = font_header
        cell.alignment = align_center
        cell.border = thin_border

    start_row = 13
    num_students = len(results)

    for idx, r in enumerate(results, 1):
        curr_row = start_row + idx - 1

        ws.cell(curr_row, 1, idx).alignment = align_center
        ws.cell(curr_row, 2, "").alignment = align_center
        ws.cell(curr_row, 3, r["reg_no"]).alignment = align_center
        ws.cell(curr_row, 4, r["name"]).alignment = align_left

        for c in range(1, 5):
            ws.cell(curr_row, c).font = font_data
            ws.cell(curr_row, c).border = thin_border

        sub_grade_map = {sub["code"]: sub["grade"] for sub in r["subjects"]}
        last_sub_col = 5 + len(subject_mapping) - 1

        for sub_idx, (code, short_hdr) in enumerate(subject_mapping, 5):
            grade = sub_grade_map.get(code, "-")
            cell = ws.cell(curr_row, sub_idx, grade)
            cell.alignment = align_center
            cell.font = font_data
            cell.border = thin_border

        hon_cell = ws.cell(curr_row, last_sub_col + 1, "")
        hon_cell.border = thin_border

        last_sub_letter = get_column_letter(last_sub_col)
        arrear_col = last_sub_col + 3
        sgpa_col = arrear_col + 1
        result_col = sgpa_col + 1

        arrear_cell = ws.cell(
            curr_row,
            arrear_col,
            f'=COUNTIF(E{curr_row}:{last_sub_letter}{curr_row},"F") +'
            f' COUNTIF(E{curr_row}:{last_sub_letter}{curr_row},"FA")',
        )
        arrear_cell.alignment = align_center
        arrear_cell.font = font_data
        arrear_cell.border = thin_border

        sgpa_val = float(r["sgpa"]) if r["sgpa"] not in ["N/A", "ERROR"] else "-"
        sgpa_cell = ws.cell(curr_row, sgpa_col, sgpa_val)
        sgpa_cell.alignment = align_center
        sgpa_cell.font = font_data
        sgpa_cell.border = thin_border

        arrear_col_letter = get_column_letter(arrear_col)
        res_cell = ws.cell(curr_row, result_col, f'=IF({arrear_col_letter}{curr_row}=0,"PASS","FAIL")')
        res_cell.alignment = align_center
        res_cell.font = font_data
        res_cell.border = thin_border

    result_col_letter = get_column_letter(5 + len(subject_mapping) + 3)
    add_excel_summary_block(ws, num_students, len(subject_mapping), result_col_letter)

    wb.save(filename)
    print(f"  -> Saved Excel workbook: {filename}")


def process_batch(batch_title: str, file_prefix: str, student_list: list, year_title: str, batch_year_str: str, subject_mapping: list) -> list:
    """Fetches and exports results for a given batch of students."""
    print(f"\n[+] Processing {batch_title} ({len(student_list)} students)...")
    results = []

    with ThreadPoolExecutor(max_workers=5) as executor:
        futures = {executor.submit(fetch_student, reg, dob): reg for reg, dob in student_list}
        for future in as_completed(futures):
            res = future.result()
            results.append(res)
            print(f"  -> {res['reg_no']}: {res['name']} | SGPA: {res['sgpa']} | Status: {res['status']}")

    results.sort(key=lambda x: x["reg_no"])

    # Export Text
    txt_lines = [
        "=" * 90,
        f"{batch_title.upper()} RESULTS".center(90),
        "=" * 90,
        "\n",
    ]
    for r in results:
        txt_lines.append("=" * 90)
        txt_lines.append(
            f"Register Number: {r['reg_no']} | Name: {r['name']} | DOB: {r['dob']} | SGPA: {r['sgpa']} | Status: {r['status']}"
        )
        txt_lines.append("=" * 90)
        if r["subjects"]:
            txt_lines.append("Sem\tSubject Code\tSubject Name\tPoint\tGrade Point\tResult")
            for sub in r["subjects"]:
                txt_lines.append(
                    f"{sub['sem']}\t{sub['code']}\t{sub['name']}\t{sub['point']}\t{sub['grade']}\t{sub['result']}"
                )
        else:
            txt_lines.append("No Result Found on Portal for this Register Number / DOB combination.")
        txt_lines.append("\n")

    with open(f"{file_prefix}_detailed_results.txt", "w", encoding="utf-8") as f:
        f.write("\n".join(txt_lines))

    # Export Markdown
    md_lines = [f"# {batch_title} - Detailed Subject Breakdown\n"]
    for r in results:
        md_lines.append(f"### {r['reg_no']} - {r['name']}")
        md_lines.append(f"**Date of Birth:** `{r['dob']}` | **SGPA:** `{r['sgpa']}` | **Status:** `{r['status']}`\n")
        if r["subjects"]:
            md_lines.append("| Sem | Subject Code | Subject Name | Point | Grade Point | Result |")
            md_lines.append("|:---:|:---|:---|:---:|:---:|:---:|")
            for sub in r["subjects"]:
                md_lines.append(
                    f"| {sub['sem']} | {sub['code']} | {sub['name']} | {sub['point']} | {sub['grade']} | {sub['result']} |"
                )
        else:
            md_lines.append("_No Result Found on Portal_")
        md_lines.append("\n---\n")

    with open(f"{file_prefix}_detailed_results.md", "w", encoding="utf-8") as f:
        f.write("\n".join(md_lines))

    # Export CSV Summary
    with open(f"{file_prefix}_summary.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "Register Number",
            "Date of Birth",
            "Student Name",
            "SGPA",
            "Overall Status",
            "Total Subjects",
            "Passed",
            "Failed Count",
            "Failed Subjects",
        ])
        for r in results:
            writer.writerow([
                r["reg_no"],
                r["dob"],
                r["name"],
                r["sgpa"],
                r["status"],
                r["total_subjects"],
                r["passed_subjects"],
                r["failed_count"],
                "; ".join(r["failed_subjects"]),
            ])

    # Export Excel Workbook
    excel_filename = "2nd year.xlsx" if "1" in file_prefix else "1st year.xlsx"
    sheet_title = "2nd year" if "1" in file_prefix else "1st year"
    export_excel(excel_filename, sheet_title, year_title, batch_year_str, results, subject_mapping)

    return results


def main():
    parser = argparse.ArgumentParser(description="Fetch and export SMVEC exam results.")
    parser.add_argument(
        "--batch",
        choices=["1", "2", "all"],
        default="all",
        help="Specify which batch to process (1, 2, or all). Default is all.",
    )
    args = parser.parse_args()

    if args.batch in ["1", "all"]:
        process_batch(
            "Batch 1 (24UCC Series)",
            "Batch_1_24UCC",
            BATCH_1_STUDENTS,
            "CCE II YEAR IV SEM RESULT ANALYSIS",
            "BATCH : 2024 - 2028",
            BATCH_1_SUBJECTS,
        )

    if args.batch in ["2", "all"]:
        process_batch(
            "Batch 2 (25UCC Series)",
            "Batch_2_25UCC",
            BATCH_2_STUDENTS,
            "CCE I YEAR II SEM RESULT ANALYSIS",
            "BATCH : 2025 - 2029",
            BATCH_2_SUBJECTS,
        )

    print("\n[✔] Execution complete. Formatted outputs updated in workspace!")


if __name__ == "__main__":
    main()
