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
    ("24UCC010", "11/04/2006"),
    ("24UCC011", "06/09/2006"),
    ("24UCC012", "14/01/2007"),
    ("24UCC014", "20/07/2007"),
    ("24UCC015", "16/09/2006"),
    ("24UCC016", "08/01/2007"),
    ("24UCC017", "23/10/2006"),
    ("24UCC018", "17/07/2006"),
    ("24UCC019", "21/02/2005"),
    ("24UCC020", "03/01/2007"),
    ("24UCC021", "02/07/2007"),
    ("24UCC022", "05/08/2007"),
    ("24UCC023", "11/08/2006"),
    ("24UCC024", "05/10/2007"),
    ("24UCC025", "23/11/2006"),
    ("24UCC026", "18/04/2007"),
    ("24UCC027", "22/02/2007"),
    ("24UCC028", "30/08/2006"),
    ("24UCC029", "02/03/2007"),
    ("24UCC030", "21/06/2007"),
    ("24UCC031", "24/05/2007"),
    ("24UCC032", "14/01/2007"),
    ("24UCC033", "27/09/2006"),
    ("24UCC034", "05/11/2007"),
    ("24UCC035", "23/11/2006"),
    ("24UCC036", "14/01/2007"),
    ("24UCC037", "05/07/2007"),
    ("24UCC038", "06/05/2006"),
    ("24UCC039", "06/05/2006"),
    ("24UCC040", "06/12/2006"),
    ("24UCC041", "04/01/2007"),
    ("24UCC042", "08/08/2005"),
    ("24UCC043", "22/10/2006"),
    ("24UCC044", "18/10/2006"),
    ("24UCC045", "03/09/2007"),
    ("24UCC046", "16/12/2006"),
    ("24UCC047", "23/10/2006"),
    ("24UCC048", "09/09/2006"),
    ("24UCC049", "12/05/2006"),
    ("24UCC050", "20/05/2007"),
    ("24UCC051", "21/05/2005"),
    ("24UCC052", "10/08/2006"),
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


def process_batch(batch_title: str, file_prefix: str, student_list: list) -> list:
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
        process_batch("Batch 1 (24UCC Series)", "Batch_1_24UCC", BATCH_1_STUDENTS)

    if args.batch in ["2", "all"]:
        process_batch("Batch 2 (25UCC Series)", "Batch_2_25UCC", BATCH_2_STUDENTS)

    print("\n[✔] Execution complete. Formatted outputs updated in workspace!")


if __name__ == "__main__":
    main()
