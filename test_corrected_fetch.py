from main import fetch_student

CORRECTED_MISSING_STUDENTS = [
    ("24UCC010", "04/11/2006"),
    ("24UCC011", "09/06/2006"),
    ("24UCC016", "01/08/2007"),
    ("24UCC020", "01/03/2007"),
    ("24UCC021", "07/02/2007"),
    ("24UCC022", "08/05/2007"),
    ("24UCC023", "08/11/2006"),
    ("24UCC024", "10/05/2007"),
    ("24UCC029", "03/02/2007"),
    ("24UCC034", "11/05/2007"),
    ("24UCC037", "07/05/2007"),
    ("24UCC038", "05/06/2006"),
    ("24UCC039", "05/06/2006"),
    ("24UCC040", "12/06/2006"),
    ("24UCC041", "01/04/2007"),
    ("24UCC045", "09/03/2007"),
    ("24UCC049", "05/12/2006"),
    ("24UCC052", "08/10/2006"),
]

print("Testing fetching corrected missing 2nd Year students...")
for reg, dob in CORRECTED_MISSING_STUDENTS:
    res = fetch_student(reg, dob)
    print(f"[{res['reg_no']}] Name: {res['name']} | SGPA: {res['sgpa']} | Status: {res['status']} | Subjects: {len(res['subjects'])}")
