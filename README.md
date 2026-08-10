# SMVEC Exam Results Fetcher & Exporter

Automated tool to query end-semester examination results from the **Sri Manakula Vinayagar Engineering College (SMVEC)** exam portal, extract student performance metrics (SGPA, subject grades, pass/fail status), and export organized reports by batch.

---

## 📌 Features

- **Concurrent Batch Fetching:** Uses `ThreadPoolExecutor` for fast, parallel retrieval.
- **Retry Mechanism:** Automatically retries transient network or server timeouts up to 3 times per student.
- **Detailed Subject Breakdown:** Extracts semester number, subject code, subject title, credit point, grade point, and pass/fail result.
- **Multi-Format Export:** Generates tab-delimited text (`.txt`), formatted markdown (`.md`), and summary CSV (`.csv`) files for each student batch.

---

## 🛠️ Prerequisites

- Python 3.8 or higher
- `requests`
- `beautifulsoup4`

### Installation

Install the required Python packages using `pip`:

```bash
pip install requests beautifulsoup4
```

---

## 🚀 How to Run

Run `main.py` with the `--batch` flag to specify which batch of students to process.

### Option 1: Run for Batch 1 (24UCC Series)
```bash
python3 main.py --batch 1
```

### Option 2: Run for Batch 2 (25UCC Series & 24UCC003)
```bash
python3 main.py --batch 2
```

### Option 3: Run for All Batches
```bash
python3 main.py --batch all
```

---

## 📁 Output Files

Running the script generates the following files in the project root:

| File | Description |
|---|---|
| `Batch_1_24UCC_detailed_results.txt` | Tab-delimited text file with header info & subject grade breakdown for Batch 1. |
| `Batch_1_24UCC_detailed_results.md` | Formatted Markdown report for Batch 1. |
| `Batch_1_24UCC_summary.csv` | Summary table (Register No, Name, DOB, SGPA, Status, Failed Subjects count & list) for Batch 1. |
| `Batch_2_25UCC_detailed_results.txt` | Tab-delimited text file for Batch 2. |
| `Batch_2_25UCC_detailed_results.md` | Formatted Markdown report for Batch 2. |
| `Batch_2_25UCC_summary.csv` | Summary CSV for Batch 2. |

---

## 📄 File Structure

```
blissful-hubble/
├── main.py                             # Primary execution script
├── README.md                           # Project documentation
├── Batch_1_24UCC_detailed_results.txt  # Batch 1 Tab-delimited output
├── Batch_1_24UCC_detailed_results.md   # Batch 1 Markdown output
├── Batch_1_24UCC_summary.csv           # Batch 1 CSV summary
├── Batch_2_25UCC_detailed_results.txt  # Batch 2 Tab-delimited output
├── Batch_2_25UCC_detailed_results.md   # Batch 2 Markdown output
└── Batch_2_25UCC_summary.csv           # Batch 2 CSV summary
```

---

## 📝 Configuration & Adding New Students

To update or add new student roll numbers and dates of birth, edit `BATCH_1_STUDENTS` or `BATCH_2_STUDENTS` in `main.py`:

```python
BATCH_1_STUDENTS = [
    ("24UCC001", "06/06/2007"),
    ("24UCC002", "23/09/2006"),
    # Add tuples of ("REGISTER_NO", "DD/MM/YYYY")
]
```
