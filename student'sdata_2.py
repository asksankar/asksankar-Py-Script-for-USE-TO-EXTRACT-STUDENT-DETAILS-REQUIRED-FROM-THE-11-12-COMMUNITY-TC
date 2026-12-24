import os
os.environ["OMP_THREAD_LIMIT"] = "1"  # Prevents Tesseract CPU thread contention during multiprocessing
import difflib
import multiprocessing
from concurrent.futures import ProcessPoolExecutor, as_completed
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import fitz  # PyMuPDF
from PIL import Image, ImageOps
import pytesseract
import docx
import pandas as pd

# Uncomment and adjust if Tesseract is not in your Windows PATH:
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

HEADERS = [
    "Subfolder Name", "Candidate Name", "Date of Birth", "Register Number",
    "12th Certificate No", "12th Date of Issue",
    "12th Subject 1", "12th Mark 1", "12th Subject 2", "12th Mark 2",
    "12th Subject 3", "12th Mark 3", "12th Subject 4", "12th Mark 4",
    "12th Subject 5", "12th Mark 5", "12th Subject 6", "12th Mark 6",
    "12th All Subject Marks", "12th Total Marks",
    "11th Certificate No", "School Name", "Aadhaar Number",
    "TC Certificate No", "TC Issue Date", "Date of Relieving", "Community"
]

SUBJECT_LIST = [
    "TAMIL", "ENGLISH", "PHYSICS", "CHEMISTRY", "BOTANY", "ZOOLOGY",
    "MATHEMATICS", "BIOLOGY", "COMPUTER SCIENCE", "COMPUTER APPLICATIONS",
    "ECONOMICS", "COMMERCE", "ACCOUNTANCY", "BUSINESS MATHEMATICS",
    "HISTORY", "GEOGRAPHY", "POLITICAL SCIENCE", "STATISTICS",
    "BIO-CHEMISTRY", "MICROBIOLOGY", "NURSING", "HOME SCIENCE",
    "FRENCH", "HINDI", "SANSKRIT", "URDU", "ARABIC", "TELUGU", "MALAYALAM", "KANNADA"
]


def match_subject_in_line(line):
    """Detects a valid 12th subject in an OCR line, even with minor OCR spelling noise."""
    cleaned = re.sub(r"[^A-Z\s\-]", " ", line.upper()).strip()
    if len(cleaned) < 4:
        return None

    # 1. Exact word match
    for subj in SUBJECT_LIST:
        if re.search(rf"\b{re.escape(subj)}\b", cleaned):
            return subj

    # 2. Fuzzy match for single/two-word OCR typos (e.g., 'CHEMSITRY' -> 'CHEMISTRY')
    words = cleaned.split()
    candidates = words + [" ".join(words[i:i+2]) for i in range(len(words) - 1)]
    for cand in candidates:
        if len(cand) < 5:
            continue
        close = difflib.get_close_matches(cand, SUBJECT_LIST, n=1, cutoff=0.82)
        if close:
            return close[0]

    return None

SUPPORTED_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".docx", ".doc"}


def ocr_image_with_top_right_boost(img):
    """Runs full-page OCR plus zoomed top-right OCR to reliably capture HSF/HSS/TC serial numbers."""
    gray = ImageOps.grayscale(img)
    full_text = pytesseract.image_to_string(gray, lang="eng")

    # Crop top-right corner where Certificate Sl. No (HSF / HSS) & TC No appear
    w, h = gray.size
    top_right = gray.crop((int(w * 0.45), 0, w, int(h * 0.22)))
    top_right = top_right.resize((top_right.width * 2, top_right.height * 2), Image.Resampling.LANCZOS)
    top_right_text = pytesseract.image_to_string(top_right, lang="eng", config="--psm 6")

    return f"TOP_RIGHT_HEADER: {top_right_text}\n{full_text}"


def extract_text_from_file(filepath):
    """Extracts text from PDF, Image, DOCX, or DOC files."""
    ext = os.path.splitext(filepath)[1].lower()
    text = ""

    try:
        # 1. PDF Files (Native text + OCR fallback with top-right zoom)
        if ext == ".pdf":
            doc = fitz.open(filepath)
            for page in doc:
                page_text = page.get_text("text")
                if len(page_text.strip()) > 40:
                    text += "\n" + page_text
                else:
                    pix = page.get_pixmap(dpi=250)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    text += "\n" + ocr_image_with_top_right_boost(img)

        # 2. Image Files
        elif ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}:
            img = Image.open(filepath)
            text = ocr_image_with_top_right_boost(img)

        # 3. Modern Word Documents (.docx)
        elif ext == ".docx":
            doc = docx.Document(filepath)
            paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
            table_texts = []
            for table in doc.tables:
                for row in table.rows:
                    row_vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                    if row_vals:
                        table_texts.append(" | ".join(row_vals))
            text = "\n".join(paragraphs + table_texts)

        # 4. Legacy Word Documents (.doc via Windows Word COM)
        elif ext == ".doc":
            try:
                import win32com.client
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False
                doc = word.Documents.Open(os.path.abspath(filepath))
                text = doc.Content.Text
                doc.Close(False)
                word.Quit()
            except Exception:
                pass

    except Exception as e:
        print(f"Error reading {filepath}: {e}")

    return text


def classify_document(text):
    """Identifies the Tamil Nadu student document type."""
    t = text.upper()
    if "SECOND YEAR MARK CERTIFICATE" in t or "இரண்டாமாண்டு மதிப்பெண் சான்றிதழ்" in t:
        return "12TH"
    if "FIRST YEAR MARK CERTIFICATE" in t or "முதலாமாண்டு மதிப்பெண் சான்றிதழ்" in t:
        return "11TH"
    if "SECONDARY SCHOOL LEAVING CERTIFICATE" in t or "X STANDARD" in t:
        return "10TH"
    if "COMMUNITY CERTIFICATE" in t or "வகுப்புச் சான்றிதழ்" in t:
        return "COMMUNITY"
    if (
        "TRANSFER CERTIFICATE" in t
        or "மாற்றுச் சான்றிதழ்" in t
        or "PUPIL ACTUALLY LEFT THE SCHOOL" in t
        or "DATE OF APPLICATION FOR TRANSFER" in t
    ):
        return "TC"
    if "UNIQUE IDENTIFICATION AUTHORITY" in t or (
        "GOVERNMENT OF INDIA" in t and re.search(r"\b\d{4}\s?\d{4}\s?\d{4}\b", t)
    ):
        return "AADHAAR"
    if "MERIT CARD" in t or "TNPPCA" in t:
        return "MERIT"
    return "OTHER"


def extract_marksheet_serial(text, default_prefixes=("HSS", "HSF")):
    """Extracts certificate serial number with HSS/HSF prefix if present."""
    # Check for explicit prefix + digits (e.g., HSF 36099850, HSS 37333846, HSF36099850)
    m = re.search(r"\b(HS[FS])\s*[:\-]?\s*(\d{7,8})\b", text, re.I)
    if m:
        return f"{m.group(1).upper()} {m.group(2)}"

    # Check top-right zoomed header for standalone 7-8 digit serial number
    top_m = re.search(r"TOP_RIGHT_HEADER:.*?\b(\d{7,8})\b", text, re.S)
    if top_m:
        return top_m.group(1)

    # Check near CERTIFICATE SL. NO.
    sl_m = re.search(r"(?:CERTIFICATE\s*SL\.?\s*NO|SL\.?\s*NO)\.?\s*[:\-]?\s*(?:HS[FS]\s*)?(\d{7,8})\b", text, re.I)
    if sl_m:
        return sl_m.group(1)

    # Fallback: common TN DGE 8-digit series (35xxxxxx, 36xxxxxx, 37xxxxxx, 38xxxxxx)
    num_m = re.search(r"\b(3[4-9]\d{6})\b", text)
    if num_m:
        return num_m.group(1)

    return ""


def parse_12th(text, row):
    serial = extract_marksheet_serial(text, default_prefixes=("HSS", "HSF"))
    if serial:
        row["12th Certificate No"] = serial

    name_match = re.search(r"NAME OF THE CANDIDATE\s*\n+.*?\n*([A-Z][A-Z\s\.]{2,40})", text)
    if name_match:
        cand = name_match.group(1).strip()
        if "SESSION" not in cand and "DATE" not in cand:
            row["Candidate Name"] = cand

    dob_match = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", text)
    if dob_match and not row["Date of Birth"]:
        row["Date of Birth"] = dob_match.group(1)

    reg_match = re.search(r"PERMANENT REGISTER NUMBER.*?\b(\d{10})\b", text, re.S | re.I)
    if not reg_match:
        reg_match = re.search(r"\b(2[3-7]\d{8})\b", text)
    if reg_match:
        row["Register Number"] = reg_match.group(1)

    tmr_date = re.search(r"T\.?M\.?R\.?\s*CODE.*?\b(\d{2}\.\d{2}\.\d{4})\b", text, re.S | re.I)
    if tmr_date:
        row["12th Date of Issue"] = tmr_date.group(1)

    school_match = re.search(
        r"NAME OF THE SCHOOL\s*\n+([A-Z0-9\s\.,\-]+(?:SCHOOL|ACADEMY|VIDYALAYA)[A-Z0-9\s\.,\-]*)",
        text
    )
    if school_match:
        row["School Name"] = " ".join(school_match.group(1).split())

    tot_match = re.search(r"TOTAL\s*MARKS\s*[:\-]?\s*(\d{3,4})", text, re.I)
    if tot_match:
        row["12th Total Marks"] = tot_match.group(1)

    # --- STEP 1: Extract all Subject Names in order ---
    lines = text.splitlines()
    detected_subjects = []
    inline_marks = {}

    for i, line in enumerate(lines):
        subj = match_subject_in_line(line)
        if subj and subj not in detected_subjects:
            detected_subjects.append(subj)

            # Check if the mark appears on the same line or next line (before 7-digit Roll No or 'P')
            window = " ".join(lines[i:i+2])
            # Match 3-digit mark (e.g., 078 or 100) right before a 7-digit Roll No or standalone 'P'
            m_roll = re.search(r"\b(0\d{2}|100)\s+\d{7}\b", window)
            if m_roll:
                inline_marks[subj] = m_roll.group(1)
            else:
                # Look for all 3-digit numbers <= 100 on the same line (excluding '100' header)
                same_line_nums = [
                    n for n in re.findall(r"\b(\d{3})\b", line)
                    if int(n) <= 100 and n != "100"
                ]
                if same_line_nums:
                    inline_marks[subj] = same_line_nums[-1]

    # --- STEP 2: Column-wise fallback if Tesseract read subjects and marks as separate vertical columns ---
    # On TN 12th mark sheets, each subject row has: [Total 3-digit Mark] [7-digit Roll No] [Month/Year] [P]
    column_marks = re.findall(r"\b(0\d{2}|100)\s+\d{7}\b", text)

    # Secondary fallback: 3-digit marks on lines containing 'PASS' or standalone 'P'
    if len(column_marks) < len(detected_subjects):
        pass_line_marks = []
        for line in lines:
            if re.search(r"\bP\b", line):
                nums = [n for n in re.findall(r"\b(0\d{2}|100)\b", line) if int(n) <= 100]
                if nums:
                    pass_line_marks.append(nums[-1])
        if len(pass_line_marks) >= len(detected_subjects):
            column_marks = pass_line_marks

    # --- STEP 3: Pair Subjects + Marks into the 6 columns ---
    all_marks_summary = []
    for idx, subj in enumerate(detected_subjects[:6], start=1):
        mark = inline_marks.get(subj, "")
        if not mark and idx - 1 < len(column_marks):
            mark = column_marks[idx - 1]

        row[f"12th Subject {idx}"] = subj
        row[f"12th Mark {idx}"] = mark
        all_marks_summary.append(f"{subj}: {mark}" if mark else subj)

    if all_marks_summary:
        row["12th All Subject Marks"] = ", ".join(all_marks_summary)

    # Calculate Total Marks automatically if OCR missed the bottom total box
    if not row["12th Total Marks"] and len(detected_subjects) >= 6:
        numeric_marks = [int(row[f"12th Mark {k}"]) for k in range(1, 7) if row[f"12th Mark {k}"].isdigit()]
        if len(numeric_marks) == 6:
            row["12th Total Marks"] = f"{sum(numeric_marks):04d}"


def parse_11th(text, row):
    serial = extract_marksheet_serial(text, default_prefixes=("HSF", "HSS"))
    if serial:
        row["11th Certificate No"] = serial

    if not row["School Name"]:
        school_match = re.search(
            r"NAME OF THE SCHOOL\s*\n+([A-Z0-9\s\.,\-]+(?:SCHOOL|ACADEMY|VIDYALAYA)[A-Z0-9\s\.,\-]*)",
            text
        )
        if school_match:
            row["School Name"] = " ".join(school_match.group(1).split())


def parse_aadhaar(text, row):
    aadhaar_match = re.search(r"\b(\d{4}\s\d{4}\s\d{4})\b", text)
    if aadhaar_match:
        row["Aadhaar Number"] = aadhaar_match.group(1)


def parse_community(text, row):
    comm_match = re.search(r"\b(MBC|BCM|SCA|BC|SC|ST|OC)\b", text)
    if comm_match:
        row["Community"] = comm_match.group(1)
    else:
        full_map = {
            "MOST BACKWARD CLASS": "MBC",
            "BACKWARD CLASS MUSLIM": "BCM",
            "BACKWARD CLASS": "BC",
            "SCHEDULED CASTE ARUNTHATHIYAR": "SCA",
            "SCHEDULED CASTE": "SC",
            "SCHEDULED TRIBE": "ST"
        }
        t_up = text.upper()
        for k, v in full_map.items():
            if k in t_up:
                row["Community"] = v
                break


def parse_tc(text, row):
    """Extracts TC Certificate Number, Date of Relieving (Last Attended), and TC Issue / Applied Date."""
    # 1. TC Certificate Number (handles EMIS TC numbers, Sl. No, T.C. No, Certificate No)
    tc_patterns = [
        r"(?:T\.?\s*C\.?\s*(?:NO|NUMBER)|TRANSFER\s*CERTIFICATE\s*(?:NO|NUMBER))\s*[:\-\.]?\s*([A-Z0-9\/\-]{3,25})",
        r"(?:SL\.?\s*NO|SERIAL\s*NO|CERTIFICATE\s*NO)\s*[:\-\.]?\s*([A-Z0-9\/\-]{3,25})",
        r"TOP_RIGHT_HEADER:.*?(?:NO\.?\s*[:\-]?\s*)([A-Z0-9\/\-]{4,22})"
    ]
    for pat in tc_patterns:
        m = re.search(pat, text, re.I | re.S)
        if m:
            val = m.group(1).strip().strip(".:-")
            # Avoid matching generic words or dates
            if any(ch.isdigit() for ch in val) and not re.match(r"^\d{2}[\-\./]\d{2}[\-\./]\d{4}$", val):
                row["TC Certificate No"] = val
                break

    # Extract all dates (supports DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, DD/MM/YY)
    all_dates = re.findall(r"\b(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})\b", text)

    # 2. Date of Relieving / Date pupil last attended school
    rel_patterns = [
        r"(?:ACTUALLY\s*LEFT\s*THE\s*SCHOOL|LEFT\s*THE\s*SCHOOL|DATE\s*OF\s*RELIEVING|LAST\s*ATTENDED|RELIEVED\s*ON)[^\d]{0,60}(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})",
        r"(?:11\.|12\.|13\.)[^\n]*(?:LEFT|RELIEV|ATTEND)[^\d]{0,60}(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})"
    ]
    for pat in rel_patterns:
        m = re.search(pat, text, re.I | re.S)
        if m:
            row["Date of Relieving"] = m.group(1)
            break

    # 3. TC Issue Date / Date of Application for TC / Headmaster Seal Date
    iss_patterns = [
        r"(?:DATE\s*OF\s*TRANSFER\s*CERTIFICATE|DATE\s*OF\s*ISSUE|ISSUED\s*ON|DATE\s*OF\s*APPLICATION\s*FOR\s*TRANSFER)[^\d]{0,60}(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})",
        r"(?:14\.|15\.|16\.)[^\n]*(?:TRANSFER\s*CERTIFICATE|APPLICATION|ISSUE)[^\d]{0,60}(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})",
        r"(?:HEADMASTER|PRINCIPAL|SEAL|SIGNATURE)[^\d]{0,60}(\d{1,2}[\-\./]\d{1,2}[\-\./]\d{2,4})"
    ]
    for pat in iss_patterns:
        m = re.search(pat, text, re.I | re.S)
        if m:
            row["TC Issue Date"] = m.group(1)
            break

    # Fallbacks using chronological dates on the TC (excluding DOB if already known)
    dob = row.get("Date of Birth", "")
    non_dob_dates = [d for d in all_dates if d != dob]
    if non_dob_dates:
        if not row["Date of Relieving"]:
            row["Date of Relieving"] = non_dob_dates[0]
        if not row["TC Issue Date"]:
            row["TC Issue Date"] = non_dob_dates[-1]

    # Fallback School Name from TC if still empty
    if not row["School Name"]:
        school_match = re.search(
            r"NAME\s*OF\s*THE\s*SCHOOL[^\n]*\n+([A-Z0-9\s\.,\-]+(?:SCHOOL|ACADEMY|VIDYALAYA)[A-Z0-9\s\.,\-]*)",
            text,
            re.I
        )
        if school_match:
            row["School Name"] = " ".join(school_match.group(1).split())


def parse_fallback(text, row):
    if not row["Candidate Name"]:
        m = re.search(r"(?:Name of the Applicant|NAME OF THE CANDIDATE)\s*[:\-]?\s*([A-Z][A-Z\s\.]{2,35})", text)
        if m:
            row["Candidate Name"] = m.group(1).strip()
    if not row["Date of Birth"]:
        d = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", text)
        if d:
            row["Date of Birth"] = d.group(1)


def process_single_student_folder(args):
    """Worker function executed in parallel across all CPU cores."""
    item_id, sub_path = args
    sub_name = os.path.basename(sub_path)
    row = {h: "" for h in HEADERS}
    row["Subfolder Name"] = sub_name
    logs = [f"Scanning subfolder: {sub_name}"]

    for root_dir, _, files in os.walk(sub_path):
        for fname in sorted(files):
            ext = os.path.splitext(fname)[1].lower()
            if ext not in SUPPORTED_EXTS:
                continue

            fpath = os.path.join(root_dir, fname)
            text = extract_text_from_file(fpath)
            if not text.strip():
                continue

            doc_type = classify_document(text)
            logs.append(f"   -> {fname} detected as [{doc_type}]")

            if doc_type == "12TH":
                parse_12th(text, row)
            elif doc_type == "11TH":
                parse_11th(text, row)
            elif doc_type == "AADHAAR":
                parse_aadhaar(text, row)
            elif doc_type == "COMMUNITY":
                parse_community(text, row)
            elif doc_type == "TC":
                parse_tc(text, row)
            else:
                parse_fallback(text, row)

    if not row["Candidate Name"]:
        row["Candidate Name"] = sub_name

    return item_id, row, logs


class BatchFolderExtractorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Batch Student Folder Extractor (PDF / Image / Word -> Excel)")
        self.root.geometry("780x570")
        self.root.minsize(720, 500)

        self.master_folder = tk.StringVar()
        self.select_all_var = tk.BooleanVar(value=True)
        self.subfolders_map = {}  # item_id -> {"path": str, "checked": bool}

        # --- Top Frame: Folder Upload ---
        top_frame = tk.LabelFrame(
            root,
            text=" 1. Upload Master Folder (Containing Student Subfolders) ",
            font=("Segoe UI", 10, "bold"),
            padx=12,
            pady=10
        )
        top_frame.pack(fill="x", padx=15, pady=(12, 8))

        tk.Entry(
            top_frame,
            textvariable=self.master_folder,
            font=("Segoe UI", 10),
            state="readonly"
        ).pack(side="left", fill="x", expand=True, padx=(0, 10))

        tk.Button(
            top_frame,
            text="Browse Folder...",
            command=self.select_master_folder,
            bg="#2b579a",
            fg="white",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=4
        ).pack(side="right")

        # --- Middle Frame: Detected Subfolders Table with Checkboxes ---
        mid_frame = tk.LabelFrame(
            root,
            text=" 2. Select Student Subfolders to Extract (Click Row to Toggle) ",
            font=("Segoe UI", 10, "bold"),
            padx=12,
            pady=8
        )
        mid_frame.pack(fill="both", expand=True, padx=15, pady=5)

        # Select All Bar
        ctrl_bar = tk.Frame(mid_frame)
        ctrl_bar.pack(fill="x", pady=(0, 6))

        self.select_all_cb = tk.Checkbutton(
            ctrl_bar,
            text="Select All Subfolders",
            variable=self.select_all_var,
            command=self.toggle_select_all,
            font=("Segoe UI", 9, "bold"),
            state="disabled"
        )
        self.select_all_cb.pack(side="left")

        self.selected_count_lbl = tk.Label(
            ctrl_bar,
            text="0 of 0 selected",
            font=("Segoe UI", 9),
            fg="#2b579a"
        )
        self.selected_count_lbl.pack(side="right")

        # Treeview Table
        tree_container = tk.Frame(mid_frame)
        tree_container.pack(fill="both", expand=True)

        cols = ("select", "subfolder", "files_count", "status")
        self.tree = ttk.Treeview(tree_container, columns=cols, show="headings", height=8)
        self.tree.heading("select", text="Select")
        self.tree.heading("subfolder", text="Student Subfolder Name")
        self.tree.heading("files_count", text="Supported Files (PDF/Img/Doc)")
        self.tree.heading("status", text="Processing Status")

        self.tree.column("select", width=65, anchor="center")
        self.tree.column("subfolder", width=310)
        self.tree.column("files_count", width=180, anchor="center")
        self.tree.column("status", width=165, anchor="center")

        scrollbar = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Click any row (or press Space) to toggle checkbox
        self.tree.bind("<ButtonRelease-1>", self.on_tree_click)
        self.tree.bind("<space>", self.on_tree_space)

        # --- Action & Progress Frame ---
        action_frame = tk.Frame(root, padx=15, pady=8)
        action_frame.pack(fill="x")

        self.extract_btn = tk.Button(
            action_frame,
            text="3. Extract Selected & Export to Excel",
            command=self.start_extraction,
            bg="#107c41",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            padx=18,
            pady=6,
            state="disabled"
        )
        self.extract_btn.pack(side="left")

        self.status_lbl = tk.Label(
            action_frame,
            text="Select a master folder to begin.",
            font=("Segoe UI", 9),
            fg="#444"
        )
        self.status_lbl.pack(side="left", padx=15)

        self.progress = ttk.Progressbar(root, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", padx=15, pady=(0, 8))

        # --- Log Console ---
        self.log_text = tk.Text(root, height=6, font=("Consolas", 9), bg="#f7f7f7", state="disabled")
        self.log_text.pack(fill="x", padx=15, pady=(0, 12))

    def log(self, msg):
        self.log_text.config(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def count_supported_files(self, folder_path):
        count = 0
        for _, _, files in os.walk(folder_path):
            for f in files:
                if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS:
                    count += 1
        return count

    def _refresh_selection_ui(self):
        total = len(self.subfolders_map)
        checked_count = sum(1 for info in self.subfolders_map.values() if info["checked"])
        self.selected_count_lbl.config(text=f"{checked_count} of {total} selected")

        if total > 0:
            self.select_all_var.set(checked_count == total)
            self.extract_btn.config(state="normal" if checked_count > 0 else "disabled")
        else:
            self.select_all_var.set(False)
            self.extract_btn.config(state="disabled")

    def toggle_select_all(self):
        state = self.select_all_var.get()
        mark = "☑" if state else "☐"
        for item_id, info in self.subfolders_map.items():
            info["checked"] = state
            self.tree.set(item_id, "select", mark)
        self._refresh_selection_ui()

    def _toggle_item(self, item_id):
        if item_id not in self.subfolders_map:
            return
        new_state = not self.subfolders_map[item_id]["checked"]
        self.subfolders_map[item_id]["checked"] = new_state
        self.tree.set(item_id, "select", "☑" if new_state else "☐")
        self._refresh_selection_ui()

    def on_tree_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region == "cell":
            item_id = self.tree.identify_row(event.y)
            if item_id:
                self._toggle_item(item_id)

    def on_tree_space(self, event):
        for item_id in self.tree.selection():
            self._toggle_item(item_id)

    def select_master_folder(self):
        folder = filedialog.askdirectory(title="Select Master Folder Containing Student Subfolders")
        if not folder:
            return

        self.master_folder.set(folder)
        self.tree.delete(*self.tree.get_children())
        self.subfolders_map.clear()

        subdirs = sorted([
            os.path.join(folder, d) for d in os.listdir(folder)
            if os.path.isdir(os.path.join(folder, d))
        ])

        if not subdirs:
            subdirs = [folder]

        for sub in subdirs:
            fcount = self.count_supported_files(sub)
            if fcount > 0:
                item_id = self.tree.insert(
                    "",
                    "end",
                    values=("☑", os.path.basename(sub), f"{fcount} file(s)", "Pending")
                )
                self.subfolders_map[item_id] = {"path": sub, "checked": True}

        if self.subfolders_map:
            self.select_all_cb.config(state="normal")
            self.select_all_var.set(True)
            self._refresh_selection_ui()
            self.status_lbl.config(text=f"Ready: {len(self.subfolders_map)} student folder(s) loaded.")
            self.log(f"Loaded {len(self.subfolders_map)} subfolder(s) from: {folder}")
        else:
            self.select_all_cb.config(state="disabled")
            self._refresh_selection_ui()
            self.status_lbl.config(text="No supported PDF/Image/Doc files found.")
            messagebox.showwarning("No Files Found", "No PDF, Image, or Word files were found inside the subfolders.")

    def start_extraction(self):
        selected_items = [
            (item_id, info["path"])
            for item_id, info in self.subfolders_map.items()
            if info["checked"]
        ]
        if not selected_items:
            messagebox.showwarning("No Selection", "Please check at least one student subfolder to extract.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save Extracted Excel File",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="Student_Extracted_Records.xlsx"
        )
        if not save_path:
            return

        self.extract_btn.config(state="disabled")
        self.select_all_cb.config(state="disabled")
        self.progress["value"] = 0
        self.progress["maximum"] = len(selected_items)

        threading.Thread(target=self.run_batch, args=(selected_items, save_path), daemon=True).start()

    def run_batch(self, selected_items, save_path):
        total = len(selected_items)
        max_workers = os.cpu_count() or 4
        self.log(f"Starting parallel extraction for {total} selected folder(s) using {max_workers} CPU cores...")

        for item_id, _ in selected_items:
            self.tree.set(item_id, "status", "Queued...")

        results_map = {}
        completed = 0

        with ProcessPoolExecutor(max_workers=max_workers) as executor:
            futures = {
                executor.submit(process_single_student_folder, item): item[0]
                for item in selected_items
            }

            for future in as_completed(futures):
                item_id, row, logs = future.result()
                results_map[item_id] = row
                completed += 1
                self.root.after(0, self._update_progress_ui, item_id, completed, total, logs)

        all_rows = [results_map[item_id] for item_id, _ in selected_items]
        df = pd.DataFrame(all_rows, columns=HEADERS)
        df.to_excel(save_path, index=False)

        self.root.after(0, self._finish_batch_ui, len(all_rows), save_path)

    def _update_progress_ui(self, item_id, completed, total, logs):
        self.tree.set(item_id, "status", "Done")
        self.progress["value"] = completed
        self.status_lbl.config(text=f"Completed {completed}/{total} selected folder(s)...")
        for line in logs:
            self.log(line)

    def _finish_batch_ui(self, count, save_path):
        self.status_lbl.config(text="Extraction Complete!")
        self.log(f"\nExported {count} student row(s) successfully to:\n{save_path}")
        self.select_all_cb.config(state="normal")
        self._refresh_selection_ui()
        messagebox.showinfo("Export Complete", f"Successfully extracted {count} student record(s) to:\n{save_path}")


if __name__ == "__main__":
    multiprocessing.freeze_support()
    root = tk.Tk()
    app = BatchFolderExtractorGUI(root)
    root.mainloop()


