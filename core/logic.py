import io
import re
import zipfile
from datetime import datetime, date, timedelta
import pandas as pd
import requests

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    import docx
except ImportError:
    docx = None

try:
    from PIL import Image, ImageSequence
except ImportError:
    Image = None
    ImageSequence = None

try:
    import pytesseract
except ImportError:
    pytesseract = None


def parse_outcome_date_and_variance(raw_text: str, planned_end_date_str: str):
    """Parses completion dates from HOD outcome remarks and classifies SLA timeliness."""
    text = (raw_text or "").strip()
    if not text:
        return None

    months_map = {
        "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
        "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
        "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
        "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
    }

    extracted_dt = None
    iso_match = re.search(r"\b(202\d)-(\d{1,2})-(\d{1,2})\b", text)
    dmy_match = re.search(r"\b(\d{1,2})[/-](\d{1,2})[/-](202\d|\d{2})\b", text)
    word_match = re.search(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]+)\s+(202\d)\b", text, re.IGNORECASE)

    try:
        if iso_match:
            extracted_dt = date(int(iso_match.group(1)), int(iso_match.group(2)), int(iso_match.group(3)))
        elif dmy_match:
            yr = int(dmy_match.group(3))
            yr = 2000 + yr if yr < 100 else yr
            extracted_dt = date(yr, int(dmy_match.group(2)), int(dmy_match.group(1)))
        elif word_match:
            mon_num = months_map.get(word_match.group(2).lower())
            if mon_num:
                extracted_dt = date(int(word_match.group(3)), mon_num, int(word_match.group(1)))
    except ValueError:
        extracted_dt = None

    if not extracted_dt:
        return None

    try:
        planned_dt = date.fromisoformat((planned_end_date_str or "").strip())
        diff_days = (extracted_dt - planned_dt).days
        if diff_days < 0:
            timeliness = "In Advance"
            var_label = f"{abs(diff_days)} day(s) early"
        elif diff_days == 0:
            timeliness = "On Time"
            var_label = "Exact target date"
        else:
            timeliness = "Delayed"
            var_label = f"{diff_days} day(s) late"
    except Exception:
        timeliness = "On Time"
        var_label = "Verified"

    return {
        "formattedDate": extracted_dt.strftime("%d %b %Y"),
        "isoDate": extracted_dt.isoformat(),
        "timeliness": timeliness,
        "varianceLabel": var_label,
    }


def extract_from_bytes_and_name(name: str, raw_bytes: bytes) -> str:
    """Universal extractor supporting PDF, DOCX, XLSX/XLS, CSV, TXT, Images (OCR), and ZIP."""
    lower_name = (name or "").lower()

    if lower_name.endswith(".pdf") and PdfReader is not None:
        try:
            reader = PdfReader(io.BytesIO(raw_bytes))
            return "\n\n".join(
                f"=== PAGE {idx + 1} ===\n{page.extract_text() or ''}"
                for idx, page in enumerate(reader.pages)
            )
        except Exception:
            return f"PDF File: {name}"

    if lower_name.endswith(".docx") and docx is not None:
        try:
            doc_obj = docx.Document(io.BytesIO(raw_bytes))
            parts = [p.text for p in doc_obj.paragraphs if p.text.strip()]
            for tbl in doc_obj.tables:
                for row in tbl.rows:
                    parts.append(" | ".join(cell.text.strip() for cell in row.cells if cell.text.strip()))
            return "\n".join(parts)
        except Exception:
            return f"DOCX File: {name}"

    if lower_name.endswith((".xlsx", ".xls")):
        try:
            excel_sheets = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None, dtype=str)
            sheet_blocks = []
            for s_idx, (sheet_name, df_sheet) in enumerate(excel_sheets.items()):
                df_clean = df_sheet.fillna("")
                rows_txt = [f"Sheet: {sheet_name}"]
                for _, r in df_clean.iterrows():
                    vals = [str(v).strip() for v in r.tolist() if str(v).strip() and str(v).strip().lower() != "nan"]
                    if vals:
                        rows_txt.append(" | ".join(vals))
                sheet_blocks.append(f"=== PAGE {s_idx + 1} ===\n" + "\n".join(rows_txt))
            return "\n\n".join(sheet_blocks)
        except Exception:
            return f"Excel File: {name}"

    if lower_name.endswith(".csv"):
        try:
            df_csv = pd.read_csv(io.BytesIO(raw_bytes), dtype=str).fillna("")
            return "\n".join(
                " | ".join(str(v).strip() for v in r.tolist() if str(v).strip())
                for _, r in df_csv.iterrows()
            )
        except Exception:
            return raw_bytes.decode("utf-8", errors="ignore")

    if lower_name.endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")):
        if Image is not None and pytesseract is not None:
            try:
                img = Image.open(io.BytesIO(raw_bytes))
                frames = list(ImageSequence.Iterator(img)) if ImageSequence is not None else [img]
                ocr_pages = [
                    f"=== PAGE {idx + 1} ===\n{pytesseract.image_to_string(frame.convert('RGB')) or ''}"
                    for idx, frame in enumerate(frames)
                ]
                combined = "\n\n".join(ocr_pages).strip()
                if combined:
                    return combined
            except Exception:
                pass
        return f"Image Calendar File: {name}"

    if lower_name.endswith(".zip"):
        try:
            zip_blocks = []
            with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
                for z_idx, z_info in enumerate(zf.infolist()):
                    if z_info.is_dir() or z_info.filename.startswith("__MACOSX"):
                        continue
                    inner_text = extract_from_bytes_and_name(z_info.filename, zf.read(z_info.filename))
                    zip_blocks.append(f"=== PAGE {z_idx + 1} ({z_info.filename}) ===\n{inner_text}")
            return "\n\n".join(zip_blocks)
        except Exception:
            return f"ZIP Archive: {name}"

    try:
        decoded = raw_bytes.decode("utf-8", errors="ignore")
        cleaned = re.sub(r"[^\x09\x0A\x0D\x20-\x7E]", " ", decoded)
        return re.sub(r" {3,}", "\n", cleaned).strip() or f"File: {name}"
    except Exception:
        return f"File: {name}"


def extract_programs_from_text(text_input: str) -> list:
    """Scans academic calendar text for offered degree programs."""
    text = text_input or ""
    program_patterns = [
        (r"\bM\.?\s*B\.?\s*A\.?\b|\bMaster of Business Administration\b", "MBA"),
        (r"\bM\.?\s*C\.?\s*A\.?\b|\bMaster of Computer Applications\b", "MCA"),
        (r"\bB\.?\s*B\.?\s*A\.?\b|\bBachelor of Business Administration\b", "BBA"),
        (r"\bB\.?\s*C\.?\s*A\.?\b|\bBachelor of Computer Applications\b", "BCA"),
        (r"\bM\.?\s*Com\.?\b|\bMaster of Commerce\b", "M.Com"),
        (r"\bB\.?\s*Com\.?\b|\bBachelor of Commerce\b", "B.Com"),
        (r"\bM\.?\s*A\.?\s*(?:\(?JMC\)?|Journalism(?:\s*(?:&|and)\s*Mass\s*Comm(?:unication)?)?)\b", "MA JMC"),
        (r"\bM\.?\s*A\.?\s*(?:Mass\s*Comm(?:unication)?)\b", "MA Mass Comm"),
        (r"\bM\.?\s*A\.?\s*(?:English)\b", "MA English"),
        (r"\bM\.?\s*A\.?\s*(?:Economics)\b", "MA Economics"),
        (r"\bM\.?\s*A\.?\s*(?:Sociology)\b", "MA Sociology"),
        (r"\bM\.?\s*A\.?\s*(?:Political\s*Science)\b", "MA Political Science"),
        (r"\bB\.?\s*A\.?\s*(?:English)\b", "BA English"),
        (r"\bB\.?\s*A\.?\s*(?:Economics)\b", "BA Economics"),
        (r"\bM\.?\s*Sc\.?\s*(?:Mathematics|Maths)\b", "M.Sc Mathematics"),
        (r"\bM\.?\s*Sc\.?\s*(?:Geography)\b", "M.Sc Geography"),
        (r"\bB\.?\s*Sc\.?\b|\bBachelor of Science\b", "B.Sc"),
        (r"\bB\.?\s*A\.?\b|\bBachelor of Arts\b", "BA"),
        (r"\bP\.?\s*G\.?\s*D\.?\s*M\.?\b", "PGDM"),
        (r"\bExecutive\s+MBA\b", "Executive MBA"),
    ]
    found = []
    for pattern, canonical_name in program_patterns:
        if re.search(pattern, text, re.IGNORECASE):
            if canonical_name == "BA" and any(p in found for p in ["BA English", "BA Economics"]):
                continue
            if canonical_name not in found:
                found.append(canonical_name)
    return found


def fetch_public_google_sheet_or_doc(url: str):
    """Fetches publicly shared Google Sheets, Google Docs, or Drive files."""
    clean_url = (url or "").strip()
    if not clean_url:
        return False, ""
    try:
        sheet_match = re.search(r"docs\.google\.com/spreadsheets/d/([a-zA-Z0-9_-]+)", clean_url)
        doc_match = re.search(r"docs\.google\.com/document/d/([a-zA-Z0-9_-]+)", clean_url)
        file_match = re.search(r"drive\.google\.com/file/d/([a-zA-Z0-9_-]+)", clean_url)
        export_url = None
        if sheet_match:
            export_url = f"https://docs.google.com/spreadsheets/d/{sheet_match.group(1)}/export?format=csv"
        elif doc_match:
            export_url = f"https://docs.google.com/document/d/{doc_match.group(1)}/export?format=txt"
        elif file_match:
            export_url = f"https://drive.google.com/uc?export=download&id={file_match.group(1)}"

        if export_url:
            resp = requests.get(export_url, timeout=8)
            if resp.status_code == 200 and "<html" not in resp.text[:300].lower():
                return True, resp.text[:15000]
    except Exception:
        pass
    return False, ""


def run_calendar_extraction(text_input: str, meta: dict, source_label: str) -> list:
    """Parses calendar lines into structured milestones and auto-detects university & programs."""
    lower = f"{text_input} {source_label}".lower()
    detected_uni = meta.get("university", "").strip()
    if not detected_uni:
        uni_aliases = [
            ("jain", "Jain (Deemed-to-be University), Bengaluru"),
            ("venkateswara", "Sri Venkateswara University (CDOE), Tirupati"),
            ("svu", "Sri Venkateswara University (CDOE), Tirupati"),
            ("kurukshetra", "Kurukshetra University (CDOE)"),
            ("kuk", "Kurukshetra University (CDOE)"),
            ("tamil nadu", "Central University of Tamil Nadu (CDOE)"),
            ("cutn", "Central University of Tamil Nadu (CDOE)"),
            ("vistas", "VISTAS (Vels Institute of Science, Technology & Advanced Studies)"),
            ("manipal university jaipur", "Manipal University Jaipur"),
            ("sikkim manipal", "Sikkim Manipal University"),
            ("vivekananda", "Vivekananda Global University"),
            ("patil", "D.Y. Patil Deemed to be University, Navi Mumbai"),
        ]
        detected_uni = next((full for key, full in uni_aliases if key in lower), "")
        if not detected_uni:
            m_uni = re.search(r"([A-Z][A-Za-z&.,\s()-]{3,55}University[A-Za-z.,\s()-]{0,25})", text_input or "")
            detected_uni = m_uni.group(1).strip() if m_uni else "Unassigned University (Select from Dropdown)"

    detected_programs = extract_programs_from_text(f"{text_input}\n{source_label}")
    manual_prog = meta.get("program", "").strip()
    target_programs = (
        [manual_prog]
        if (detected_programs and manual_prog and manual_prog not in detected_programs and not meta.get("auto_detect_program", True))
        else (detected_programs or [manual_prog or "MBA"])
    )

    primary_prog = target_programs[0]
    multi_prog_note = f" | Detected Programs: {', '.join(target_programs)}" if len(target_programs) > 1 else ""
    default_batch = meta.get("admissionBatch", "July 2026") or "July 2026"
    default_session = meta.get("academicSession", "July 2026 – June 2027") or "July 2026 – June 2027"
    default_sem = meta.get("semester", "Sem 1") or "Sem 1"

    rules = [
        {"keywords": ["orientation", "induction", "commencement", "lms access"], "department": "LMS Operations", "category": "Orientation & Onboarding", "defaultStart": "2026-10-17", "defaultEnd": "2026-10-20"},
        {"keywords": ["live", "pcp", "academic classes", "discussion forum", "webinar"], "department": "Online Session Dept", "category": "Live Online Sessions / PCP", "defaultStart": "2026-10-23", "defaultEnd": "2027-01-31"},
        {"keywords": ["assignment", "cia", "internal", "continuous assessment"], "department": "LMS Operations", "category": "Internal Marks / CIA / Assignments", "defaultStart": "2026-12-15", "defaultEnd": "2027-02-14"},
        {"keywords": ["mock", "preparatory", "notification", "hall ticket"], "department": "Exam Department", "category": "Mock Tests & Exam Prep", "defaultStart": "2027-02-17", "defaultEnd": "2027-02-27"},
        {"keywords": ["term end", "end online exam", "semester end", "online examination"], "department": "Exam Department", "category": "Term-End Examinations", "defaultStart": "2027-03-03", "defaultEnd": "2027-03-18"},
        {"keywords": ["result", "declaration", "fee payment", "next semester"], "department": "Exam Department", "category": "Results & Progression", "defaultStart": "2027-04-20", "defaultEnd": "2027-04-25"},
    ]

    date_token_regex = re.compile(
        r"(\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4}(?:\s*[-–to]+\s*\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4})?|[A-Za-z]+\s+\d{4}(?:\s+to\s+[A-Za-z]+\s+\d{4})?|Before\s+\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4})",
        re.IGNORECASE,
    )

    parsed = []
    ts = int(datetime.now().timestamp())
    for l_idx, line in enumerate([l.strip() for l in (text_input or "").splitlines() if len(l.strip()) > 3]):
        matched_rule = next((r for r in rules if any(kw in line.lower() for kw in r["keywords"])), None)
        if matched_rule:
            inline_dates = date_token_regex.findall(line)
            clean_title = re.sub(r"[|:\t]+", " ", date_token_regex.sub("", line)).strip()
            if len(clean_title) >= 5:
                parsed.append({
                    "id": f"ext-{ts}-{l_idx}",
                    "university": detected_uni,
                    "admissionBatch": default_batch,
                    "academicSession": default_session,
                    "program": primary_prog,
                    "detectedPrograms": target_programs,
                    "specialization": meta.get("specialization", "General"),
                    "semester": default_sem,
                    "department": matched_rule["department"],
                    "category": matched_rule["category"],
                    "title": clean_title[:140],
                    "startDate": matched_rule["defaultStart"],
                    "endDate": matched_rule["defaultEnd"],
                    "displayDate": " – ".join(inline_dates[:2]) if inline_dates else "Extracted from Schedule",
                    "status": "Planned",
                    "owner": f"{matched_rule['department']} Manager",
                    "notes": f"Auto-extracted via {source_label}{multi_prog_note}",
                })
    return parsed