import sqlite3, json, hashlib, re
from pathlib import Path
import pandas as pd

DB = Path(__file__).parent / "hr_tracker.db"
WORKSHEETS = ["Applicants", "Unstop", "EMAIL", "SABUR", "LinkedIn"]

def conn():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c

def init_db():
    with conn() as c:
        c.execute("""
        CREATE TABLE IF NOT EXISTS applicants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source TEXT NOT NULL,
            applicant_key TEXT NOT NULL,
            applicant_name TEXT,
            mobile_number TEXT,
            email_address TEXT,
            status TEXT,
            call_date TEXT,
            cold_call_fit TEXT,
            lr_assessment_sent_date TEXT,
            lr_assessment_received_date TEXT,
            lr_result TEXT,
            video_interview_date TEXT,
            video_interview_time TEXT,
            interview_with TEXT,
            interview_outcome TEXT,
            follow_up TEXT,
            follow_up_2_3 TEXT,
            resume TEXT,
            comments TEXT,
            extra_json TEXT,
            UNIQUE(source, applicant_key)
        )
        """)

        # Migrate existing databases without deleting existing records
        existing_columns = {
            row["name"]
            for row in c.execute("PRAGMA table_info(applicants)").fetchall()
        }

        if "follow_up_2_3" not in existing_columns:
            c.execute("""
                ALTER TABLE applicants
                ADD COLUMN follow_up_2_3 TEXT
            """)

def norm(v):
    if pd.isna(v): return None
    if hasattr(v, "strftime"): return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    return s if s else None

def key_for(row):
    # Source-specific identity prevents applicants from different sourcing tabs being merged.
    name = (norm(row.get("Applicant Name")) or "").lower()
    mobile = re.sub(r"\D", "", norm(row.get("Mobile Number")) or "")
    email = (norm(row.get("Email Address")) or norm(row.get("Email Adddress")) or "").lower()
    identity = mobile or email or name
    return hashlib.sha256(identity.encode("utf-8")).hexdigest()

def import_tracker(file_obj):
    import re
    book = pd.read_excel(file_obj, sheet_name=None, dtype=object, engine="openpyxl")
    added = updated = skipped = 0
    details = []
    columns = {
        "Applicant Name":"applicant_name", "Mobile Number":"mobile_number",
        "Email Address":"email_address", "Email Adddress":"email_address",
        "Status":"status", "Call Date":"call_date", "Contact date":"call_date",
        "Cold Call Fit":"cold_call_fit", "Overall Fit":"cold_call_fit",
        "LR Assessment Sent Date":"lr_assessment_sent_date", "LR Sent date":"lr_assessment_sent_date",
        "LR Sent Date":"lr_assessment_sent_date", "LR Assessment Recieved Date":"lr_assessment_received_date",
        "LR recieved date":"lr_assessment_received_date", "LR received date":"lr_assessment_received_date",
        "LR result":"lr_result", "LR Result":"lr_result",
        "Video Interview Date":"video_interview_date", "Interview Date":"video_interview_date",
        "Video Interview time":"video_interview_time", "Interview Time":"video_interview_time",
        "Interview With":"interview_with", "Interview Outcome":"interview_outcome",
        "Follow Up":"follow_up", "Follow up date":"follow_up", "Follow up 2-3":"follow_up_2_3",
        "Resume PDF":"resume", "Resume":"resume", "Comments":"comments"
    }
    with conn() as c:
        for source, original in book.items():
            if source not in WORKSHEETS: continue
            df = original.dropna(how="all").copy()
            sheet_added = sheet_updated = sheet_skipped = 0
            for _, raw in df.iterrows():
                row = {k: norm(v) for k, v in raw.to_dict().items()}
                name = row.get("Applicant Name")
                mobile = row.get("Mobile Number")
                email = row.get("Email Address") or row.get("Email Adddress")
                if not any([name, mobile, email]):
                    skipped += 1; sheet_skipped += 1; continue
                k = key_for(row)
                vals = {dbcol: row.get(excelcol) for excelcol, dbcol in columns.items() if excelcol in row and row.get(excelcol) is not None}
                # Merge aliases without overwriting populated values with blanks.
                vals["applicant_name"] = name
                vals["mobile_number"] = mobile
                vals["email_address"] = email
                known = set(columns.values())
                extra = {str(col): norm(val) for col, val in raw.to_dict().items() if col not in columns}
                existing = c.execute("SELECT id FROM applicants WHERE source=? AND applicant_key=?", (source, k)).fetchone()
                field_names = ["applicant_name","mobile_number","email_address","status","call_date","cold_call_fit",
                               "lr_assessment_sent_date","lr_assessment_received_date","lr_result","video_interview_date",
                               "video_interview_time","interview_with","interview_outcome","follow_up","follow_up_2_3","resume","comments"]
                if existing:
                    assignments = ", ".join(f"{field}=COALESCE(?, {field})" for field in field_names)
                    args = [vals.get(f) for f in field_names]
                    c.execute(f"UPDATE applicants SET {assignments}, extra_json=? WHERE id=?",
                              args + [json.dumps(extra, ensure_ascii=False), existing["id"]])
                    updated += 1; sheet_updated += 1
                else:
                    fields = ["source","applicant_key"] + field_names + ["extra_json"]
                    values = [source,k] + [vals.get(f) for f in field_names] + [json.dumps(extra, ensure_ascii=False)]
                    c.execute(f"INSERT INTO applicants ({','.join(fields)}) VALUES ({','.join(['?']*len(fields))})", values)
                    added += 1; sheet_added += 1
            details.append({"Worksheet":source,"New":sheet_added,"Updated":sheet_updated,"Blank rows skipped":sheet_skipped})
    return {"added":added,"updated":updated,"skipped":skipped,"details":details}

def load_records():
    with conn() as c:
        df = pd.read_sql_query("""
        SELECT source AS Source, applicant_name AS 'Applicant Name', mobile_number AS 'Mobile Number',
        email_address AS 'Email Address', status AS Status, call_date AS 'Call / Contact Date',
        cold_call_fit AS 'Cold Call / Overall Fit', lr_assessment_sent_date AS 'LR Sent Date',
        lr_assessment_received_date AS 'LR Received Date', lr_result AS 'LR Result',
        video_interview_date AS 'Video Interview Date', video_interview_time AS 'Video Interview Time',
        interview_with AS 'Interview With', interview_outcome AS 'Interview Outcome',
        follow_up AS 'Follow Up', follow_up_2_3 AS 'Follow Up 2-3', resume AS Resume, comments AS Comments
        FROM applicants ORDER BY id DESC
        """, c)
    return df

def dashboard_metrics():
    df = load_records()
    if df.empty:
        return {"total":0,"calls":0,"lr_sent":0,"interviews":0,"followups":0,"status_counts":{},"source_counts":{}}
    return {
        "total":len(df),
        "calls":int(df["Call / Contact Date"].notna().sum()),
        "lr_sent":int(df["LR Sent Date"].notna().sum()),
        "interviews":int(df["Video Interview Date"].notna().sum()),
        "followups":int(df["Follow Up"].notna().sum()),
        "status_counts":df["Status"].fillna("Not set").value_counts().to_dict(),
        "source_counts":df["Source"].value_counts().to_dict()
    }

def get_sources():
    return WORKSHEETS

def export_records():
    return load_records()
