from __future__ import annotations
import re
import io
import json
import sqlite3
import hashlib
from pathlib import Path
from datetime import datetime
from typing import Dict, Tuple, List

import pandas as pd
from docx import Document

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "output"
TEMPLATE_DIR = ROOT / "templates"
DB_PATH = DATA_DIR / "history.db"

REQUIRED_COLUMNS = [
    "Nama", "Jenis Subjek", "NPWP", "NIK", "KPP", "Kanwil",
    "Nomor Surat KPP", "Kode KPP", "Nomor Surat Kanwil", "Kode WPJ",
    "Kanwil Surat Pengantar", "Tanggal Surat Masuk", "Tanggal Surat KPP",
    "Halaman Lampiran"
]

TEMPLATE_MAP = {
    ("IBK", "KANWIL", False): "template_IBK_KANWIL.docx",
    ("IBK", "KPP", False): "template_IBK_KPP.docx",
    ("BLK", "KPP", True): "template_BLK_KPP_LAMPIRAN.docx",
    ("BLK", "KPP", False): "template_BLK_KPP_TANPA_LAMPIRAN.docx",
}

def ensure_dirs():
    DATA_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    TEMPLATE_DIR.mkdir(exist_ok=True)
    init_db()

def normalize_identifier(value) -> str:
    """Normalize NIK/NPWP by retaining digits only; handles Excel numeric artifacts."""
    if pd.isna(value):
        return ""
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return re.sub(r"\D", "", s)

def load_customer_database() -> pd.DataFrame:
    """Database nasabah dummy disimpan di kode; tidak perlu diunggah melalui Streamlit."""
    records = [
        {"CIF": "100001", "Nama": "Andi Pratama", "NIK": "3174011501900001", "NPWP": "3174011501900001"},
        {"CIF": "100002", "Nama": "Siti Rahmawati", "NIK": "3174022202920002", "NPWP": "3174022202920002"},
        {"CIF": "100003", "Nama": "Budi Santoso", "NIK": "3276011001880003", "NPWP": "3276011001880003"},
        {"CIF": "100004", "Nama": "Dewi Anggraini", "NIK": "3276020503950004", "NPWP": "3276020503950004"},
        {"CIF": "100005", "Nama": "Rizky Maulana", "NIK": "3276031708970005", "NPWP": "3276031708970005"},
        {"CIF": "100006", "Nama": "Nadia Putri", "NIK": "3174052801990006", "NPWP": "3174052801990006"},
        {"CIF": "100007", "Nama": "Fajar Nugroho", "NIK": "3276040901900007", "NPWP": "3276040901900007"},
        {"CIF": "100008", "Nama": "Maya Lestari", "NIK": "3174061212930008", "NPWP": "3174061212930008"},
        {"CIF": "100009", "Nama": "Dimas Saputra", "NIK": "3276052308950009", "NPWP": "3276052308950009"},
        {"CIF": "100010", "Nama": "Intan Permata", "NIK": "3174070402960010", "NPWP": "3174070402960010"},
    ]
    df = pd.DataFrame(records, dtype=str)
    df["NIK_norm"] = df["NIK"].map(normalize_identifier)
    df["NPWP_norm"] = df["NPWP"].map(normalize_identifier)
    return df

def validate_djp_file(source) -> Tuple[pd.DataFrame, List[str]]:
    if isinstance(source, pd.DataFrame):
        df = source.copy()
    elif isinstance(source, (str, Path)):
        df = pd.read_excel(source, dtype=str)
    else:
        df = pd.read_excel(source, dtype=str)
    issues = []
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom Excel DJP tidak lengkap: {', '.join(missing)}")
    df = df[REQUIRED_COLUMNS].copy()
    for col in REQUIRED_COLUMNS:
        df[col] = df[col].fillna("").astype(str).str.strip()
    if df.empty:
        issues.append("File tidak memiliki baris data.")
    if df["Nama"].eq("").any():
        issues.append(f"{int(df['Nama'].eq('').sum())} baris tidak memiliki Nama.")
    if (df["NIK"].eq("") & df["NPWP"].eq("")).any():
        issues.append(f"{int((df['NIK'].eq('') & df['NPWP'].eq('')).sum())} baris tidak memiliki NIK maupun NPWP.")
    return df, issues

def detect_case(df: pd.DataFrame) -> Dict:
    """Infer case from code/category/level clues and attachment field."""
    joined = " ".join(
        (df[c].astype(str).str.upper().str.cat(sep=" "))
        for c in ["Jenis Subjek", "Nomor Surat KPP", "Nomor Surat Kanwil", "Kode KPP", "Kode WPJ"]
    )
    # Dummy input supports explicit code tokens in the file name and columns.
    # Prefer file-name detection in classify_upload; this function handles row clues.
    is_blk = bool(re.search(r"\bBLK\b|BLOKIR", joined))
    is_ibk = bool(re.search(r"\bIBK\b|INFORMASI", joined))
    lampiran = df["Halaman Lampiran"].fillna("").astype(str).str.strip().ne("").any()
    if is_blk:
        jenis = "BLK"
    elif is_ibk:
        jenis = "IBK"
    else:
        jenis = ""
    # Business rule: IBK can be Kanwil or KPP; BLK in this portfolio is KPP.
    # Level can be provided via optional metadata columns or inferred from file naming.
    return {"jenis": jenis, "lampiran": bool(lampiran)}

def classify_upload(df: pd.DataFrame, filename: str) -> Dict:
    name = filename.upper()
    detected = detect_case(df)
    if "IBK" in name or detected["jenis"] == "IBK":
        jenis = "IBK"
        level = "KPP" if "IBK_KPP" in name else "KANWIL"
    elif "BLK" in name or detected["jenis"] == "BLK":
        jenis = "BLK"
        level = "KPP"
    else:
        # A practical fallback: infer from the upload filename or ask user to choose.
        jenis = "IBK"
        level = "KANWIL"
    lampiran = df["Halaman Lampiran"].fillna("").astype(str).str.strip().ne("").any()
    if jenis == "BLK":
        case_key = (jenis, level, lampiran)
    else:
        case_key = (jenis, level, False)
    if case_key not in TEMPLATE_MAP:
        raise ValueError(f"Kombinasi case belum memiliki template: {case_key}")
    return {
        "jenis": jenis, "level": level, "lampiran": lampiran,
        "case_key": case_key, "template": TEMPLATE_MAP[case_key],
        "case_label": f"{jenis} - {level}" + (" - Dengan Lampiran" if lampiran else (" - Tanpa Lampiran" if jenis == "BLK" else ""))
    }

def match_customers(djp_df: pd.DataFrame) -> pd.DataFrame:
    customers = load_customer_database()
    out = djp_df.copy()
    out["NIK_norm"] = out["NIK"].map(normalize_identifier)
    out["NPWP_norm"] = out["NPWP"].map(normalize_identifier)
    nik_map = {v: row for _, row in customers.iterrows() if (v := row["NIK_norm"])}
    npwp_map = {v: row for _, row in customers.iterrows() if (v := row["NPWP_norm"])}
    statuses, cifs, matched_names, methods = [], [], [], []
    for _, r in out.iterrows():
        hit = None
        method = ""
        if r["NIK_norm"] and r["NIK_norm"] in nik_map:
            hit, method = nik_map[r["NIK_norm"]], "NIK"
        elif r["NPWP_norm"] and r["NPWP_norm"] in npwp_map:
            hit, method = npwp_map[r["NPWP_norm"]], "NPWP"
        if hit is not None:
            statuses.append("Nasabah")
            cifs.append(str(hit["CIF"]))
            matched_names.append(str(hit["Nama"]))
            methods.append(method)
        else:
            statuses.append("Bukan Nasabah")
            cifs.append("")
            matched_names.append("")
            methods.append("")
    out["Status Nasabah"] = statuses
    out["CIF"] = cifs
    out["Nama pada Database"] = matched_names
    out["Metode Matching"] = methods
    return out.drop(columns=["NIK_norm", "NPWP_norm"])

def init_db():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
        CREATE TABLE IF NOT EXISTS history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            upload_id TEXT NOT NULL,
            filename TEXT NOT NULL,
            uploaded_at TEXT NOT NULL,
            case_label TEXT NOT NULL,
            jenis TEXT NOT NULL,
            level TEXT NOT NULL,
            total_data INTEGER NOT NULL,
            total_nasabah INTEGER NOT NULL,
            total_bukan_nasabah INTEGER NOT NULL,
            output_path TEXT,
            result_json TEXT
        )
        """)
        conn.commit()

def save_history(filename: str, classification: Dict, result_df: pd.DataFrame, output_path: str = "") -> str:
    ensure_dirs()
    upload_id = hashlib.sha1((filename + datetime.now().isoformat()).encode()).hexdigest()[:12]
    uploaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total = len(result_df)
    nasabah = int((result_df["Status Nasabah"] == "Nasabah").sum())
    non = total - nasabah
    safe_records = result_df.fillna("").astype(str).to_dict(orient="records")
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
        INSERT INTO history
        (upload_id, filename, uploaded_at, case_label, jenis, level, total_data,
         total_nasabah, total_bukan_nasabah, output_path, result_json)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (upload_id, filename, uploaded_at, classification["case_label"],
              classification["jenis"], classification["level"], total, nasabah, non,
              output_path, json.dumps(safe_records, ensure_ascii=False)))
        conn.commit()
    return upload_id

def get_history() -> pd.DataFrame:
    ensure_dirs()
    with sqlite3.connect(DB_PATH) as conn:
        return pd.read_sql_query("SELECT * FROM history ORDER BY id DESC", conn)

def get_history_detail(history_id: int) -> pd.DataFrame:
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute("SELECT result_json FROM history WHERE id=?", (history_id,)).fetchone()
    if not row or not row[0]:
        return pd.DataFrame()
    return pd.DataFrame(json.loads(row[0]))

def replace_paragraph_text(paragraph, replacements):
    full_text = paragraph.text
    for key, value in replacements.items():
        full_text = full_text.replace(key, str(value))
    if full_text != paragraph.text:
        paragraph.text = full_text

def generate_word(result_df: pd.DataFrame, classification: Dict, filename: str) -> Path:
    ensure_dirs()
    non_customers = result_df[result_df["Status Nasabah"] == "Bukan Nasabah"].copy()
    if non_customers.empty:
        raise ValueError("Tidak ada data bukan nasabah. SKBN tidak perlu dibuat.")
    template_path = TEMPLATE_DIR / classification["template"]
    if not template_path.exists():
        raise FileNotFoundError(f"Template tidak ditemukan: {template_path}")
    doc = Document(template_path)
    first = result_df.iloc[0]
    nomor_surat = first["Nomor Surat KPP"] or first["Nomor Surat Kanwil"]
    tujuan = first["KPP"] if classification["level"] == "KPP" else first["Kanwil"]
    replacements = {
        "{{NOMOR_DOKUMEN}}": "SIM-" + datetime.now().strftime("%Y%m%d%H%M%S"),
        "{{TUJUAN_SURAT}}": tujuan,
        "{{NOMOR_SURAT_DJP}}": nomor_surat,
        "{{TANGGAL_SURAT_DJP}}": first["Tanggal Surat KPP"] or first["Tanggal Surat Masuk"],
        "{{JENIS_SURAT}}": classification["jenis"],
        "{{LEVEL_SURAT}}": classification["level"],
        "{{KPP}}": first["KPP"],
        "{{KANWIL}}": first["Kanwil"],
        "{{TANGGAL_SURAT_MASUK}}": first["Tanggal Surat Masuk"],
        "{{HALAMAN_LAMPIRAN}}": first["Halaman Lampiran"] or "-",
        "{{NAMA_KETUA}}": "Nama Ketua (Dummy)",
    }
    for p in doc.paragraphs:
        replace_paragraph_text(p, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_paragraph_text(p, replacements)
    # Replace placeholder table row with one row per non-customer.
    for table in doc.tables:
        placeholder_idx = None
        for idx, row in enumerate(table.rows):
            if any("{{DAFTAR_NAMA}}" in cell.text for cell in row.cells):
                placeholder_idx = idx
                break
        if placeholder_idx is not None:
            table._tbl.remove(table.rows[placeholder_idx]._tr)
            for i, (_, person) in enumerate(non_customers.iterrows(), start=1):
                cells = table.add_row().cells
                values = [str(i), person["Nama"], person["NIK"], person["NPWP"]]
                for cell, value in zip(cells, values):
                    cell.text = value
            break
    # Ensure all dynamic tokens in any header/footer are not required for demo.
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(filename).stem)[:50]
    out = OUTPUT_DIR / f"SKBN_{safe}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(out)
    return out

def process_upload(excel_source, filename: str):
    """Satu file Excel = satu surat. Jika ada >=1 nasabah, SKBN tidak dibuat."""
    djp_df, warnings = validate_djp_file(excel_source)
    classification = classify_upload(djp_df, filename)
    result_df = match_customers(djp_df)

    has_customer = (result_df["Status Nasabah"] == "Nasabah").any()
    output_path = ""
    if not has_customer and not result_df.empty:
        # Karena tidak ada nasabah sama sekali, seluruh subjek masuk ke satu SKBN.
        out = generate_word(result_df, classification, filename)
        output_path = str(out)

    history_id = save_history(filename, classification, result_df, output_path)
    return {
        "data": result_df,
        "warnings": warnings,
        "classification": classification,
        "output_path": output_path,
        "history_id": history_id,
        "has_customer": bool(has_customer),
    }
