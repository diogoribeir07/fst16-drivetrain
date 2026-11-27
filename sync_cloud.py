"""
sync_cloud.py
Bidirectional synchronization between local Excel workbooks (FST16_*.xlsx)
and static JSON files (data/*.json) for GitHub Pages 24/7 web hosting.
"""

import os
import sys
import json
import io
import base64
import hashlib
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
import pandas as pd

try:
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    HAS_CRYPTO = True
except ImportError:
    HAS_CRYPTO = False

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DOCS_DIR = os.path.join(BASE_DIR, "docs")
DOCS_BLOBS_DIR = os.path.join(DATA_DIR, "docs_blobs")
VAULT_PASS_FILE = os.path.join(BASE_DIR, ".vault_pass")

EXCEL_PARTS = os.path.join(BASE_DIR, "FST16_DT_Parts_Export.xlsx")
EXCEL_ASSEMBLIES = os.path.join(BASE_DIR, "FST16_Assemblies_Export_DL.xlsx")
EXCEL_REQUIREMENTS = os.path.join(BASE_DIR, "FST16_Requirements.xlsx")
EXCEL_TRASH = os.path.join(BASE_DIR, "FST16_Trash_Internal.xlsx")

JSON_PARTS = os.path.join(DATA_DIR, "parts.json")
JSON_ASSEMBLIES = os.path.join(DATA_DIR, "assemblies.json")
JSON_REQUIREMENTS = os.path.join(DATA_DIR, "requirements.json")
JSON_TRASH = os.path.join(DATA_DIR, "trash.json")
JSON_DOCS_MANIFEST = os.path.join(DATA_DIR, "docs_manifest.json")
JSON_META = os.path.join(DATA_DIR, "meta.json")

MAX_WEB_BLOB_BYTES = 8 * 1024 * 1024  # 8 MB limit for encrypted web binary blobs


def get_vault_password():
    env_pw = os.environ.get("FST16_VAULT_PASS", "").strip()
    if env_pw:
        return env_pw
    if os.path.exists(VAULT_PASS_FILE):
        with open(VAULT_PASS_FILE, "r", encoding="utf-8") as f:
            return f.read().strip()
    return ""


def _derive_aes_key(password, salt_bytes):
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt_bytes, 100000, dklen=32)


def encrypt_json_if_needed(data_obj, password=None, shared_salt_bytes=None):
    pw = (password if password is not None else get_vault_password()).strip()
    if not pw:
        return data_obj
    if not HAS_CRYPTO:
        raise RuntimeError("Install 'cryptography' (pip install cryptography) to encrypt vault JSON files.")
    salt = shared_salt_bytes if shared_salt_bytes is not None else os.urandom(16)
    iv = os.urandom(12)
    key = _derive_aes_key(pw, salt)
    plain_bytes = json.dumps(data_obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ct_bytes = AESGCM(key).encrypt(iv, plain_bytes, None)
    return {
        "__fst16_enc__": True,
        "v": 1,
        "salt": base64.b64encode(salt).decode("ascii"),
        "iv": base64.b64encode(iv).decode("ascii"),
        "ct": base64.b64encode(ct_bytes).decode("ascii"),
    }


def decrypt_json_if_needed(data_obj, password=None):
    if not isinstance(data_obj, dict) or data_obj.get("__fst16_enc__") is not True:
        return data_obj
    pw = (password if password is not None else get_vault_password()).strip()
    if not pw:
        raise RuntimeError(
            "Data JSON is AES-256 encrypted. Set FST16_VAULT_PASS or save your vault password in Drivetrain_Tracker/.vault_pass"
        )
    if not HAS_CRYPTO:
        raise RuntimeError("Install 'cryptography' (pip install cryptography) to decrypt vault JSON files.")
    salt = base64.b64decode(data_obj["salt"])
    iv = base64.b64decode(data_obj["iv"])
    ct = base64.b64decode(data_obj["ct"])
    key = _derive_aes_key(pw, salt)
    plain_bytes = AESGCM(key).decrypt(iv, ct, None)
    return json.loads(plain_bytes.decode("utf-8"))


def write_json_secure(filepath, data_obj, password=None, shared_salt_bytes=None):
    payload = encrypt_json_if_needed(data_obj, password=password, shared_salt_bytes=shared_salt_bytes)
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)


def read_json_secure(filepath, password=None):
    with open(filepath, "r", encoding="utf-8") as f:
        raw = json.load(f)
    return decrypt_json_if_needed(raw, password=password)

def save_formatted_excel(df, filename, table_name="DataTable"):
    """Write dataframe to Excel with openpyxl styling without importing Streamlit."""
    try:
        if "Subassembly" in df.columns and "Part Name" in df.columns:
            df = df.sort_values(by=["Subassembly", "Part Name"]).reset_index(drop=True)

        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            sheet_name = 'Data'
            df.to_excel(writer, index=False, sheet_name=sheet_name)
            worksheet = writer.sheets[sheet_name]

            for idx, col in enumerate(df.columns, 1):
                col_letter = get_column_letter(idx)

                if col in ["Description", "Specifications", "Constraints", "Part Configuration", "Image Path", 
                            "Stiffness Data", "LC Images", "Tolerancing Data", "Justification",
                            "Requirement", "Explanation", "Validation", "Related Parts", "Verification"]:
                    worksheet.column_dimensions[col_letter].width = 45
                    for row in range(2, len(df) + 2):
                        worksheet.cell(row=row, column=idx).alignment = Alignment(wrap_text=True, vertical='top')
                else:
                    col_lens = [len(str(x)) for x in df[col].dropna()]
                    max_len = max(max(col_lens) if col_lens else 0, len(str(col)))
                    worksheet.column_dimensions[col_letter].width = max(min(max_len + 5, 25), 14)
                    for row in range(2, len(df) + 2):
                        worksheet.cell(row=row, column=idx).alignment = Alignment(horizontal="center", vertical='top')

            if not df.empty:
                max_row = len(df) + 1
                max_col = len(df.columns)
                clean_table_name = table_name.replace(" ", "_").replace("-", "_")
                tab = Table(displayName=clean_table_name, ref=f"A1:{get_column_letter(max_col)}{max_row}")
                style = TableStyleInfo(
                    name="TableStyleMedium2", showFirstColumn=False,
                    showLastColumn=False, showRowStripes=True, showColumnStripes=False
                )
                tab.tableStyleInfo = style
                worksheet.add_table(tab)
        return True
    except PermissionError:
        print(f"  [ERROR] Close '{os.path.basename(filename)}' in Microsoft Excel before saving.")
        return False

def ensure_data_dir():
    if not os.path.exists(DATA_DIR):
        os.makedirs(DATA_DIR, exist_ok=True)

def read_excel_safely(filepath):
    """Read Excel workbook safely without locking files open in Microsoft Excel."""
    try:
        with open(filepath, "rb") as f:
            buf = io.BytesIO(f.read())
        return pd.read_excel(buf)
    except PermissionError:
        if os.name == "nt":
            import ctypes
            import msvcrt
            GENERIC_READ = 0x80000000
            FILE_SHARE_ALL = 0x00000001 | 0x00000002 | 0x00000004
            OPEN_EXISTING = 3
            FILE_ATTRIBUTE_NORMAL = 0x80
            handle = ctypes.windll.kernel32.CreateFileW(
                str(filepath), GENERIC_READ, FILE_SHARE_ALL, None, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, None
            )
            if handle not in (-1, 0xFFFFFFFF, 0xFFFFFFFFFFFFFFFF):
                fd = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
                with os.fdopen(fd, "rb") as f:
                    buf = io.BytesIO(f.read())
                return pd.read_excel(buf)
        raise

def sanitize_records_for_json(df):
    """Convert dataframe records into JSON-serializable list of dictionaries."""
    records = df.to_dict(orient="records")
    clean = []
    for row in records:
        clean_row = {}
        for k, v in row.items():
            if pd.isna(v) or v is None:
                clean_row[k] = None
            elif isinstance(v, (pd.Timestamp, datetime)):
                clean_row[k] = v.strftime("%Y-%m-%d %H:%M:%S")
            elif isinstance(v, float) and (v != v):  # NaN check
                clean_row[k] = None
            elif k == "Image Path" and isinstance(v, str):
                s_v = v.strip()
                if s_v.startswith("[") and s_v.endswith("]"):
                    try:
                        clean_row[k] = json.loads(s_v)
                    except Exception:
                        clean_row[k] = s_v
                else:
                    clean_row[k] = s_v
            else:
                clean_row[k] = v
        clean.append(clean_row)
    return clean

def prepare_df_for_excel(data):
    """Prepare records dictionary list for Excel dataframe writing, encoding lists/dicts cleanly."""
    clean_data = []
    for row in data:
        r = dict(row)
        for col in ["Image Path", "Stiffness Data", "LC Images", "Tolerancing Data"]:
            if col in r and isinstance(r[col], (list, dict)):
                r[col] = json.dumps(r[col], ensure_ascii=False)
        clean_data.append(r)
    return pd.DataFrame(clean_data)

def _infer_part_and_sub(rel_path):
    norm = rel_path.replace("\\", "/")
    parts = norm.split("/")
    known_parts = ["UP_01R", "UP_01", "UP_02", "UP_03", "UP_04", "UP_05", "HB_01", "HB_02", "HB_07", "TD"]
    part = "ALL"
    for seg in parts:
        if seg in known_parts:
            part = seg
            break
    if part == "ALL":
        fname = parts[-1].upper()
        for kp in known_parts:
            if kp in fname:
                part = kp
                break
        if part == "ALL" and ("OEM" in norm.upper() or "SEAL" in fname or "BEARING" in fname or "ORING" in fname):
            part = "OEM"
    sub = "General"
    if part.startswith("UP_"):
        sub = "UP"
    elif part.startswith("HB_"):
        sub = "HB"
    elif part == "TD":
        sub = "GB"
    elif part == "OEM" or "OEM" in norm.upper():
        sub = "Other"
    return part, sub


def _extract_pptx_slides(filepath):
    """Extract slide titles, bullet text, and tables from a native .pptx archive."""
    slides_out = []
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    try:
        with zipfile.ZipFile(filepath, "r") as z:
            slide_names = [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
            slide_names.sort(key=lambda s: int(re.search(r"\d+", os.path.basename(s)).group()))
            for idx, sname in enumerate(slide_names, 1):
                root = ET.fromstring(z.read(sname))
                paragraphs = []
                for p in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}p"):
                    runs = [t.text for t in p.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t") if t.text]
                    line = "".join(runs).strip()
                    if line:
                        paragraphs.append(line)
                tables = []
                for tbl in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}tbl"):
                    rows_data = []
                    for tr in tbl.findall(".//a:tr", ns):
                        row_cells = []
                        for tc in tr.findall("./a:tc", ns):
                            cell_txt = " ".join(t.text.strip() for t in tc.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t") if t.text and t.text.strip())
                            row_cells.append(cell_txt)
                        if any(row_cells):
                            rows_data.append(row_cells)
                    if rows_data:
                        tables.append(rows_data[:30])
                title = paragraphs[0] if paragraphs else f"Slide {idx}"
                slides_out.append({
                    "slide": idx,
                    "title": title[:140],
                    "bullets": paragraphs[1:25] if len(paragraphs) > 1 else [],
                    "tables": tables[:4]
                })
    except Exception as e:
        print(f"  [WARN] Could not parse PPTX '{os.path.basename(filepath)}': {e}")
    return slides_out


def _extract_xlsx_preview(filepath):
    """Extract sheet names and cell grids from native .xlsx without modifying formulas."""
    preview = {}
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        for sname in wb.sheetnames[:10]:
            ws = wb[sname]
            rows = []
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                if r_idx >= 120:
                    break
                row_vals = []
                for c_idx, val in enumerate(row):
                    if c_idx >= 20:
                        break
                    if val is None:
                        row_vals.append("")
                    elif isinstance(val, float):
                        row_vals.append(round(val, 5) if not val.is_integer() else int(val))
                    elif isinstance(val, datetime):
                        row_vals.append(val.strftime("%Y-%m-%d"))
                    else:
                        row_vals.append(str(val))
                if any(str(x) != "" for x in row_vals):
                    rows.append(row_vals)
            preview[sname] = rows
        wb.close()
    except Exception as e:
        print(f"  [WARN] Could not parse XLSX '{os.path.basename(filepath)}': {e}")
    return preview


def _extract_pdf_pages(filepath):
    try:
        import pypdf
        reader = pypdf.PdfReader(filepath)
        return len(reader.pages)
    except Exception:
        return None


def sync_docs_vault(password=None, shared_salt_bytes=None):
    """Index local Drivetrain_Tracker/docs/ (Obsidian Vault + Office + PDF) into data/docs_manifest.json."""
    ensure_data_dir()
    os.makedirs(DOCS_DIR, exist_ok=True)
    os.makedirs(DOCS_BLOBS_DIR, exist_ok=True)

    cat_map = {
        "md": "Obsidian Notes (.md)",
        "xlsx": "Calculation Sheets (.xlsx)",
        "pptx": "FEM Presentations (.pptx)",
        "pdf": "2D Drawings & PDFs (.pdf)",
    }
    manifest = []
    valid_blob_files = set()

    for root_dir, dirs, files in os.walk(DOCS_DIR):
        dirs[:] = sorted([d for d in dirs if not d.startswith(".") and d.lower() != "attachments"])
        for fname in sorted(files):
            if fname.startswith("."):
                continue
            ext = os.path.splitext(fname)[1].lower().lstrip(".")
            if ext not in cat_map:
                continue
            full_path = os.path.join(root_dir, fname)
            rel_from_docs = os.path.relpath(full_path, DOCS_DIR).replace("\\", "/")
            rel_path = f"docs/{rel_from_docs}"
            part, sub = _infer_part_and_sub(rel_from_docs)
            stat = os.stat(full_path)
            updated_at = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            size_kb = round(stat.st_size / 1024.0, 2)
            doc_id = re.sub(r"[^a-zA-Z0-9._-]+", "_", f"{part}__{fname}")
            title = os.path.splitext(fname)[0].replace("_", " ")

            entry = {
                "id": doc_id,
                "title": title,
                "filename": fname,
                "part": part,
                "subassembly": sub,
                "category": cat_map[ext],
                "ext": ext,
                "rel_path": rel_path,
                "updated_at": updated_at,
                "size_kb": size_kb,
                "md_content": None,
                "pptx_slides": None,
                "xlsx_preview": None,
                "pdf_pages": None,
                "blob_path": None,
            }

            if ext == "md":
                with open(full_path, "r", encoding="utf-8", errors="replace") as mf:
                    entry["md_content"] = mf.read()
            elif ext == "pptx":
                entry["pptx_slides"] = _extract_pptx_slides(full_path)
            elif ext == "xlsx":
                entry["xlsx_preview"] = _extract_xlsx_preview(full_path)
                if stat.st_size <= MAX_WEB_BLOB_BYTES:
                    blob_name = f"{doc_id}.json"
                    blob_rel = f"data/docs_blobs/{blob_name}"
                    with open(full_path, "rb") as bf:
                        b64 = base64.b64encode(bf.read()).decode("ascii")
                    write_json_secure(
                        os.path.join(DOCS_BLOBS_DIR, blob_name),
                        {"filename": fname, "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "b64": b64},
                        password=password,
                        shared_salt_bytes=shared_salt_bytes,
                    )
                    entry["blob_path"] = blob_rel
                    valid_blob_files.add(blob_name)
            elif ext == "pdf":
                entry["pdf_pages"] = _extract_pdf_pages(full_path)
                if stat.st_size <= MAX_WEB_BLOB_BYTES:
                    blob_name = f"{doc_id}.json"
                    blob_rel = f"data/docs_blobs/{blob_name}"
                    with open(full_path, "rb") as bf:
                        b64 = base64.b64encode(bf.read()).decode("ascii")
                    write_json_secure(
                        os.path.join(DOCS_BLOBS_DIR, blob_name),
                        {"filename": fname, "mime": "application/pdf", "b64": b64},
                        password=password,
                        shared_salt_bytes=shared_salt_bytes,
                    )
                    entry["blob_path"] = blob_rel
                    valid_blob_files.add(blob_name)

            manifest.append(entry)

    # Clean stale blobs no longer referenced
    for existing in os.listdir(DOCS_BLOBS_DIR):
        if existing.endswith(".json") and existing not in valid_blob_files:
            try:
                os.remove(os.path.join(DOCS_BLOBS_DIR, existing))
            except Exception:
                pass

    write_json_secure(JSON_DOCS_MANIFEST, manifest, password=password, shared_salt_bytes=shared_salt_bytes)
    print(f"  [OK] Indexed {len(manifest)} native docs ({len(valid_blob_files)} web blobs) -> data/docs_manifest.json")


def sync_docs_manifest_to_local_vault(password=None):
    """Write web-edited .md files or uploaded binary blobs back to local Drivetrain_Tracker/docs/ for Obsidian sync."""
    if not os.path.exists(JSON_DOCS_MANIFEST):
        return
    manifest = read_json_secure(JSON_DOCS_MANIFEST, password=password)
    if not isinstance(manifest, list):
        return
    restored = 0
    for doc in manifest:
        rel_path = doc.get("rel_path")
        if not rel_path or not rel_path.startswith("docs/"):
            continue
        target_path = os.path.join(BASE_DIR, rel_path.replace("/", os.sep))
        os.makedirs(os.path.dirname(target_path), exist_ok=True)
        if doc.get("ext") == "md" and doc.get("md_content") is not None:
            existing = None
            if os.path.exists(target_path):
                with open(target_path, "r", encoding="utf-8", errors="replace") as f:
                    existing = f.read()
            if existing != doc["md_content"]:
                with open(target_path, "w", encoding="utf-8") as f:
                    f.write(doc["md_content"])
                restored += 1
        elif doc.get("blob_path") and not os.path.exists(target_path):
            blob_full = os.path.join(BASE_DIR, doc["blob_path"].replace("/", os.sep))
            if os.path.exists(blob_full):
                blob_data = read_json_secure(blob_full, password=password)
                if isinstance(blob_data, dict) and blob_data.get("b64"):
                    with open(target_path, "wb") as bf:
                        bf.write(base64.b64decode(blob_data["b64"]))
                    restored += 1
    if restored:
        print(f"  [OK] Synced {restored} web doc updates back into local docs/ vault")


def export_excel_to_json():
    """Export local Excel sheets and docs vault to data/*.json for web consumption."""
    ensure_data_dir()
    pw = get_vault_password()
    shared_salt = os.urandom(16) if pw else None
    print("=" * 60)
    print(f"Exporting Excel Workbooks & Docs -> data/*.json ({'AES-256 Encrypted' if pw else 'Plain JSON'})")
    print("=" * 60)

    # 1. Parts
    if os.path.exists(EXCEL_PARTS):
        df_parts = read_excel_safely(EXCEL_PARTS)
        records_parts = sanitize_records_for_json(df_parts)
        write_json_secure(JSON_PARTS, records_parts, password=pw, shared_salt_bytes=shared_salt)
        print(f"  [OK] Exported {len(records_parts)} part iterations -> data/parts.json")
    else:
        print(f"  [WARN] File not found: {EXCEL_PARTS}")

    # 2. Assemblies
    if os.path.exists(EXCEL_ASSEMBLIES):
        df_ass = read_excel_safely(EXCEL_ASSEMBLIES)
        records_ass = sanitize_records_for_json(df_ass)
        write_json_secure(JSON_ASSEMBLIES, records_ass, password=pw, shared_salt_bytes=shared_salt)
        print(f"  [OK] Exported {len(records_ass)} assemblies -> data/assemblies.json")
    else:
        print(f"  [WARN] File not found: {EXCEL_ASSEMBLIES}")

    # 3. Requirements
    if os.path.exists(EXCEL_REQUIREMENTS):
        df_req = read_excel_safely(EXCEL_REQUIREMENTS)
        records_req = sanitize_records_for_json(df_req)
        write_json_secure(JSON_REQUIREMENTS, records_req, password=pw, shared_salt_bytes=shared_salt)
        print(f"  [OK] Exported {len(records_req)} requirements -> data/requirements.json")
    else:
        print(f"  [WARN] File not found: {EXCEL_REQUIREMENTS}")

    # 4. Trash
    if os.path.exists(EXCEL_TRASH):
        df_trash = read_excel_safely(EXCEL_TRASH)
        records_trash = sanitize_records_for_json(df_trash)
        write_json_secure(JSON_TRASH, records_trash, password=pw, shared_salt_bytes=shared_salt)
        print(f"  [OK] Exported {len(records_trash)} trash items -> data/trash.json")
    else:
        print(f"  [WARN] File not found: {EXCEL_TRASH}")

    # 5. Native Docs Vault
    sync_docs_vault(password=pw, shared_salt_bytes=shared_salt)

    # Meta (never contains sensitive part/engineering data)
    meta = {
        "last_sync": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source": "sync_cloud.py export",
        "encrypted": bool(pw),
        "version": "2.0.0"
    }
    with open(JSON_META, "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)

    print("-" * 60)
    print("Export completed successfully.")
    print("=" * 60)

def import_json_to_excel():
    """Import cloud JSON updates into local Excel files and Obsidian docs vault."""
    ensure_data_dir()
    pw = get_vault_password()
    print("=" * 60)
    print("Importing data/*.json -> Local Excel Workbooks & Docs Vault")
    print("=" * 60)

    # 1. Parts
    if os.path.exists(JSON_PARTS):
        data = read_json_secure(JSON_PARTS, password=pw)
        if isinstance(data, list) and len(data) > 0:
            df = prepare_df_for_excel(data)
            ok = save_formatted_excel(df, EXCEL_PARTS, table_name="PartsTable")
            if ok:
                print(f"  [OK] Saved {len(df)} parts into {os.path.basename(EXCEL_PARTS)}")
            else:
                print(f"  [FAIL] Could not save {os.path.basename(EXCEL_PARTS)}")

    # 2. Assemblies
    if os.path.exists(JSON_ASSEMBLIES):
        data = read_json_secure(JSON_ASSEMBLIES, password=pw)
        if isinstance(data, list) and len(data) > 0:
            df = prepare_df_for_excel(data)
            ok = save_formatted_excel(df, EXCEL_ASSEMBLIES, table_name="AssembliesTable")
            if ok:
                print(f"  [OK] Saved {len(df)} assemblies into {os.path.basename(EXCEL_ASSEMBLIES)}")
            else:
                print(f"  [FAIL] Could not save {os.path.basename(EXCEL_ASSEMBLIES)}")

    # 3. Requirements
    if os.path.exists(JSON_REQUIREMENTS):
        data = read_json_secure(JSON_REQUIREMENTS, password=pw)
        if isinstance(data, list) and len(data) > 0:
            df = prepare_df_for_excel(data)
            ok = save_formatted_excel(df, EXCEL_REQUIREMENTS, table_name="RequirementsTable")
            if ok:
                print(f"  [OK] Saved {len(df)} requirements into {os.path.basename(EXCEL_REQUIREMENTS)}")
            else:
                print(f"  [FAIL] Could not save {os.path.basename(EXCEL_REQUIREMENTS)}")

    # 4. Trash
    if os.path.exists(JSON_TRASH):
        data = read_json_secure(JSON_TRASH, password=pw)
        if isinstance(data, list):
            df = prepare_df_for_excel(data)
            ok = save_formatted_excel(df, EXCEL_TRASH, table_name="TrashTable")
            if ok:
                print(f"  [OK] Saved {len(df)} trash items into {os.path.basename(EXCEL_TRASH)}")
            else:
                print(f"  [FAIL] Could not save {os.path.basename(EXCEL_TRASH)}")

    # 5. Sync web-edited docs back to local Obsidian vault
    sync_docs_manifest_to_local_vault(password=pw)

    print("-" * 60)
    print("Import completed successfully.")
    print("=" * 60)

if __name__ == "__main__":
    action = sys.argv[1].lower() if len(sys.argv) > 1 else "export"
    if action == "import":
        import_json_to_excel()
    elif action == "docs":
        ensure_data_dir()
        pw = get_vault_password()
        salt = os.urandom(16) if pw else None
        sync_docs_vault(password=pw, shared_salt_bytes=salt)
    else:
        export_excel_to_json()
