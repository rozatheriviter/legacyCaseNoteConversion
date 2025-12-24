import os
import sys
import zipfile
import glob
import shutil
import argparse
from docx import Document
from tqdm import tqdm

def log_message(message, log_file):
    """Writes message to log file."""
    if log_file:
        with open(log_file, 'a', encoding='utf-8') as f:
            f.write(message + '\n')

def is_case_file(docx_file_path):
    """
    Checks if a DOCX file contains "Entry Date" or "Exit Date" keywords.
    """
    try:
        document = Document(docx_file_path)
        for para in document.paragraphs:
            if "Entry Date" in para.text or "Exit Date" in para.text:
                return True
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    if "Entry Date" in cell.text or "Exit Date" in cell.text:
                        return True
        return False
    except Exception:
        return False

def main():
    parser = argparse.ArgumentParser(description="Extract and filter DOCX files from ZIP.")
    parser.add_argument('--zip', required=True, help="Path to input ZIP file")
    parser.add_argument('--output', required=True, help="Path to output directory")
    parser.add_argument('--log', required=False, help="Path to log file")
    args = parser.parse_args()

    TEMP_DIR = 'temp_zip_extraction_dir'

    # Cleanup start
    if os.path.exists(TEMP_DIR):
        shutil.rmtree(TEMP_DIR)
    os.makedirs(TEMP_DIR, exist_ok=True)

    if os.path.exists(args.output):
        print(f"  [Info] Cleaning existing output directory: {args.output}")
        shutil.rmtree(args.output)
    os.makedirs(args.output, exist_ok=True)

    try:
        with zipfile.ZipFile(args.zip, 'r') as zip_ref:
            zip_ref.extractall(TEMP_DIR)

        docx_files = glob.glob(os.path.join(TEMP_DIR, '**', '*.docx'), recursive=True)
        docx_files += glob.glob(os.path.join(TEMP_DIR, '**', '*.DOCX'), recursive=True)

        print(f"  Found {len(docx_files)} DOCX files in archive.")

        match_count = 0

        # Using tqdm for progress bar
        for docx_path in tqdm(docx_files, desc="Filtering Files", unit="file"):
            relative_path = os.path.relpath(docx_path, TEMP_DIR)

            if is_case_file(docx_path):
                dest_path = os.path.join(args.output, relative_path)
                os.makedirs(os.path.dirname(dest_path), exist_ok=True)
                shutil.copy2(docx_path, dest_path)
                match_count += 1
                log_message(f"[MATCH] {relative_path}", args.log)
            else:
                log_message(f"[SKIP] {relative_path} (No Entry/Exit tag)", args.log)

        print(f"  Extracted {match_count} valid case files.")

    except Exception as e:
        print(f"  Error: {e}")
        log_message(f"[FATAL ERROR] {e}", args.log)
        sys.exit(1)
    finally:
        if os.path.exists(TEMP_DIR):
            shutil.rmtree(TEMP_DIR)

if __name__ == "__main__":
    main()
