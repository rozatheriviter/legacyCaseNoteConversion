import re
import csv
import os
import glob
import sys
import argparse
from docx import Document
from tqdm import tqdm

def log_message(message, log_file):
    if log_file:
        with open(log_file, 'a', encoding='utf-8') as f:
            f.write(message + '\n')

def extract_client_identifiers(file_path):
    header_data = {'Client Name': "Unknown", 'Client ID': "N/A"}

    def parse_name_id(text):
        match = re.match(r'(.+?)\s*#?(\d+)', text)
        return (match.group(1).strip(), match.group(2)) if match else (None, None)

    # 1. Filename
    filename = os.path.splitext(os.path.basename(file_path))[0]
    c, i = parse_name_id(filename)
    if c: return {'Client Name': c, 'Client ID': i}

    # 2. Parent Directory
    parent = os.path.basename(os.path.dirname(file_path))
    c, i = parse_name_id(parent)
    if c: return {'Client Name': c, 'Client ID': i}

    return header_data

def _extract_raw_notes(docx_filepath):
    try:
        document = Document(docx_filepath)
    except Exception:
        return []

    all_notes = []
    current_note = None
    in_case_notes = False
    date_pattern = re.compile(r'(\d{1,2}/+\d{1,2}/+\d{2,4})')

    # Helper to iterate paragraphs including those in tables
    def iter_block_items(parent):
        if hasattr(parent, 'paragraphs'):
            for p in parent.paragraphs: yield p
        if hasattr(parent, 'tables'):
            for table in parent.tables:
                for row in table.rows:
                    for cell in row.cells:
                        yield from iter_block_items(cell)

    # Flatten document structure
    # Note: Complex because docx separates tables and paragraphs.
    # Simplified approach: Iterate all paragraphs first, then tables.
    # To strictly preserve order, we'd need iter_block_items, but standard extraction logic
    # often works by just grabbing all paragraphs if the document is simple.
    # Reverting to robust recursive method from original script logic for safety.

    def process_paras(paragraphs, c_note, notes_list, in_section):
        for para in paragraphs:
            if 'Case Notes:' in para.text and not in_section:
                in_section = True
                continue

            if not in_section: continue

            text = para.text.strip()
            if not text: continue

            # Bold check
            bold_text = "".join([run.text for run in para.runs if run.bold]).strip()
            date_match = date_pattern.search(bold_text)

            if date_match and bold_text.startswith(date_match.group(0)):
                # New Note found
                if c_note:
                    c_note['Note'] = re.sub(r'\s+', ' ', c_note['Note']).strip()
                    notes_list.append(c_note)

                date_str = re.sub(r'/+', '/', date_match.group(1)).strip()
                staff_str = bold_text[date_match.end():].strip().rstrip(':/ ')

                try:
                    content_start = para.text.index(bold_text) + len(bold_text)
                    content = para.text[content_start:].strip()
                except ValueError:
                    content = text

                c_note = {'Date': date_str, 'Staff': staff_str, 'Note': content}
            elif c_note:
                c_note['Note'] += " " + text
        
        return c_note, notes_list, in_section

    # Process document body
    current_note, all_notes, in_case_notes = process_paras(document.paragraphs, current_note, all_notes, in_case_notes)

    # Process tables (often older files put notes in tables)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                current_note, all_notes, in_case_notes = process_paras(cell.paragraphs, current_note, all_notes, in_case_notes)

    if current_note:
        current_note['Note'] = re.sub(r'\s+', ' ', current_note['Note']).strip()
        all_notes.append(current_note)

    return all_notes

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--dir', required=True, help="Directory to process")
    parser.add_argument('--log', required=False, help="Log file path")
    args = parser.parse_args()

    # Case insensitive search
    files = glob.glob(os.path.join(args.dir, '**', '*.docx'), recursive=True)
    files += glob.glob(os.path.join(args.dir, '**', '*.DOCX'), recursive=True)
    # Remove duplicates
    files = list(set(files))

    if not files:
        print("  No DOCX files found to parse.")
        return

    success_count = 0

    for input_file in tqdm(files, desc="Parsing Notes", unit="file"):
        try:
            base_dir = os.path.dirname(input_file)
            base_name = os.path.splitext(os.path.basename(input_file))[0]
            output_file = os.path.join(base_dir, f"{base_name}_CASENOTES_extracted.csv")

            header_data = extract_client_identifiers(input_file)
            raw_notes = _extract_raw_notes(input_file)

            if not raw_notes:
                log_message(f"[WARNING] No notes found in: {input_file}", args.log)

            with open(output_file, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                writer.writerow(['Client', header_data.get('Client Name', '')])
                writer.writerow(['HMIS #', header_data.get('Client ID', '')])
                writer.writerow(['', ''])
                writer.writerow(['', ''])
                writer.writerow(['', ''])
                writer.writerow(['', ''])
                writer.writerow(['Case Notes', ''])
                writer.writerow(['Date', 'Staff', 'Note'])
                for note in raw_notes:
                    writer.writerow([note.get('Date', ''), note.get('Staff', ''), note.get('Note', '')])

            success_count += 1

        except Exception as e:
            log_message(f"[ERROR Parsing] {input_file}: {e}", args.log)

    print(f"  Parsed {success_count} files into CSV.")

if __name__ == "__main__":
    main()
