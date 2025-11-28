import re              # Standard module for Regular Expressions (used for pattern matching/search)
import csv             # Standard module for reading/writing CSV files
import os              # Standard module for interacting with the operating system (paths, files, etc.)
import glob            # Standard module for finding files matching a pattern (like '*.docx')
import sys             # Standard module for system-specific parameters and functions (used for exit, executable path)
import subprocess      # Standard module for running new applications/commands (used to run 'pip install')
from pathlib import Path

# --- Auto-Installation Function ---
def install_module(package):
    """Installs a single required module using pip."""
    print(f"\n--- Dependency Missing: Installing '{package}' ---")
    try:
        # Use sys.executable to ensure pip runs within the active venv/environment
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', package])
        print(f"--- SUCCESS: Successfully installed {package}. ---")
    except subprocess.CalledProcessError as e:
        # Handles installation failure (e.g., no internet, permissions)
        print(f"--- CRITICAL ERROR: Failed to install {package}. Please check your internet connection or permissions. ---")
        print(f"Error details: {e}")
        sys.exit(1) # Exit the script upon critical failure

# --- Dependency Check and Initial Imports ---
try:
    # Attempt to import the primary required module from the python-docx package
    from docx import Document
except ImportError:
    # If the docx module is not found, install the required package
    install_module('python-docx')
    # Try the import again after installation
    try:
        from docx import Document
    except ImportError:
        # Catch-all for scenarios where installation succeeded but import still fails 
        # (e.g., due to a local file named docx.py conflicting with the library)
        print("\n--- CRITICAL ERROR: The 'Document' class could not be imported.")
        print("Please check if you have a file named 'docx.py' in this directory and rename it. ---")
        sys.exit(1)


# --- REMAINDER OF THE ORIGINAL SCRIPT (Client ID and Case Note Logic) ---

# Master list of all keys (used to define the boundaries of the data sections in the DOCX file)
STOPPER_KEYS = [
    'Client', 'HMIS #', 'Entry Date', 'Exit Date', 'Room #', 'Contact', 'DOB', 'Email',
    'Case Manager', 'Required Information', 'Benefits', 'Food Stamps',
    'Income', 'SSI', 'SSDI', 'Trimet Tickets', 'Health Insurance',
    'Summary:', 'Tier 1 Warnings', 'Case Notes', 'Intake', 'HMIS Privacy'
]
# Creates a massive Regular Expression pattern to search for any of the STOPPER_KEYS
LOOKAHEAD_PATTERN = '|'.join([re.escape(k) for k in STOPPER_KEYS])


def extract_client_identifiers(file_path):
    """
    Extracts Client Name and ID (HMIS #) from the filename or parent directory.
    Format expected: 'Client Name #ID'
    """
    header_data = {}

    # Helper to parse name and ID
    def parse_name_id(text):
        match = re.match(r'(.+?)\s*#(\d+)', text)
        if match:
            return match.group(1).strip(), match.group(2)
        return None, None

    # 1. Try filename first
    filename_base = os.path.splitext(os.path.basename(file_path))[0]
    client_name, client_id = parse_name_id(filename_base)

    if not client_name:
        # 2. Try parent directory
        parent_dir = os.path.basename(os.path.dirname(file_path))
        client_name, client_id = parse_name_id(parent_dir)

    # 3. Fallback
    if not client_name:
        if parent_dir and "Room Check" in parent_dir:
             # Try grandparent directory
             grandparent_dir = os.path.basename(os.path.dirname(os.path.dirname(file_path)))
             client_name, client_id = parse_name_id(grandparent_dir)

    header_data['Client Name'] = client_name if client_name else "Unknown"
    header_data['Client ID'] = client_id if client_id else "N/A"

    return header_data


# --- CASE NOTE EXTRACTION (Retained and robust) ---

def _extract_raw_notes(docx_filepath):
    """
    Reads a DOCX file and extracts raw case notes based on bold formatting,
    starting after 'Case Notes:' is found.
    """
    try:
        # Load the document object from the file
        document = Document(docx_filepath)
    except Exception as e:
        # Handles issues with opening the DOCX file
        print(f"Error opening DOCX file for notes extraction: {e}")
        return []

    all_notes = []
    current_note = None # Stores the note currently being assembled
    in_case_notes_section = False # Flag to start processing only after 'Case Notes:' is seen

    # Regex to find a date pattern (e.g., 1/1/2025 or 01/01/25)
    date_pattern = re.compile(r'(\d{1,2}/+\d{1,2}/+\d{2,4})')

    def process_paragraph_list(paragraphs, current_note, all_notes, in_case_notes_section, date_pattern):
        # Nested function to handle paragraphs (from main body or inside tables)
        for para in paragraphs:
            # Look for the start of the case notes section
            if not in_case_notes_section and 'Case Notes:' in para.text:
                in_case_notes_section = True
                continue # Skip the "Case Notes:" header paragraph itself

            if not in_case_notes_section:
                continue # Skip all paragraphs before the 'Case Notes:' header

            full_paragraph_text = para.text.strip()
            if not full_paragraph_text:
                continue # Skip empty paragraphs

            is_note_start = False
            bold_text_accumulator = ""

            # Check for bold text at the start of the paragraph
            for run in para.runs:
                if run.bold:
                    bold_text_accumulator += run.text
                else:
                    # Stop if non-bold text is encountered (end of header)
                    break 

            bold_text_cleaned = bold_text_accumulator.strip()
            # Check if the accumulated bold text contains a date pattern
            date_match = date_pattern.search(bold_text_cleaned)

            # A new note starts if a date is found AND the bold text starts with that date
            if date_match and bold_text_cleaned.startswith(date_match.group(0)):
                is_note_start = True

                if current_note:
                    # Clean up and finalize the *previous* note before starting a new one
                    current_note['Note'] = re.sub(r'\s+', ' ', current_note['Note']).strip()
                    all_notes.append(current_note)

                # Extract and clean the Date
                date = re.sub(r'/+', '/', date_match.group(1)).strip()
                # Extract the Staff name (text after the date)
                staff_raw = bold_text_cleaned[date_match.end():].strip()
                # Remove trailing colons, spaces, or slashes from staff name
                staff = re.sub(r'[:\s/]+$', '', staff_raw)

                try:
                    # Find the content of the note (text following the bold header)
                    header_end_index = para.text.index(bold_text_accumulator) + len(bold_text_accumulator)
                    note_content = para.text[header_end_index:].strip()
                except ValueError:
                    # Fallback: if bold text not found (shouldn't happen here), use full text
                    note_content = full_paragraph_text 

                # Initialize the new current_note dictionary
                current_note = {
                    'Date': date,
                    'Staff': staff,
                    'Note': note_content
                }

            # If it's not a new note start, but we are inside a note, append the paragraph text
            elif not is_note_start and current_note:
                current_note['Note'] += " " + full_paragraph_text
        
        # Return the updated state
        return current_note, all_notes, in_case_notes_section

    # Process paragraphs inside tables first (as the Case Notes might be in a table)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                # Recursively process the paragraphs within each cell
                current_note, all_notes, in_case_notes_section = process_paragraph_list(
                    cell.paragraphs, current_note, all_notes, in_case_notes_section, date_pattern
                )

    # Process top-level paragraphs (those not contained in any table)
    current_note, all_notes, in_case_notes_section = process_paragraph_list(
        document.paragraphs, current_note, all_notes, in_case_notes_section, date_pattern
    )

    # Finalize the very last note that was still held in current_note
    if current_note:
        current_note['Note'] = re.sub(r'\s+', ' ', current_note['Note']).strip()
        all_notes.append(current_note)

    return all_notes


def extract_metadata_from_filename(filename):
    """
    Extracts Date, Type (likely), and Room from filename.
    Examples:
    08-07-25 RM CHK 218.pdf
    Room Check 218 - 2025-07-17.pdf
    SC  218.pdf
    Seperation Agreement 8_26_25.jpg
    """
    meta = {'Date': '', 'Type': 'Document', 'Room': '', 'Note': filename}

    # Try to find date
    date_match = re.search(r'(\d{1,2}[-/_]\d{1,2}[-/_]\d{2,4})|(\d{4}-\d{2}-\d{2})', filename)
    if date_match:
        date_str = date_match.group(0)
        # Normalize separators
        date_str = re.sub(r'[-_]', '/', date_str)
        meta['Date'] = date_str

    # Try to find room number (usually 3 digits)
    room_match = re.search(r'\b(\d{3})\b', filename)
    if room_match:
        meta['Room'] = room_match.group(1)

    # Determine type
    lower_name = filename.lower()
    if 'rm chk' in lower_name or 'room check' in lower_name:
        meta['Type'] = 'Room Check'
    elif 'agreement' in lower_name:
        meta['Type'] = 'Agreement'
    elif 'sc ' in lower_name: # Staff Check?
        meta['Type'] = 'Staff Check'

    return meta

# --- BATCH EXECUTION ---
def run_batch_conversion(base_directory="."):
    """
    Finds all files (DOCX, PDF, Images) and writes CSV reports.
    """

    # Find all files recursively
    all_files = glob.glob(os.path.join(base_directory, '**', '*'), recursive=True)

    docx_files = []
    other_files = []

    valid_exts = ['.pdf', '.jpg', '.jpeg', '.png']

    for f in all_files:
        if not os.path.isfile(f): continue
        ext = os.path.splitext(f)[1].lower()
        if ext == '.docx':
            docx_files.append(f)
        elif ext in valid_exts:
            other_files.append(f)

    if not docx_files and not other_files:
        print(f"\n--- ERROR: No relevant files found. ---")
        return

    print(f"\nFound {len(docx_files)} DOCX files and {len(other_files)} other files to process.")

    # Track processed clients to ensure everyone gets a main CSV
    processed_clients_dirs = set()

    # 1. Process DOCX files (Case Notes)
    for input_file in docx_files:
        print(f"--- Processing DOCX: {input_file} ---")

        base_dir = os.path.dirname(input_file)
        processed_clients_dirs.add(base_dir) # Mark directory as having a DOCX

        base_name = os.path.splitext(os.path.basename(input_file))[0] 
        output_file = os.path.join(base_dir, f"{base_name}_CASENOTES_extracted.csv")

        header_data = extract_client_identifiers(input_file)
        raw_notes = _extract_raw_notes(input_file)

        try:
            with open(output_file, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                writer.writerow(['Client', header_data.get('Client Name', '')])
                writer.writerow(['HMIS #', header_data.get('Client ID', '')])
                for _ in range(4): writer.writerow(['', ''])
                writer.writerow(['Case Notes', ''])
                writer.writerow(['Date', 'Staff', 'Note'])
                for note in raw_notes:
                    writer.writerow([note.get('Date', ''), note.get('Staff', ''), note.get('Note', '')])
            print(f"--- SUCCESS: extracted casenote: {os.path.basename(output_file)}")
        except Exception as e:
            print(f"--- ERROR: Failed to write CSV for {input_file}. Error: {e} ---")
        print("-" * 20)

    # 2. Process Other Files (Room Checks / Attachments)
    # Group by client (Parent Directory usually)
    files_by_client = {}
    for input_file in other_files:
        # Determine client identifier context
        # If file is in "Room Check" folder, parent is that, grandparent is Client
        # If file is in Client folder, parent is Client
        path_parts = Path(input_file).parts
        client_dir = None

        # Heuristic: look for directory matching "Name ID" pattern
        for part in reversed(path_parts[:-1]):
            if re.match(r'.+?\s*#\d+', part):
                client_dir = part
                break

        if not client_dir:
            # Fallback to parent dir name
            client_dir = os.path.basename(os.path.dirname(input_file))

        if client_dir not in files_by_client:
            files_by_client[client_dir] = []
        files_by_client[client_dir].append(input_file)

    for client_key, files in files_by_client.items():
        print(f"--- Processing Room Checks/Files for: {client_key} ---")

        # We need a location to save the CSV. We'll use the directory of the first file's parent (or grandparent)
        # Ideally we want it where the DOCX csv would be.
        # Let's try to put it in the base directory of the client if possible.

        first_file = files[0]
        # Try to find the actual directory path for the client_key
        client_path = None
        current_path = os.path.dirname(first_file)
        while current_path and len(Path(current_path).parts) > len(Path(base_directory).parts):
            if os.path.basename(current_path) == client_key:
                client_path = current_path
                break
            current_path = os.path.dirname(current_path)

        if not client_path:
            client_path = os.path.dirname(first_file) # Fallback

        header_data = extract_client_identifiers(files[0]) # Use first file to guess client info

        # Check if we need to create a stub main CSV (if no DOCX processed for this path)
        # Note: client_path might be '.../Cox, Stephen 1136023'.
        # We checked processed_clients_dirs which has base_dir of docx files.
        # If client_path is not in processed_clients_dirs, we might need a stub.

        stub_needed = True
        # Check exact match or subdirectory relationship
        for p_dir in processed_clients_dirs:
            if p_dir == client_path or client_path.startswith(p_dir):
                stub_needed = False
                break

        if stub_needed:
             # Create a stub _CASENOTES_extracted.csv
             stub_filename = f"{client_key}_CASENOTES_extracted.csv"
             stub_file = os.path.join(client_path, stub_filename)
             if not os.path.exists(stub_file):
                 print(f"--- Creating stub Case Notes CSV for {client_key} ---")
                 try:
                    with open(stub_file, 'w', newline='', encoding='utf-8') as csvfile:
                        writer = csv.writer(csvfile)
                        writer.writerow(['Client', header_data.get('Client Name', '')])
                        writer.writerow(['HMIS #', header_data.get('Client ID', '')])
                        for _ in range(4): writer.writerow(['', ''])
                        writer.writerow(['Case Notes', ''])
                        writer.writerow(['Date', 'Staff', 'Note'])
                        # No notes
                    print(f"--- SUCCESS: created stub CSV: {os.path.basename(stub_file)}")
                    processed_clients_dirs.add(client_path) # Mark as processed
                 except Exception as e:
                    print(f"--- ERROR: Failed to write stub CSV for {client_key}. Error: {e} ---")

        # Output filename: [ClientName] #ID_ROOMCHECKS.csv
        # Using client key which is usually the directory name
        output_file = os.path.join(client_path, f"{client_key}_ROOMCHECKS.csv")

        try:
            with open(output_file, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile)
                writer.writerow(['Client', header_data.get('Client Name', '')])
                writer.writerow(['HMIS #', header_data.get('Client ID', '')])
                for _ in range(4): writer.writerow(['', ''])
                writer.writerow(['Room Checks', ''])
                writer.writerow(['Date', 'Type', 'Room', 'File'])

                for f_path in files:
                    fname = os.path.basename(f_path)
                    meta = extract_metadata_from_filename(fname)
                    writer.writerow([meta['Date'], meta['Type'], meta['Room'], fname])

            print(f"--- SUCCESS: created room checks CSV: {os.path.basename(output_file)}")
        except Exception as e:
            print(f"--- ERROR: Failed to write Room Check CSV for {client_key}. Error: {e} ---")

# Standard entry point for a Python script
if __name__ == "__main__":
    STARTING_DIRECTORY = '.' # Look for DOCX files in the current directory and subdirectories
    
    # Run the main conversion process
    run_batch_conversion(STARTING_DIRECTORY)