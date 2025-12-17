import os
from docx import Document

def process_paragraphs(paragraphs, replacements):
    """Performs find and replace on a list of paragraph objects."""
    for paragraph in paragraphs:
        for old, new in replacements.items():
            if old in paragraph.text:
                # Simple replacement for markers in contiguous text runs
                paragraph.text = paragraph.text.replace(old, new)

def find_and_replace_in_document(doc_path: str, replacements: dict, output_dir: str, root_input_path: str):
    try:
        document = Document(doc_path)

        # 1. Process the Main Document Body Paragraphs
        process_paragraphs(document.paragraphs, replacements)

        # 2. Process Tables (Cells contain paragraphs)
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    process_paragraphs(cell.paragraphs, replacements)

        # 3. Process Headers and Footers in ALL Sections
        # Documents can have multiple sections, each with its own headers/footers.
        for section in document.sections:
            
            # Process Headers (Default, First Page, Even Page headers are handled by docx)
            header = section.header
            process_paragraphs(header.paragraphs, replacements)
            
            # Process Footers
            footer = section.footer
            process_paragraphs(footer.paragraphs, replacements)


        # --- LOGIC TO RECREATE NESTED STRUCTURE ---
        relative_path = os.path.relpath(os.path.dirname(doc_path), root_input_path)
        target_output_dir = os.path.join(output_dir, relative_path)
        os.makedirs(target_output_dir, exist_ok=True)
        base_name = os.path.basename(doc_path)
        output_path = os.path.join(target_output_dir, f"{base_name}")
        document.save(output_path)
        print(f"Successfully processed and saved: {output_path}")

    except Exception as e:
        print(f"Error processing {doc_path}: {e}")

def batch_replace_docx(input_folder: str, output_folder: str, replacements: dict):
    
    print(f"Starting batch replacement in nested folders under {input_folder}...")

    # Iterate through all files in the input folder and all sub-directories
    for dirpath, _, filenames in os.walk(input_folder):
        
        for filename in filenames:
            # Skip temporary files created by Word ('~$' prefix)
            if filename.endswith('.docx') and not filename.startswith('~'):
                doc_path = os.path.join(dirpath, filename)
                
                # Pass the root input folder for relative path calculation
                find_and_replace_in_document(doc_path, replacements, output_folder, input_folder)

    print("\nBatch replacement complete.")

if __name__ == '__main__':
    DOCS_FOLDER = './input_folder'
    OUTPUT_FOLDER = './output_folder'
    
    REPLACEMENTS = {
        '{{': '[[',
        '}}': ']]',
    }

    print("--- PATH VERIFICATION ---")
    absolute_input_path = os.path.abspath(DOCS_FOLDER)
    
    print(f"1. Script is running from: {os.getcwd()}")
    print(f"2. Resolved INPUT Folder Path: {absolute_input_path}")
    print(f"3. Does the INPUT folder EXIST? {os.path.exists(absolute_input_path)}")
    print("-------------------------")
    
    if not os.path.exists(absolute_input_path):
        print("\nERROR: The INPUT folder was not found at the resolved path.")
        print("Please ensure you run the script from the correct directory, or use a full absolute path for DOCS_FOLDER.")
    else:
        found_docs = False
        for root, _, files in os.walk(absolute_input_path):
            if any(f.endswith('.docx') for f in files):
                found_docs = True
                break
        
        if not found_docs:
            print("\nWARNING: The INPUT folder and its subfolders contain no .docx files. Check your document placement.")
        else:
            batch_replace_docx(DOCS_FOLDER, OUTPUT_FOLDER, REPLACEMENTS)
