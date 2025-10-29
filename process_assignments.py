import os
import zipfile
import io

try:
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.style import WD_STYLE_TYPE
except ImportError:
    print("Error: 'python-docx' library not found.")
    print("Please install it first using: pip install python-docx")
    exit(1)

def create_assignment_doc(zip_path, output_docx_path):
    """
    Processes a zip file containing assignment folders and creates a 
    Word document with the code and output images.
    """
    print(f"Starting to process '{zip_path}'...")
    
    # Create a new Word document
    doc = Document()
    
    # Define a 'Code' style for monospaced code blocks
    try:
        code_style = doc.styles['Code']
    except KeyError:
        # If 'Code' style doesn't exist, create it
        code_style = doc.styles.add_style('Code', WD_STYLE_TYPE.PARAGRAPH)
    
    font = code_style.font # type: ignore
    font.name = 'Courier New'
    font.size = Pt(10)
    
    # --- NEW (FOR TIGHTER LINE SPACING) ---
    # Set small line spacing and no space before/after paragraphs
    paragraph_format = code_style.paragraph_format # type: ignore
    paragraph_format.line_spacing = 1.0  # Single spacing
    paragraph_format.space_after = Pt(0)   # No space after
    paragraph_format.space_before = Pt(0)  # No space before
    # --- END NEW ---
    
    # This will hold our organized assignment data
    assignments = {}

    try:
        with zipfile.ZipFile(zip_path, 'r') as zf:
            all_files = zf.namelist()
            
            # 1. Find all C++ files and their matching PNGs
            for file_path in all_files:
                if file_path.endswith('.cpp'):
                    folder = os.path.dirname(file_path)
                    if not folder:
                        continue
                        
                    base_name = os.path.splitext(os.path.basename(file_path))[0]
                    
                    # --- MODIFIED (The / fix from last time) ---
                    # Use forward slash to match zip file's path structure
                    png_path = f"{folder}/{base_name}.png"
                    # --- END MODIFIED ---
                    
                    if png_path in all_files:
                        if folder not in assignments:
                            assignments[folder] = []
                        
                        assignments[folder].append({
                            "base": base_name,
                            "cpp_path": file_path,
                            "png_path": png_path
                        })
                        print(f"Found match: {file_path} and {png_path}")
                    else:
                        print(f"Warning: Found {file_path} but no matching {png_path}")

            # 2. Sort the assignments by the number after "_ass"
            def get_ass_num(folder_name):
                try:
                    num_str = folder_name.split('_ass')[-1].split('/')[0].strip()
                    return int(num_str)
                except (ValueError, IndexError):
                    return -1

            sorted_folders = sorted(assignments.keys(), key=get_ass_num)
            
            # 3. Build the Word document
            for i, folder in enumerate(sorted_folders):
                assignment_number = get_ass_num(folder)
                if assignment_number == -1:
                    doc.add_heading(f"Assignment (Unknown Folder: {folder})", level=1)
                else:
                    doc.add_heading(f"Assignment {assignment_number}", level=1)
                
                files_in_folder = sorted(assignments[folder], key=lambda x: x['base'])
                
                for file_data in files_in_folder:
                    base_name = file_data['base']
                    cpp_path = file_data['cpp_path']
                    png_path = file_data['png_path']
                    
                    # Add File Name
                    doc.add_heading(f"File: {base_name}", level=2)
                    
                    # Add Code
                    doc.add_heading("Code:", level=3)
                    with zf.open(cpp_path) as f:
                        code_content = f.read().decode('utf-8', errors='ignore')
                        
                        # --- NEW (REMOVE EMPTY LINES) ---
                        lines = code_content.splitlines()
                        non_empty_lines = [line for line in lines if line.strip()]
                        cleaned_code_content = "\n".join(non_empty_lines)
                        # --- END NEW ---
                        
                        doc.add_paragraph(cleaned_code_content, style='Code')
                    
                    # Add Image
                    doc.add_heading("Output Image:", level=3)
                    with zf.open(png_path) as f:
                        image_stream = io.BytesIO(f.read())
                        try:
                            doc.add_picture(image_stream, width=Inches(6.0))
                        except Exception as e:
                            doc.add_paragraph(f"[Error: Could not add image {png_path}. {e}]")
                
                if i < len(sorted_folders) - 1:
                    doc.add_page_break()

        # 4. Save the document
        doc.save(output_docx_path)
        print(f"\n✅ Success! Document saved as '{output_docx_path}'")

    except zipfile.BadZipFile:
        print(f"Error: '{zip_path}' is not a valid zip file.")
    except FileNotFoundError:
        print(f"Error: File not found at '{zip_path}'.")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

# --- How to use the script ---
if __name__ == "__main__":
    ZIP_FILE_TO_PROCESS = "my_assignments.zip"
    OUTPUT_WORD_FILE = "Processed_Assignments.docx"

    if os.path.exists(ZIP_FILE_TO_PROCESS):
        create_assignment_doc(ZIP_FILE_TO_PROCESS, OUTPUT_WORD_FILE)
    else:
        print(f"Error: The input file '{ZIP_FILE_TO_PROCESS}' was not found.")
        print("Please make sure it's in the same directory as the script.")