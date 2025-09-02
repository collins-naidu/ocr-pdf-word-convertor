import os
import sys
try:
    import pytesseract
    from pdf2image import convert_from_path
    from docx import Document
except ImportError:
    print("Error: Required libraries are not installed.")
    print("Please run: pip install pytesseract pdf2image python-docx")
    exit()

# =====================================================================================
# 1. USER CONFIGURATION
# =====================================================================================

# --- Step 1: Set File Paths ---
# Provide the full path to your input PDF file
# Example: pdf_file_path = r"C:\Users\YourUser\Documents\report.pdf"
pdf_file_path = r"C:\path\to\your\input.pdf"

# Provide the path to the folder where you want to save the Word document
# Example: output_folder = r"C:\Users\YourUser\Documents\converted_files"
output_folder = r"C:\path\to\your\output_folder"


# --- Step 2: Windows-Specific Paths (IMPORTANT FOR WINDOWS USERS) ---
# If you are on Windows, you MUST provide the full paths to the Tesseract and Poppler executables.
# On Linux or macOS, these are often found automatically if installed via a package manager.

# Path to the Tesseract executable
# Default installation is often 'C:\Program Files\Tesseract-OCR\tesseract.exe'
tesseract_cmd_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

# Path to the Poppler 'bin' directory
# You need to download Poppler separately for Windows.
# Get it from: https://github.com/oschwartz10612/poppler-windows/releases/
# Example: poppler_bin_path = r"C:\path\to\poppler-23.11.0\library\bin"
poppler_bin_path = r"C:\path\to\your\poppler\bin"

# =====================================================================================


def convert_pdf_to_word(pdf_path, output_dir):
    """
    Converts a PDF file to a Word document using OCR.

    Args:
        pdf_path (str): The full path to the input PDF file.
        output_dir (str): The directory where the output Word document will be saved.
    """
    print(f"Starting conversion for: {pdf_path}")

    # --- Input and Path Validation ---
    # Check if input file exists
    if not os.path.exists(pdf_path):
        print(f"Error: The file '{pdf_path}' does not exist. Please check the 'pdf_file_path' variable.")
        return
    if not pdf_path.lower().endswith('.pdf'):
        print(f"Error: The file '{pdf_path}' is not a PDF.")
        return

    # For Windows, check if the Tesseract and Poppler paths are valid
    if sys.platform == "win32":
        if not os.path.exists(tesseract_cmd_path):
            print(f"Error: Tesseract command path does not exist: '{tesseract_cmd_path}'")
            print("Please update the 'tesseract_cmd_path' variable with the correct path to tesseract.exe.")
            return
        if not os.path.isdir(poppler_bin_path):
            print(f"Error: Poppler 'bin' directory does not exist: '{poppler_bin_path}'")
            print("Please update the 'poppler_bin_path' variable with the correct path.")
            return
        # Set the command path for pytesseract
        pytesseract.pytesseract.tesseract_cmd = tesseract_cmd_path


    # --- Create Output Directory ---
    if not os.path.exists(output_dir):
        print(f"Output folder not found. Creating folder at: {output_dir}")
        os.makedirs(output_dir)

    # --- PDF to Images ---
    print("\nStep 1: Converting PDF pages to images...")
    try:
        if sys.platform == "win32":
            images = convert_from_path(pdf_path, poppler_path=poppler_bin_path)
        else:
            # On Linux/macOS, poppler should be in the system's PATH
            images = convert_from_path(pdf_path)
    except Exception as e:
        print(f"Error converting PDF to images: {e}")
        print("Please ensure 'poppler' is installed and its 'bin' directory is correctly specified in 'poppler_bin_path' for Windows.")
        return

    if not images:
        print("Could not extract any images from the PDF.")
        return

    print(f"Successfully converted {len(images)} page(s) to images.")

    # --- OCR and Text Extraction ---
    print("\nStep 2: Performing OCR on images to extract text...")
    full_text = ""
    for i, image in enumerate(images):
        print(f"  - Processing page {i + 1} of {len(images)}...")
        try:
            text = pytesseract.image_to_string(image)
            full_text += text + "\n\n" # Add a page break feel
        except pytesseract.TesseractNotFoundError:
            print("\nError: Tesseract is not installed or not found.")
            print("Please ensure Tesseract is installed and the 'tesseract_cmd_path' variable is set correctly for Windows.")
            return
        except Exception as e:
            print(f"An error occurred during OCR on page {i + 1}: {e}")
            continue

    print("OCR process completed.")

    # --- Create and Save Word Document ---
    print("\nStep 3: Creating and saving the Word document...")
    document = Document()
    document.add_paragraph(full_text)

    # Construct the output file path
    pdf_filename = os.path.basename(pdf_path)
    word_filename = os.path.splitext(pdf_filename)[0] + ".docx"
    output_path = os.path.join(output_dir, word_filename)

    try:
        document.save(output_path)
        print(f"\nConversion complete!")
        print(f"Successfully saved Word document to: {output_path}")
    except Exception as e:
        print(f"Error saving the Word document: {e}")


def main():
    """
    Main function to run the PDF to Word conversion.
    """
    # Check if the placeholder paths have been changed from their default values
    if "C:\\path\\to\\your\\" in pdf_file_path or "C:\\path\\to\\your\\" in output_folder:
        print("="*60)
        print("!!! CONFIGURATION REQUIRED !!!")
        print("Please open this script and update the following variables:")
        print(f"  - 'pdf_file_path'")
        print(f"  - 'output_folder'")
        if sys.platform == "win32":
            print("Since you appear to be on Windows, also check these paths:")
            print(f"  - 'tesseract_cmd_path'")
            print(f"  - 'poppler_bin_path'")
        print("="*60)
        return

    convert_pdf_to_word(pdf_file_path, output_folder)

if __name__ == "__main__":
    main()
