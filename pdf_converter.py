import os
try:
    import pytesseract
    from pdf2image import convert_from_path
    from docx import Document
except ImportError:
    print("Error: Required libraries are not installed.")
    print("Please run: pip install pytesseract pdf2image python-docx")
    exit()

# 1. VARIABLES - SET YOUR FILE PATHS HERE
# ==========================================
# Provide the full path to your input PDF file
# For example: pdf_file_path = "/home/user/documents/report.pdf"
pdf_file_path = "path/to/your/input.pdf"

# Provide the path to the folder where you want to save the Word document
# For example: output_folder = "/home/user/documents/converted"
output_folder = "path/to/your/output_folder"
# ==========================================

def convert_pdf_to_word(pdf_path, output_dir):
    """
    Converts a PDF file to a Word document using OCR.

    Args:
        pdf_path (str): The full path to the input PDF file.
        output_dir (str): The directory where the output Word document will be saved.
    """
    print(f"Starting conversion for: {pdf_path}")

    # --- Input Validation ---
    if not os.path.exists(pdf_path):
        print(f"Error: The file '{pdf_path}' does not exist. Please check the 'pdf_file_path' variable.")
        return

    if not pdf_path.lower().endswith('.pdf'):
        print(f"Error: The file '{pdf_path}' is not a PDF.")
        return

    # --- Create Output Directory ---
    if not os.path.exists(output_dir):
        print(f"Output folder not found. Creating folder at: {output_dir}")
        os.makedirs(output_dir)

    # --- PDF to Images ---
    print("\nStep 1: Converting PDF pages to images...")
    try:
        # The poppler_path might be needed on Windows systems.
        # On Linux, poppler-utils should be in the system's PATH.
        images = convert_from_path(pdf_path)
    except Exception as e:
        print(f"Error converting PDF to images: {e}")
        print("Please ensure 'poppler-utils' is installed.")
        print("On Debian/Ubuntu: sudo apt-get install poppler-utils")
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
            # The 'tesseract_cmd' might be needed on Windows.
            # On Linux, it should be in the system's PATH if installed correctly.
            # pytesseract.pytesseract.tesseract_cmd = r'/usr/bin/tesseract'
            text = pytesseract.image_to_string(image)
            full_text += text + "\n\n" # Add a page break feel
        except pytesseract.TesseractNotFoundError:
            print("\nError: Tesseract is not installed or not in your system's PATH.")
            print("Please install the Tesseract OCR engine.")
            print("On Debian/Ubuntu: sudo apt-get install tesseract-ocr")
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
    if "path/to/your/" in pdf_file_path or "path/to/your/" in output_folder:
        print("="*60)
        print("!!! CONFIGURATION REQUIRED !!!")
        print("Please open the script 'pdf_converter.py' and update the")
        print("'pdf_file_path' and 'output_folder' variables with the")
        print("correct paths for your files.")
        print("="*60)
        return

    convert_pdf_to_word(pdf_file_path, output_folder)

if __name__ == "__main__":
    main()
