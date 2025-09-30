from pdf2docx import Converter
import sys
import os
from pathlib import Path

def convert_pdf_to_word(pdf_path, save_path=None):
    """
    Convert a PDF file to Word document
    Args:
        pdf_path: Path to the PDF file
        save_path: Path to save the Word document (optional)
    Returns:
        Path to the converted file
    """
    try:
        # If save path is not provided, create one
        if save_path is None:
            save_path = str(Path(pdf_path).with_suffix('.docx'))
        
        # Convert PDF to Word
        cv = Converter(pdf_path)
        cv.convert(save_path)
        cv.close()
        
        return save_path
    
    except Exception as e:
        print(f"Error converting {pdf_path}: {str(e)}")
        return None

def main():
    if len(sys.argv) < 2:
        print("Usage: python pdf_to_word.py <pdf_file_or_directory>")
        return

    input_path = sys.argv[1]
    
    if os.path.isfile(input_path):
        # Convert single file
        if input_path.lower().endswith('.pdf'):
            result = convert_pdf_to_word(input_path)
            if result:
                print(f"Successfully converted {input_path} to {result}")
    
    elif os.path.isdir(input_path):
        # Convert all PDFs in directory
        for pdf_file in Path(input_path).glob('*.pdf'):
            result = convert_pdf_to_word(str(pdf_file))
            if result:
                print(f"Successfully converted {pdf_file} to {result}")
    
    else:
        print("Error: Invalid path provided")

if __name__ == "__main__":
    main()