# Import the convert function from the docx2pdf library
from docx2pdf import convert

# Define the input Word document and the output PDF file
word_file = "C:/Users/YourUser/Documents/MyReport.docx"
pdf_file = "C:/Users/YourUser/Documents/MyReport.pdf"

# You can also just specify the input file, and the PDF will be created
# in the same directory with the same name.
# For example: convert("MyReport.docx")

def convert_word_to_pdf(word_file, pdf_file):
    try:
        # Perform the conversion
        print(f"Starting conversion of {word_file}...")
        convert(word_file, pdf_file)
        print(f"Successfully converted to {pdf_file} ✨")

    except Exception as e:
        print(f"An error occurred: {e}")