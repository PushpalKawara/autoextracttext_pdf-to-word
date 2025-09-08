import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from docx.shared import Inches
import fitz # PyMuPDF
import pytesseract
from PIL import Image
import os

# Set the path to the Tesseract executable
# NOTE: This path is specific to your machine. You may need to change it.
pytesseract.pytesseract.tesseract_cmd = r'C:\Users\hp\AppData\Local\Programs\Tesseract-OCR\tesseract.exe'

class PDFTextExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF Text Extraction Tool")
        self.pdf_path = None
        self.extracted_text = ""

        # GUI Components
        self.create_widgets()

    def create_widgets(self):
        # Frame for buttons
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)

        # Upload Button
        upload_btn = tk.Button(button_frame, text="Upload PDF", command=self.upload_pdf)
        upload_btn.pack(side=tk.LEFT, padx=10)

        # Save Button
        save_btn = tk.Button(button_frame, text="Save as Word", command=self.save_as_word)
        save_btn.pack(side=tk.LEFT, padx=10)

        # Preview Text Area
        self.text_area = scrolledtext.ScrolledText(self.root, wrap=tk.WORD, state=tk.DISABLED, font=("Arial", 12))
        self.text_area.pack(expand=True, fill="both", padx=10, pady=10)

    def upload_pdf(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("PDF files", "*.pdf")]
        )
        if file_path:
            self.pdf_path = file_path
            self.extracted_text = ""  # Reset text
            self.text_area.config(state=tk.NORMAL)
            self.text_area.delete(1.0, tk.END)
            self.text_area.insert(tk.END, "Extracting text... Please wait.")
            self.text_area.config(state=tk.DISABLED)
            self.root.update()

            try:
                self.extracted_text = self.extract_text_from_pdf()
                self.display_text()
                messagebox.showinfo("Success", "Text extracted successfully!")
            except Exception as e:
                messagebox.showerror("Error", f"An error occurred: {e}")
                self.extracted_text = ""
                self.text_area.config(state=tk.NORMAL)
                self.text_area.delete(1.0, tk.END)
                self.text_area.config(state=tk.DISABLED)

    def extract_text_from_pdf(self):
        full_text = []
        try:
            pdf_document = fitz.open(self.pdf_path)
            # Use PSM 4 for multi-column text if needed, but PSM 3 is generally good.
            tesseract_config = '--psm 3'

            for page_num in range(len(pdf_document)):
                page = pdf_document.load_page(page_num)
                pix = page.get_pixmap(dpi=300)
                image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                page_text = pytesseract.image_to_string(image, config=tesseract_config)
                full_text.append(page_text)

            pdf_document.close()
            return "\n".join(full_text)
        except Exception as e:
            raise Exception(f"Failed to extract text. Make sure Tesseract is installed and the path is correct.\nError: {e}")

    def display_text(self):
        self.text_area.config(state=tk.NORMAL)
        self.text_area.delete(1.0, tk.END)
        self.text_area.insert(tk.END, self.extracted_text)
        self.text_area.config(state=tk.DISABLED)

    def save_as_word(self):
        if not self.extracted_text:
            messagebox.showwarning("No Text", "Please extract text from a PDF first.")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")]
        )
        if save_path:
            try:
                doc = Document()
                lines = self.extracted_text.split('\n')
                current_paragraph_lines = []

                # Join lines to form paragraphs based on empty lines
                for line in lines:
                    line = line.strip()
                    if not line:
                        # End of a paragraph, process the joined lines
                        if current_paragraph_lines:
                            paragraph_text = ' '.join(current_paragraph_lines)
                            paragraph = doc.add_paragraph(paragraph_text)
                            self._apply_formatting(paragraph)
                            current_paragraph_lines = [] # Reset for next paragraph
                    else:
                        # Add line to the current paragraph
                        current_paragraph_lines.append(line)

                # Process the very last paragraph if it's not followed by an empty line
                if current_paragraph_lines:
                    paragraph_text = ' '.join(current_paragraph_lines)
                    paragraph = doc.add_paragraph(paragraph_text)
                    self._apply_formatting(paragraph)

                doc.save(save_path)
                messagebox.showinfo("Success", f"Document successfully saved to {save_path}!")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save Word document: {e}")

    def _apply_formatting(self, paragraph):
        """
        Applies formatting to a single paragraph.
        This function implements the new formatting logic.
        """
        line = paragraph.text

        # Heuristics for formatting based on the user's images
        is_heading = False
        if ("DESCRIBING 16 HABITS OF MIND" in line.upper() and len(line.split()) < 10) or \
           ("BY" in line.upper() and len(line.split()) < 5) or \
           (len(line.split()) < 10 and line.isupper()) or \
           ("HABITS OF MIND ATTEND TO" in line.upper()):
            is_heading = True

        if is_heading:
            # Heading: Bold, 14pt font, and centered
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(14)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif line.startswith(('•', '—', '-')):
            # Bullet point: 12pt font and justified with indentation
            for run in paragraph.runs:
                run.font.size = Pt(12)
            paragraph.paragraph_format.left_indent = Inches(0.5)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        else:
            # Regular paragraph: 12pt font and fully justified
            for run in paragraph.runs:
                run.font.size = Pt(12)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


# Run the application
if __name__ == "__main__":
    root = tk.Tk()
    app = PDFTextExtractorApp(root)
    root.mainloop()
