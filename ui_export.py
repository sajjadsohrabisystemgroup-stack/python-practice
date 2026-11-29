import tkinter as tk

from tkinter import filedialog
from storage import get_cards
from export_txt import export_txt
from export_excel import export_xlsx
from export_csv import export_csv
from export_docx import export_docx
from export_html import export_html
from export_pdf import export_pdf

class ExportFrame(tk.Frame):

    def __init__(
        self,
        parent
    ):

        super().__init__(parent)

        self.build_ui()

    def build_ui(self):

        tk.Button(

            self,

            text="TXT",

            command=self.export_txt_file

        ).pack(fill="x")

        tk.Button(

            self,

            text="CSV",

            command=self.export_csv_file

        ).pack(fill="x")

        tk.Button(

            self,

            text="XLSX",

            command=self.export_xlsx_file

        ).pack(fill="x")

        tk.Button(

            self,

            text="DOCX",

            command=self.export_docx_file

        ).pack(fill="x")

        tk.Button(

            self,

            text="HTML",

            command=self.export_html_file

        ).pack(fill="x")

        tk.Button(

            self,

            text="PDF",

            command=self.export_pdf_file

        ).pack(fill="x")

