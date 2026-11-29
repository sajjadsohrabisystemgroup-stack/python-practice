# -*- coding: utf-8 -*-
from tkinter import messagebox

from card_model import create_card
from tkinter import filedialog
from storage import add_card
import tkinter as tk
from tkinter import ttk
from categories import CATEGORIES
from tkinter import filedialog

from smart_import import *

from storage import (
    load_data,
    save_data
)
class AddCardFrame(tk.Frame):

    def __init__(
            self,
            parent
    ):

        super().__init__(parent)

        self.build_ui()

def build_ui(self):

    tk.Label(

        self,

        text="سوال"

    ).pack()

    self.front=tk.Text(

        self,

        height=5

    )

    self.front.pack(
        fill="x",
        padx=10
    )

    tk.Label(

        self,

        text="جواب"

    ).pack()

    self.back=tk.Text(

        self,

        height=5

    )

    self.back.pack(
        fill="x",
        padx=10
    )

    self.category=ttk.Combobox(

        self,

        values=CATEGORIES

    )

    self.category.pack(
        fill="x",
        padx=10,
        pady=5
    )

    tk.Button(

        self,

        text="انتخاب فایل"

    ).pack(
        pady=5
    )

    tk.Button(
    
        self,
    
        text="ثبت کارت",
    
        command=self.save_card
    
    ).pack(
        pady=10
    )
    tk.Button(
    
        self,
    
        text="افزودن پیوست",
    
        command=self.add_attachment
    
    ).pack()   
             self.pending_files=[]   
    tk.Button(
    
        self,
    
        text="ایمپورت هوشمند",
    
        command=self.smart_import
    
    ).pack(
        pady=5
    )
def smart_import(self):

    path=filedialog.askopenfilename()

    if not path:

        return
    ext=os.path.splitext(
        path
    )[1].lower()
    cards=[]
    if ext==".txt":

        cards=import_txt_cards(
            path
        )
    elif ext==".docx":

        cards=import_docx_cards(
            path
        )
    elif ext==".pdf":

        cards=import_pdf_cards(
            path
        )
    elif ext in (
        ".html",
        ".htm"
    ):

        cards=import_html_cards(
            path
        )
    elif ext in (
        ".png",
        ".jpg",
        ".jpeg",
        ".bmp",
        ".gif",
        ".webp"
    ):

        cards=import_image_cards(
            path
        )
    elif ext==".xlsx":

        from import_excel import import_xlsx

        cards=import_xlsx(path)
    elif ext==".csv":

        from import_excel import import_csv

        cards=import_csv(path)
    data=load_data()

    data["cards"].extend(cards)

    save_data(data)

def add_attachment(self):

    files = filedialog.askopenfilenames()

    self.pending_files.extend(
        files
    )


def save_card(self):

    front = self.front.get(
        "1.0",
        "end"
    ).strip()

    back = self.back.get(
        "1.0",
        "end"
    ).strip()

    tag = self.category.get()
    if not front:

        messagebox.showwarning(
            "خطا",
            "سوال وارد نشده"
        )

    return
    if not back:

    messagebox.showwarning(
        "خطا",
        "جواب وارد نشده"
    )

    return

    card = create_card(

        front,

        back,

        tag

    )

    add_card(card)

    self.front.delete(
        "1.0",
        "end"
    )

    self.back.delete(
        "1.0",
        "end"
    )

    self.category.set("")
    messagebox.showinfo(
        "ثبت شد",
        "کارت ذخیره شد"
    )
card["attachments"] = list(
    self.pending_files
)
