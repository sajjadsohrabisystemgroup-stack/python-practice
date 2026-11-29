# -*- coding: utf-8 -*-
from tkinter import messagebox

from card_model import create_card

from storage import add_card
import tkinter as tk
from tkinter import ttk
from categories import CATEGORIES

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
