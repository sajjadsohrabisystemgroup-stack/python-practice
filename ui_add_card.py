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

            text="ثبت کارت"

        ).pack(
            pady=10
        )
