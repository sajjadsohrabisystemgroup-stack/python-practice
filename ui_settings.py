# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk
import os

def get_fonts():

    path=r"C:\Windows\Fonts"

    result=[]

    if os.path.exists(path):

        for f in os.listdir(path):

            if f.lower().endswith(".ttf"):

                result.append(f)

    return sorted(result)

class SettingsFrame(tk.Frame):

    def __init__(
            self,
            parent
    ):

        super().__init__(parent)

        self.build_ui()

    def build_ui(self):

        tk.Label(

            self,

            text="تنظیمات",

            font=("Tahoma",14)

        ).pack(
            pady=15
        )

        tk.Label(

            self,

            text="فونت"

        ).pack()

        self.fonts=ttk.Combobox(

            self,

            values=get_fonts()

        )

        self.fonts.pack(

            fill="x",

            padx=30
        )

        tk.Label(

            self,

            text="پوشه داده"

        ).pack(
            pady=10
        )

        self.folder=tk.Entry(

            self

        )

        self.folder.pack(

            fill="x",

            padx=30
        )

        tk.Button(

            self,

            text="ذخیره تنظیمات"

        ).pack(
            pady=15
        )
      