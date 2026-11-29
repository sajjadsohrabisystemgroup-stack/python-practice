# -*- coding: utf-8 -*-

import tkinter as tk

class SearchFrame(tk.Frame):

    def __init__(
            self,
            parent
    ):

        super().__init__(parent)

        self.build_ui()

    def build_ui(self):

        tk.Label(

            self,

            text="جستجو"

        ).pack(
            pady=10
        )

        self.keyword=tk.Entry(

            self

        )

        self.keyword.pack(

            fill="x",

            padx=20

        )

        tk.Button(

            self,

            text="جستجو"

        ).pack(
            pady=10
        )

        self.result=tk.Listbox(

            self

        )

        self.result.pack(

            fill="both",

            expand=True,

            padx=15,

            pady=15

        )