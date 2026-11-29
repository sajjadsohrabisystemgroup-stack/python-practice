# -*- coding: utf-8 -*-
from storage import (
    get_cards,
    save_data,
    load_data
)

from review_engine import (
    due_cards,
    answer_correct,
    answer_wrong
)
import tkinter as tk

class ReviewFrame(tk.Frame):

    def __init__(
            self,
            parent
    ):
        super().__init__(parent)

        self.current_card=None

        self.build_ui()

    def build_ui(self):

        tk.Label(
            self,
            text="مرور کارت‌ها",
            font=("Tahoma",16)
        ).pack(
            pady=10
        )

        self.question=tk.Label(

            self,

            text="",

            font=(
                "Tahoma",
                18
            ),

            wraplength=800

        )

        self.question.pack(
            pady=30
        )

        self.answer=tk.Label(

            self,

            text="",

            font=(
                "Tahoma",
                15
            ),

            fg="blue",

            wraplength=800

        )

        self.answer.pack(
            pady=10
        )

        tk.Button(

            self,

            text="نمایش پاسخ",

            command=self.show_answer

        ).pack(
            pady=5
        )

        row=tk.Frame(self)

        row.pack(pady=10)

        tk.Button(

            row,

            text="غلط",

            bg="red",

            fg="white",

            width=15

        ).pack(
            side="right",
            padx=5
        )

        tk.Button(

            row,

            text="درست",

            bg="green",

            fg="white",

            width=15

        ).pack(
            side="right",
            padx=5
        )

    def show_answer(self):

        if self.current_card:

            self.answer.config(

                text=self.current_card["back"]

            )

  
