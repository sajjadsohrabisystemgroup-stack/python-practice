# -*- coding: utf-8 -*-
from storage import (
    get_cards,
    delete_card
)

from tkinter import messagebox
import tkinter as tk
from tkinter import ttk

class ManageFrame(tk.Frame):

    def __init__(
        self,
        parent
    ):

        super().__init__(parent)

        self.build_ui()

        self.load_cards()

    def build_ui(self):

        tk.Label(

            self,

            text="مدیریت کارت‌ها",

            font=("Tahoma",14)

        ).pack(
            pady=10
        )

        columns=(

            "question",

            "box",

            "category"

        )

        self.tree=ttk.Treeview(

            self,

            columns=columns,

            show="headings"

        )

        self.tree.heading(
            "question",
            text="سوال"
        )

        self.tree.heading(
            "box",
            text="جعبه"
        )

        self.tree.heading(
            "category",
            text="دسته"
        )

        self.tree.pack(
            fill="both",
            expand=True
        )

        buttons=tk.Frame(self)

        buttons.pack()

        tk.Button(
            buttons,
            text="ویرایش"
        ).pack(side="right")
        tk.Button(
        
            buttons,
        
            text="حذف",
        
            command=self.remove_selected
        
        ).pack(
            side="right"
        )
  def remove_selected(self):

    selected = self.tree.selection()

    if not selected:

        return
            answer = messagebox.askyesno(

        "حذف",

        "کارت حذف شود؟"

    )

    if not answer:

        return
    for item in selected:

        delete_card(item)

    self.load_cards()

  def load_cards(self):

    for item in self.tree.get_children():

        self.tree.delete(item)

    cards = get_cards()
    for card in cards:

        self.tree.insert(

            "",

            "end",

            iid=card["id"],

            values=(

                card["front"],

                card["box"],

                card["tag"]

            )

        )
