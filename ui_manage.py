# -*- coding: utf-8 -*-
from storage import (
    get_cards,
    delete_card,
    update_card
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
    def edit_selected(self):

    selected = self.tree.selection()

    if not selected:

        return
        card_id = selected[0]

    cards = get_cards()

    target = None

    for card in cards:

        if card["id"] == card_id:

            target = card

            break

    if target is None:

        return
        win = tk.Toplevel(self)

    win.title("ویرایش کارت")

    win.geometry("700x500")
        tk.Label(
        win,
        text="سوال"
    ).pack()

    txt_front = tk.Text(
        win,
        height=6
    )

    txt_front.pack(
        fill="x"
    )

    txt_front.insert(
        "1.0",
        target["front"]
    )
    tk.Label(
        win,
        text="جواب"
    ).pack()

    txt_back = tk.Text(
        win,
        height=6
    )

    txt_back.pack(
        fill="x"
    )

    txt_back.insert(
        "1.0",
        target["back"]
    )
    tk.Label(
        win,
        text="دسته"
    ).pack()

    category = ttk.Entry(win)

    category.pack(
        fill="x"
    )

    category.insert(
        0,
        target["tag"]
    )
    def save_changes():

        target["front"] = txt_front.get(
            "1.0",
            "end"
        ).strip()

        target["back"] = txt_back.get(
            "1.0",
            "end"
        ).strip()

        target["tag"] = category.get()
                update_card(
            card_id,
            target
        )

        self.load_cards()

        win.destroy()
    tk.Button(

        win,

        text="ذخیره تغییرات",

        command=save_changes

    ).pack(
        pady=10
    )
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
        
            text="ویرایش",
        
            command=self.edit_selected
        
        ).pack(
            side="right"
        )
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
