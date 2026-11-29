# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk

from ui_review import ReviewFrame
from ui_add_card import AddCardFrame
from ui_manage import ManageFrame
from ui_search import SearchFrame
from ui_settings import SettingsFrame

class LeitnerApp(tk.Tk):

    def __init__(self):

        super().__init__()

        self.title("LeitnerBox")

        self.geometry("1200x800")

        self.minsize(900,600)

        self.build_ui()

    def build_ui(self):

        top=tk.Frame(self)

        top.pack(fill="x")

        body=tk.Frame(self)

        body.pack(
            fill="both",
            expand=True
        )

        self.body=body

        buttons=[
            ("مرور","review"),
            ("کارت جدید","add"),
            ("مدیریت","manage"),
            ("جستجو","search"),
            ("تنظیمات","settings")
        ]

        self.tabs={}

        for text,key in buttons:

            tk.Button(
                top,
                text=text,
                command=lambda k=key:
                    self.show_tab(k)
            ).pack(
                side="right",
                padx=3,
                pady=3
            )

        self.tabs["review"]=ReviewFrame(body)

        self.tabs["add"]=AddCardFrame(body)

        self.tabs["manage"]=ManageFrame(body)

        self.tabs["search"]=SearchFrame(body)

        self.tabs["settings"]=SettingsFrame(body)

        self.show_tab("review")
    def show_tab(self,key):

        for frame in self.tabs.values():

            frame.pack_forget()

if key=="manage":

    self.tabs["manage"].load_cards()
self.tabs[key].pack(

    fill="both",

    expand=True

)
