# -*- coding: utf-8 -*-
self.review_cards = []

self.index = 0
self.load_session()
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
            
                width=15,
            
                command=self.mark_wrong
            
            ).pack(
                side="right"
            )

            tk.Button(
            
                row,
            
                text="درست",
            
                bg="green",
            
                fg="white",
            
                width=15,
            
                command=self.mark_correct
            
            ).pack(
                side="right"
            )
    def load_session(self):
    
        cards = get_cards()
    
        self.review_cards = due_cards(
            cards
        )
    
        self.index = 0
    
        self.show_current()
    def show_current(self):
    
        if not self.review_cards:
    
            self.question.config(
    
                text="هیچ کارت آماده مروری وجود ندارد"
    
            )
    
            self.answer.config(
                text=""
            )
    
            return
                        if self.index >= len(
                    self.review_cards
            ):
        
                self.question.config(
        
                    text="جلسه مرور تمام شد"
        
                )
        
                self.answer.config(
                    text=""
                )
        
                return
                                card = self.review_cards[
                    self.index
                ]
            
                self.current_card = card
            
                self.question.config(
            
                    text=card["front"]
            
                )
            
                self.answer.config(
                    text=""
                )
    def save_card_change(self):

    data = load_data()

    cards = data["cards"]
        for i,c in enumerate(cards):

        if c["id"] == self.current_card["id"]:

            cards[i] = self.current_card

            break
                save_data(data)
    def mark_correct(self):
    
        if not self.current_card:
    
            return
    
        answer_correct(
            self.current_card
        )
    
        self.save_card_change()
    
        self.index += 1
    
        self.show_current()
    def mark_wrong(self):
        
            if not self.current_card:
        
                return
        
            answer_wrong(
                self.current_card
            )
        
            self.save_card_change()
        
            self.index += 1
        
            self.show_current()
    def show_answer(self):
    
        if not self.current_card:
    
            return
    
        self.answer.config(
    
            text=self.current_card["back"]
    
        )

  
