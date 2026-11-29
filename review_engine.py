# -*- coding: utf-8 -*-
import time

from config import (
    INTERVALS,
    DAY_MS
)

def answer_correct(card):

    card["box"] = min(

        5,

        card["box"] + 1

    )
        next_days = INTERVALS[
        card["box"] - 1
    ]
    card["due"] = (

        now_ms()

        +

        next_days * DAY_MS

    )

def answer_wrong(card):

    card["box"] = 1
    card["due"] = (

        now_ms()

        +

        INTERVALS[0]

        *

        DAY_MS

    )



def now_ms():

    return int(
        time.time()*1000
    )
def due_cards(cards):

    t = now_ms()

    return [

        c

        for c in cards

        if c["due"] <= t

    ]
