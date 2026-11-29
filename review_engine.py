# -*- coding: utf-8 -*-
import time

from config import (
    INTERVALS,
    DAY_MS
)

def answer_correct(card):

    card["box"] = min(
        5,
        card["box"]+1
    )

    card["due"] += (
        INTERVALS[
            card["box"]-1
        ]*DAY_MS
    )

def answer_wrong(card):

    card["box"] = 1

    card["due"] += (
        INTERVALS[0]
        *DAY_MS
    )
def now_ms():

    return int(
        time.time()*1000
    )
