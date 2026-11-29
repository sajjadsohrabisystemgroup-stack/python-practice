# -*- coding: utf-8 -*-

from config import INTERVALS
from config import DAY_MS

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
