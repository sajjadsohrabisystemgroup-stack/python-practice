# -*- coding: utf-8 -*-

import random
import time


def now_ms():

    return int(
        time.time()*1000
    )

def create_card(
    front,
    back,
    tag=""
):

    return {

        "id": generate_id(),

        "front": front,

        "back": back,

        "tag": tag,

        "box": 1,

        "due": now_ms(),

        "created": now_ms(),

        "attachments": [],

        "links": [],

        "font": "Tahoma"
    }
