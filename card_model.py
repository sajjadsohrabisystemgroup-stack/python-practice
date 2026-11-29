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

        "id":
        f"c{now_ms()}_{random.randint(1000,9999)}",

        "front":front,

        "back":back,

        "tag":tag,

        "links":[],

        "attachments":[],

        "box":1,

        "due":now_ms(),

        "created":now_ms()
    }