# -*- coding: utf-8 -*-

def import_txt(path):

    with open(
            path,
            "r",
            encoding="utf-8"
    ) as f:

        return f.read()