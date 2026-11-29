# -*- coding: utf-8 -*-

import os

from import_txt import import_txt
from import_docx import import_docx
from import_pdf import import_pdf
from import_html import import_html
from import_image import import_image

from card_model import create_card


def text_to_cards(text):

    cards=[]

    blocks=text.split("\n\n")

    for block in blocks:

        if "---" not in block:
            continue

        front,back=block.split(
            "---",
            1
        )

        front=front.strip()
        back=back.strip()

        if not front:
            continue

        if not back:
            continue

        cards.append(
            create_card(
                front,
                back
            )
        )

    return cards

def import_txt_cards(path):

    txt=import_txt(path)

    return text_to_cards(txt)

def import_docx_cards(path):

    txt=import_docx(path)

    return text_to_cards(txt)

def import_pdf_cards(path):

    txt=import_pdf(path)

    return text_to_cards(txt)
def import_html_cards(path):

    txt=import_html(path)

    return text_to_cards(txt)
def import_image_cards(path):

    txt=import_image(path)

    return text_to_cards(txt)
