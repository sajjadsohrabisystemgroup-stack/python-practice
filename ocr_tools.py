# -*- coding: utf-8 -*-

import pytesseract

from PIL import Image

def image_to_text(path):

    return pytesseract.image_to_string(

        Image.open(path),

        lang="fas+eng"

    )
