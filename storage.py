# -*- coding: utf-8 -*-

import json
import os

from config import DATA_DIR

DATA_FILE = os.path.join(
    DATA_DIR,
    "leitner_data.json"
)

def initialize_storage():

    os.makedirs(
        DATA_DIR,
        exist_ok=True
    )

    os.makedirs(
        os.path.join(
            DATA_DIR,
            "attachments"
        ),
        exist_ok=True
    )

    os.makedirs(
        os.path.join(
            DATA_DIR,
            "exports"
        ),
        exist_ok=True
    )

    os.makedirs(
        os.path.join(
            DATA_DIR,
            "backups"
        ),
        exist_ok=True
    )

def load_data():

    if not os.path.exists(
            DATA_FILE):

        return {
            "cards":[]
        }

    with open(
            DATA_FILE,
            "r",
            encoding="utf-8"
    ) as f:

        return json.load(f)
def save_data(data):

    with open(
            DATA_FILE,
            "w",
            encoding="utf-8"
    ) as f:

        json.dump(
            data,
            f,
            ensure_ascii=False,
            indent=4
        )

def get_cards():

    data = load_data()

    return data.get(
        "cards",
        []
    )

def add_card(card):

    data = load_data()

    cards = data.get(
        "cards",
        []
    )

    cards.append(card)

    data["cards"] = cards

    save_data(data)

def delete_card(card_id):

    data = load_data()

    cards = data.get(
        "cards",
        []
    )

    cards = [

        c

        for c in cards

        if c["id"] != card_id

    ]

    data["cards"] = cards

    save_data(data)
def update_card(card_id,new_card):

    data = load_data()

    cards = data.get(
        "cards",
        []
    )

    for i,card in enumerate(cards):

        if card["id"] == card_id:

            cards[i] = new_card

            break

    data["cards"] = cards

    save_data(data)
