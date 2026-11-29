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
      
