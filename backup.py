# -*- coding: utf-8 -*-

import zipfile
import os

from datetime import datetime

from config import DATA_DIR

def create_daily_backup():

    folder=os.path.join(
        DATA_DIR,
        "backups"
    )

    os.makedirs(
        folder,
        exist_ok=True
    )

    today=datetime.now().strftime(
        "%Y_%m_%d"
    )

    target=os.path.join(
        folder,
        f"{today}.zip"
    )

    if os.path.exists(
            target):
        return

    with zipfile.ZipFile(
        target,
        "w"
    ) as z:

        for root,dirs,files in os.walk(
                DATA_DIR):

            for file in files:

                z.write(
                    os.path.join(
                        root,
                        file
                    )
                )


