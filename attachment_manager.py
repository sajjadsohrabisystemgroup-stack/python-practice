import os
import shutil

from config import DATA_DIR

ATTACH_DIR = os.path.join(
    DATA_DIR,
    "attachments"
)

os.makedirs(
    ATTACH_DIR,
    exist_ok=True
)


def add_attachment(
    card,
    source_file
):

    name = os.path.basename(
        source_file
    )

    dst = os.path.join(
        ATTACH_DIR,
        name
    )

    shutil.copy2(
        source_file,
        dst
    )

    card[
        "attachments"
    ].append(dst)

def remove_attachment(
    card,
    filepath
):

    card[
        "attachments"
    ] = [

        f

        for f in card[
            "attachments"
        ]

        if f != filepath
    ]

