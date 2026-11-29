def export_txt(
        cards,
        path
):

    with open(
            path,
            "w",
            encoding="utf-8"
    ) as f:

        for card in cards:

            f.write(
                card["front"]
            )

            f.write(
                "\n---\n"
            )

            f.write(
                card["back"]
            )

            f.write(
                "\n\n"
            )
