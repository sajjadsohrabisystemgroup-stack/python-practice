import csv
def export_csv(cards,path):

    with open(
            path,
            "w",
            newline="",
            encoding="utf-8-sig"
    ) as f:

        writer=csv.writer(f)

        writer.writerow(
            [
                "question",
                "answer",
                "tag",
                "box"
            ]
        )

        for c in cards:

            writer.writerow(

                [

                    c["front"],

                    c["back"],

                    c["tag"],

                    c["box"]

                ]
            )

