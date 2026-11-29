import openpyxl

def export_xlsx(
        cards,
        path
):

    wb=openpyxl.Workbook()

    ws=wb.active

    ws.append(

        [
            "Front",
            "Back",
            "Tag",
            "Box"
        ]

    )

    for card in cards:

        ws.append(

            [
                card["front"],
                card["back"],
                card["tag"],
                card["box"]
            ]

        )

    wb.save(path)