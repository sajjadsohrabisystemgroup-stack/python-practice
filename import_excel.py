import openpyxl
import csv

from card_model import create_card


def import_xlsx(path):

    cards=[]

    wb=openpyxl.load_workbook(path)

    ws=wb.active

    first=True

    for row in ws.iter_rows(
            values_only=True
    ):

        if first:
            first=False
            continue

        if len(row)<2:
            continue

        cards.append(

            create_card(

                str(row[0]),

                str(row[1]),

                str(row[2] or "")
            )
        )

    return cards

def import_csv(path):

    result=[]

    with open(
            path,
            encoding="utf-8-sig"
    ) as f:

        reader=csv.reader(f)

        next(reader,None)

        for row in reader:

            if len(row)<2:
                continue
              result.append(

                create_card(

                    row[0],

                    row[1],

                    row[2] if len(row)>2 else ""

                )
            )

    return result

