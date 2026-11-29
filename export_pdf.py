from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    PageBreak
)

from reportlab.lib.styles import (
    getSampleStyleSheet
)
def export_pdf(cards,path):

    doc=SimpleDocTemplate(path)

    styles=getSampleStyleSheet()

    story=[]

    for card in cards:

        story.append(

            Paragraph(

                card["front"],

                styles["Heading2"]

            )
        )

        story.append(

            Paragraph(

                card["back"],

                styles["BodyText"]

            )
        )

        story.append(
            PageBreak()
        )

    doc.build(story)