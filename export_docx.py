from docx import Document

def export_docx(cards,path):

    doc=Document()
    for card in cards:

        doc.add_heading(
            card["front"],
            level=2
        )

        doc.add_paragraph(
            card["back"]
        )

        doc.add_page_break()
    doc.save(path)