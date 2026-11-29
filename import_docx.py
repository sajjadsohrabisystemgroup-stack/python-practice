from docx import Document

def import_docx(path):

    doc=Document(path)

    return "\n".join(

        p.text

        for p in doc.paragraphs

    )
