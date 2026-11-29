import pdfplumber

def import_pdf(path):

    texts=[]

    with pdfplumber.open(path) as pdf:

        for page in pdf.pages:

            t=page.extract_text()

            if t:

                texts.append(t)

    return "\n".join(texts)
  