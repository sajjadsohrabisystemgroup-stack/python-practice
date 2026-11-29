from bs4 import BeautifulSoup

def import_html(path):

    with open(
            path,
            encoding="utf-8"
    ) as f:

        html=f.read()

    soup=BeautifulSoup(
        html,
        "html.parser"
    )

    return soup.get_text()
  