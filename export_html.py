def export_html(cards,path):

    html="""
    <html>
    <body>
    """
    for card in cards:

        html += f"""

        <h2>

        {card['front']}

        </h2>

        <p>

        {card['back']}

        </p>

        <hr>

        """
    html+="</body></html>"
    with open(
            path,
            "w",
            encoding="utf-8"
    ) as f:

        f.write(html)