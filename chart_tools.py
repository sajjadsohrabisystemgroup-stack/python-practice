import matplotlib.pyplot as plt

def create_progress_chart(
    stats
):

      labels=[

        "1",

        "2",

        "3",

        "4",

        "5"

    ]
      values=[

        stats["box1"],

        stats["box2"],

        stats["box3"],

        stats["box4"],

        stats["box5"]

    ]

      plt.figure(
        figsize=(7,4)
    )

    plt.bar(
        labels,
        values
    )

    plt.title(
        "Leitner Progress"
    )
    plt.savefig(
        "progress.png"
    )

    plt.close()
