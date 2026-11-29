def card_statistics(
    cards
):

    total=len(cards)

    box1=len([
        c
        for c in cards
        if c["box"]==1
    ])

    box2=len([
        c
        for c in cards
        if c["box"]==2
    ])

    box3=len([
        c
        for c in cards
        if c["box"]==3
    ])

    box4=len([
        c
        for c in cards
        if c["box"]==4
    ])

    box5=len([
        c
        for c in cards
        if c["box"]==5
    ])

    mastered=len([
        c
        for c in cards
        if c["box"]==5
    ])
      return 
{

        "total":total,

        "mastered":mastered,

        "box1":box1,

        "box2":box2,

        "box3":box3,

        "box4":box4,

        "box5":box5
    }
