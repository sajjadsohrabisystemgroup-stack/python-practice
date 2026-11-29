# -*- coding: utf-8 -*-

from storage import (
    initialize_storage
)

from backup import (
    create_daily_backup
)

from ui_main import (
    LeitnerApp
)

def main():

    initialize_storage()

    create_daily_backup()

    app=LeitnerApp()

    app.mainloop()


if __name__=="__main__":

    main()