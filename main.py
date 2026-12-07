"""Launch the Cyfix turtlle control panel."""

import tkinter as tk
from tkinter import messagebox

from excel_bot.single_instance import acquire_single_instance


def main() -> None:
    if not acquire_single_instance():
        duplicate_root = tk.Tk()
        duplicate_root.withdraw()
        messagebox.showinfo(
            "Cyfix turtlle is already open",
            "Use the existing Cyfix turtlle dashboard. Only one dashboard can run at a time.",
            parent=duplicate_root,
        )
        duplicate_root.destroy()
        return
    from excel_bot.gui import ExcelBotApp

    root = tk.Tk()
    ExcelBotApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
