"""Double-click to start Studio using the installed Python interpreter."""
import tkinter.messagebox as messagebox

try:
    from autotype.gui import main
    main()
except Exception as exc:
    messagebox.showerror("AutoTyper Studio", f"Could not start Studio.\n\n{exc}\n\n"
                         "From the project folder, run python -m pip install -e .")
