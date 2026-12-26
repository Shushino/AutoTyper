"""Double-click to start Studio using the installed Python interpreter."""
import sys
from pathlib import Path
import tkinter.messagebox as messagebox

if sys.argv[1:2] == ["--dry-run"]:
    # A windowless executable has no reliable stdout. Return an exit status.
    from autotype.gui import check_files
    sys.exit(check_files([Path(arg) for arg in sys.argv[2:]]))

try:
    from autotype.gui import main
    main(sys.argv[1:])
except Exception as exc:
    messagebox.showerror("AutoTyper Studio", f"Could not start Studio.\n\n{exc}")
    sys.exit(1)
