"""What InvoiceGenerator.exe runs: the app, or, with --check FOLDER, a quick try-out of the packed program.

The release workflow runs the check before it publishes, because a packed program can miss a file
that is there when the same code runs from its folder.
"""

import sys
import traceback
from pathlib import Path


def check(folder: Path) -> None:
    import tkinter as tk

    from invoice_generator import cli, gui

    cli.main(["create", str(gui.SAMPLE_DIR / "orders.csv"), "-c", str(gui.SAMPLE_DIR / "company.json"),
              "-o", str(folder), "--merge"])
    if not list(folder.glob("INV-*.pdf")) or not list(folder.glob("INV-*.docx")):
        raise RuntimeError("no Word and PDF invoices were made from the sample orders")
    root = tk.Tk()
    gui.App(root)
    root.update()
    root.destroy()



def main() -> int:
    if sys.argv[1:2] != ["--check"]:
        from invoice_generator.gui import main as start

        start()
        return 0
    folder = Path(sys.argv[2])
    folder.mkdir(parents=True, exist_ok=True)
    try:
        check(folder)
    except BaseException:  # a packed window has no console, so the reason goes to a file
        (folder / "error.txt").write_text(traceback.format_exc(), encoding="utf-8")
        return 1
    (folder / "ok.txt").write_text("ok", encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
