import sys
import tkinter as tk
from tkinter import messagebox

# Importar de forma compatible con ejecución empaquetada y como paquete
try:
    import office_to_pdf.cli as cli  # type: ignore
    import office_to_pdf.gui as gui  # type: ignore
except Exception:
    from . import cli, gui  # type: ignore


def main() -> int:
    if len(sys.argv) > 1:
        return cli.main(sys.argv[1:])
    try:
        gui.main()
    except Exception as exc:  # noqa: BLE001
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Error", f"An error occurred while starting the application:\n{exc}")
        except Exception:
            pass
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
