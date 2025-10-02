import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .converter import convert_file_to_pdf, is_office_file, ConversionError


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Office to PDF")
        self.geometry("640x420")

        self.selected_files: list[str] = []

        self._build_ui()

    def _build_ui(self) -> None:
        frm = ttk.Frame(self, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)

        btn_add_files = ttk.Button(btns, text="Add files", command=self.add_files)
        btn_add_files.pack(side=tk.LEFT)

        btn_add_dir = ttk.Button(btns, text="Add folder", command=self.add_directory)
        btn_add_dir.pack(side=tk.LEFT, padx=8)

        btn_clear = ttk.Button(btns, text="Clear list", command=self.clear_list)
        btn_clear.pack(side=tk.LEFT)

        self.var_outdir = tk.StringVar()
        out_row = ttk.Frame(frm)
        out_row.pack(fill=tk.X, pady=8)
        
        lbl_out = ttk.Label(out_row, text="Output:")
        lbl_out.pack(side=tk.LEFT)

        ent_out = ttk.Entry(out_row, textvariable=self.var_outdir)
        ent_out.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8)

        btn_out = ttk.Button(out_row, text="Browse…", command=self.choose_outdir)
        btn_out.pack(side=tk.LEFT)

        self.lst = tk.Listbox(frm, height=12)
        self.lst.pack(fill=tk.BOTH, expand=True)

        self.progress = ttk.Progressbar(frm, mode="determinate")
        self.progress.pack(fill=tk.X, pady=8)

        self.var_overwrite = tk.BooleanVar(value=False)
        chk_overwrite = ttk.Checkbutton(frm, text="Overwrite existing PDFs", variable=self.var_overwrite)
        chk_overwrite.pack(anchor=tk.W)

        btn_convert = ttk.Button(frm, text="Convert", command=self.convert_async)
        btn_convert.pack(anchor=tk.E, pady=4)

    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(title="Select Office files")
        for p in paths:
            if is_office_file(p) and p not in self.selected_files:
                self.selected_files.append(p)
                self.lst.insert(tk.END, p)

    def add_directory(self) -> None:
        dirname = filedialog.askdirectory(title="Select folder")
        if not dirname:
            return
        for root, _dirs, files in os.walk(dirname):
            for name in files:
                fp = os.path.join(root, name)
                if is_office_file(fp) and fp not in self.selected_files:
                    self.selected_files.append(fp)
                    self.lst.insert(tk.END, fp)

    def clear_list(self) -> None:
        self.selected_files.clear()
        self.lst.delete(0, tk.END)

    def choose_outdir(self) -> None:
        d = filedialog.askdirectory(title="Select output folder")
        if d:
            self.var_outdir.set(d)

    def convert_async(self) -> None:
        threading.Thread(target=self.convert_now, daemon=True).start()

    def convert_now(self) -> None:
        files = list(self.selected_files)
        if not files:
            messagebox.showwarning("No files", "Add files or folders first.")
            return

        self.progress.configure(maximum=len(files), value=0)
        errors: list[str] = []
        for idx, src in enumerate(files, start=1):
            try:
                outdir = self.var_outdir.get().strip() or None
                if outdir:
                    base = os.path.splitext(os.path.basename(src))[0]
                    out = os.path.join(outdir, base + ".pdf")
                    convert_file_to_pdf(src, out, overwrite=self.var_overwrite.get())
                else:
                    convert_file_to_pdf(src, None, overwrite=self.var_overwrite.get())
            except FileExistsError as exc:
                errors.append(f"Exists: {exc}")
            except ConversionError as exc:
                errors.append(str(exc))
            except Exception as exc:  # noqa: BLE001
                errors.append(f"Unexpected error: {exc}")
            finally:
                self.progress.configure(value=idx)

        if errors:
            messagebox.showerror("Completed with errors", "\n".join(errors))
        else:
            messagebox.showinfo("Completed", "Conversion finished successfully")


def main() -> None:  # pragma: no cover
    app = App()
    app.mainloop()


if __name__ == "__main__":  # pragma: no cover
    main()
