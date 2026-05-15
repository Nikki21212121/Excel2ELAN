from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import transcription_extractor_core as converter


class ExtractorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Extractor Excel a ELAN")
        self.root.geometry("760x260")
        self.root.resizable(False, False)

        self.converter = converter

        self.excel_var = tk.StringVar()
        self.audio_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecciona los archivos y pulsa Convertir.")

        self._build_ui()

    def _build_ui(self):
        container = tk.Frame(self.root, padx=16, pady=16)
        container.pack(fill="both", expand=True)

        title = tk.Label(
            container,
            text="Excel -> ELAN (.eaf)",
            font=("Segoe UI", 14, "bold"),
        )
        title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 14))

        self._build_path_row(
            parent=container,
            row=1,
            label="Excel",
            variable=self.excel_var,
            browse_command=self.pick_excel,
        )
        self._build_path_row(
            parent=container,
            row=2,
            label="Audio",
            variable=self.audio_var,
            browse_command=self.pick_audio,
        )
        self._build_path_row(
            parent=container,
            row=3,
            label="Guardar como",
            variable=self.output_var,
            browse_command=self.pick_output,
        )

        help_text = tk.Label(
            container,
            text="El audio es opcional. La salida debe ser un archivo .eaf.",
            font=("Segoe UI", 9),
            fg="#555555",
        )
        help_text.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 14))

        buttons = tk.Frame(container)
        buttons.grid(row=5, column=0, columnspan=3, sticky="e")

        convert_button = tk.Button(
            buttons,
            text="Convertir",
            width=16,
            command=self.convert,
        )
        convert_button.pack(side="right")

        clear_button = tk.Button(
            buttons,
            text="Limpiar",
            width=12,
            command=self.clear_form,
        )
        clear_button.pack(side="right", padx=(0, 8))

        status = tk.Label(
            container,
            textvariable=self.status_var,
            anchor="w",
            justify="left",
            wraplength=700,
            fg="#1f1f1f",
        )
        status.grid(row=6, column=0, columnspan=3, sticky="we", pady=(16, 0))

        container.columnconfigure(1, weight=1)

    def _build_path_row(self, parent, row, label, variable, browse_command):
        tk.Label(parent, text=label, width=12, anchor="w").grid(row=row, column=0, sticky="w", pady=6)
        tk.Entry(parent, textvariable=variable, width=78).grid(row=row, column=1, sticky="we", padx=(0, 8), pady=6)
        tk.Button(parent, text="Buscar...", width=12, command=browse_command).grid(row=row, column=2, sticky="e", pady=6)

    def pick_excel(self):
        path = filedialog.askopenfilename(
            title="Selecciona el Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")],
        )
        if path:
            self.excel_var.set(path)
            if not self.output_var.get():
                self.output_var.set(str(Path(path).with_suffix(".eaf")))

    def pick_audio(self):
        path = filedialog.askopenfilename(
            title="Selecciona el audio",
            filetypes=[
                ("Audio", "*.wav *.mp3 *.flac *.m4a *.aac *.ogg"),
                ("Todos los archivos", "*.*"),
            ],
        )
        if path:
            self.audio_var.set(path)

    def pick_output(self):
        path = filedialog.asksaveasfilename(
            title="Guardar archivo ELAN",
            defaultextension=".eaf",
            filetypes=[("ELAN", "*.eaf")],
        )
        if path:
            self.output_var.set(path)

    def clear_form(self):
        self.excel_var.set("")
        self.audio_var.set("")
        self.output_var.set("")
        self.status_var.set("Selecciona los archivos y pulsa Convertir.")

    def convert(self):
        excel_path = self.excel_var.get().strip()
        audio_path = self.audio_var.get().strip() or None
        output_path = self.output_var.get().strip()

        if not excel_path:
            messagebox.showerror("Falta el Excel", "Selecciona un archivo Excel.")
            return

        if not output_path:
            messagebox.showerror("Falta la salida", "Indica dónde guardar el archivo .eaf.")
            return

        try:
            self.status_var.set("Convirtiendo...")
            self.root.update_idletasks()

            saved_path = self.converter.run_conversion(
                excel_path=excel_path,
                output_eaf_path=output_path,
                audio_path=audio_path,
            )
        except Exception as exc:
            self.status_var.set("Ha ocurrido un error durante la conversión.")
            messagebox.showerror("Error al convertir", str(exc))
            return

        self.status_var.set(f"Conversión completada: {saved_path}")
        messagebox.showinfo("Conversión completada", f"Archivo guardado en:\n{saved_path}")


def main():
    root = tk.Tk()
    app = ExtractorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
