from __future__ import annotations

import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .config import load_settings, resolve_from_project
from .pptx_generator import PowerPointGenerator, PresentationGenerationError


class SmartPPTApp:
    def __init__(self):
        self.settings = load_settings()
        self.generator = PowerPointGenerator(self.settings)
        self.root = tk.Tk()
        self.root.title("SmartPPT Generator")
        self.root.resizable(False, False)
        self.root.geometry("720x250")

        self.template_var = tk.StringVar()
        self.excel_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecione os arquivos e clique em Gerar PowerPoint.")

        self._build_layout()
        self._load_default_template()

    def run(self) -> int:
        self.root.mainloop()
        return 0

    def _build_layout(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.grid(row=0, column=0, sticky="nsew")

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        labels = [
            "Template PowerPoint (.pptx)",
            "Planilha Excel (.xlsx)",
            "Arquivo de saída (.pptx, opcional)",
        ]
        for row, text in enumerate(labels):
            ttk.Label(frame, text=text).grid(row=row * 2, column=0, sticky="w", pady=(0, 4))

        self._build_file_row(
            parent=frame,
            row=1,
            variable=self.template_var,
            browse_command=self._browse_template,
            button_text="Procurar...",
        )
        self._build_file_row(
            parent=frame,
            row=3,
            variable=self.excel_var,
            browse_command=self._browse_excel,
            button_text="Procurar...",
        )
        self._build_file_row(
            parent=frame,
            row=5,
            variable=self.output_var,
            browse_command=self._browse_output,
            button_text="Salvar como...",
        )

        button_row = ttk.Frame(frame)
        button_row.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(14, 10))
        button_row.columnconfigure(0, weight=1)

        generate_button = ttk.Button(
            button_row,
            text="Gerar PowerPoint",
            command=self._generate,
        )
        generate_button.grid(row=0, column=0, sticky="e")

        status_label = ttk.Label(
            frame,
            textvariable=self.status_var,
            foreground="#1f3c88",
            wraplength=670,
            justify="left",
        )
        status_label.grid(row=7, column=0, columnspan=2, sticky="w")

        hint_text = (
            f"Marcadores de imagem: use nomes de shape como "
            f"{self.settings.image_placeholder_prefix}fotocidade no template."
        )
        ttk.Label(frame, text=hint_text, wraplength=670).grid(
            row=8,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(8, 0),
        )

    @staticmethod
    def _build_file_row(parent, row: int, variable, browse_command, button_text: str) -> None:
        entry = ttk.Entry(parent, textvariable=variable, width=78)
        entry.grid(row=row, column=0, sticky="ew", padx=(0, 8), pady=(0, 10))
        button = ttk.Button(parent, text=button_text, command=browse_command)
        button.grid(row=row, column=1, sticky="ew", pady=(0, 10))
        parent.columnconfigure(0, weight=1)

    def _load_default_template(self) -> None:
        default_template = resolve_from_project(self.settings.default_template)
        if default_template.exists():
            self.template_var.set(str(default_template))

    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecione o template PowerPoint",
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if path:
            self.template_var.set(path)

    def _browse_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecione a planilha Excel",
            filetypes=[("Excel", "*.xlsx")],
        )
        if path:
            self.excel_var.set(path)

    def _browse_output(self) -> None:
        initial_dir = str(resolve_from_project(self.settings.default_output_dir))
        path = filedialog.asksaveasfilename(
            title="Escolha o PowerPoint de saída",
            defaultextension=".pptx",
            initialdir=initial_dir,
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if path:
            self.output_var.set(path)

    def _generate(self) -> None:
        template_path = self.template_var.get().strip()
        excel_path = self.excel_var.get().strip()
        output_path = self.output_var.get().strip() or None

        if not template_path:
            self._show_error("Selecione um template PowerPoint.")
            return
        if not excel_path:
            self._show_error("Selecione uma planilha Excel.")
            return

        try:
            result = self.generator.generate(template_path, excel_path, output_path)
        except PresentationGenerationError as exc:
            self._show_error(str(exc))
            return
        except Exception as exc:  # pragma: no cover
            traceback.print_exc()
            self._show_error(f"Erro inesperado: {exc}")
            return

        message = (
            f"PowerPoint gerado com sucesso.\n\n"
            f"Arquivo: {result.output_path}\n"
            f"Slides gerados a partir da planilha: {result.generated_slides}"
        )
        self.status_var.set(f"Sucesso: {result.output_path}")
        messagebox.showinfo("Sucesso", message)

    def _show_error(self, message: str) -> None:
        self.status_var.set(f"Erro: {message}")
        messagebox.showerror("Erro", message)
