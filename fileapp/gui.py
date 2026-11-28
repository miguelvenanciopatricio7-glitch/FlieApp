"""Interface gráfica do FileApp (tkinter, incluído no Python para Windows)."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import __version__
from .core import compare_documents, convert_to_pdf, extract_text, save_text

DOCX_TYPES = [("Documentos do Word", "*.docx"), ("Todos os arquivos", "*.*")]


def _ask_docx(title):
    return filedialog.askopenfilename(title=title, filetypes=DOCX_TYPES)


def _suggest(path, suffix, ext):
    base = os.path.splitext(os.path.basename(path))[0] if path else "arquivo"
    return f"{base}{suffix}{ext}"


class FileRow(ttk.Frame):
    """Linha com rótulo, campo do caminho e botão Procurar."""

    def __init__(self, master, label, title):
        super().__init__(master)
        self.title = title
        self.var = tk.StringVar()
        ttk.Label(self, text=label, width=22).pack(side="left")
        ttk.Entry(self, textvariable=self.var).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(self, text="Procurar...", command=self.browse).pack(side="left")

    def browse(self):
        path = _ask_docx(self.title)
        if path:
            self.var.set(path)

    def get(self):
        return self.var.get().strip().strip('"')


class FileAppWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"FileApp {__version__}")
        self.geometry("720x460")
        self.minsize(600, 420)
        self._buttons = []
        try:
            style = ttk.Style(self)
            if "vista" in style.theme_names():
                style.theme_use("vista")
        except tk.TclError:
            pass

        header = ttk.Frame(self, padding=(16, 14, 16, 4))
        header.pack(fill="x")
        ttk.Label(header, text="FileApp", font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(header, text="Ferramentas para documentos do Word (.docx)").pack(anchor="w")

        nb = ttk.Notebook(self, padding=8)
        nb.pack(fill="both", expand=True, padx=8)
        nb.add(self._compare_tab(nb), text="  Comparar documentos  ")
        nb.add(self._pdf_tab(nb), text="  Converter em PDF  ")
        nb.add(self._text_tab(nb), text="  Extrair texto  ")

        self.status = tk.StringVar(value="Pronto.")
        bar = ttk.Frame(self, padding=(16, 4, 16, 10))
        bar.pack(fill="x")
        self.progress = ttk.Progressbar(bar, mode="indeterminate", length=120)
        self.progress.pack(side="right")
        ttk.Label(bar, textvariable=self.status).pack(side="left")

    # -- abas ---------------------------------------------------------------
    def _tab(self, nb, description):
        frame = ttk.Frame(nb, padding=16)
        ttk.Label(frame, text=description, wraplength=640, justify="left").pack(anchor="w", pady=(0, 14))
        return frame

    def _action(self, frame, text, command):
        btn = ttk.Button(frame, text=text, command=command)
        btn.pack(anchor="e", pady=(18, 0), ipadx=10, ipady=3)
        self._buttons.append(btn)
        return btn

    def _compare_tab(self, nb):
        f = self._tab(nb, "Compare duas versões de um documento. O FileApp gera um relatório em "
                          "TXT com os parágrafos alterados, adicionados e removidos.")
        self.cmp_a = FileRow(f, "Documento original (A):", "Escolha o documento original")
        self.cmp_a.pack(fill="x", pady=4)
        self.cmp_b = FileRow(f, "Documento novo (B):", "Escolha o documento novo")
        self.cmp_b.pack(fill="x", pady=4)
        self._action(f, "Comparar e salvar relatório...", self.do_compare)
        return f

    def _pdf_tab(self, nb):
        f = self._tab(nb, "Crie um arquivo PDF a partir de um documento DOCX. Se o Microsoft Word "
                          "estiver instalado, ele é usado para manter o layout idêntico; senão, o "
                          "FileApp faz a conversão sozinho.")
        self.pdf_src = FileRow(f, "Documento DOCX:", "Escolha o documento")
        self.pdf_src.pack(fill="x", pady=4)
        self.pdf_word = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="Usar o Microsoft Word quando estiver instalado",
                        variable=self.pdf_word).pack(anchor="w", pady=(8, 0))
        self._action(f, "Converter e salvar PDF...", self.do_pdf)
        return f

    def _text_tab(self, nb):
        f = self._tab(nb, "Extraia todo o texto de um documento DOCX, sem formatação, para um "
                          "arquivo TXT.")
        self.txt_src = FileRow(f, "Documento DOCX:", "Escolha o documento")
        self.txt_src.pack(fill="x", pady=4)
        self.txt_hf = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Incluir cabeçalho e rodapé",
                        variable=self.txt_hf).pack(anchor="w", pady=(8, 0))
        self._action(f, "Extrair e salvar TXT...", self.do_text)
        return f

    # -- execução -----------------------------------------------------------
    def _check(self, *paths):
        for p in paths:
            if not p:
                messagebox.showwarning("FileApp", "Escolha o arquivo DOCX antes de continuar.")
                return False
            if not os.path.isfile(p):
                messagebox.showerror("FileApp", f"Arquivo não encontrado:\n{p}")
                return False
            if not p.lower().endswith(".docx"):
                messagebox.showerror("FileApp", "O arquivo precisa ter a extensão .docx:\n" + p)
                return False
        return True

    def _ask_save(self, suggestion, ext, types):
        return filedialog.asksaveasfilename(title="Salvar como", initialfile=suggestion,
                                            defaultextension=ext, filetypes=types)

    def _run(self, message, work, done):
        for b in self._buttons:
            b.state(["disabled"])
        self.status.set(message)
        self.progress.start(12)

        def worker():
            try:
                result = work()
                self.after(0, lambda: self._finish(done, result, None))
            except Exception as exc:  # noqa: BLE001
                self.after(0, lambda: self._finish(done, None, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish(self, done, result, error):
        self.progress.stop()
        for b in self._buttons:
            b.state(["!disabled"])
        if error is not None:
            self.status.set("Ocorreu um erro.")
            messagebox.showerror("FileApp", f"Não foi possível concluir a operação.\n\n{error}")
            return
        done(result)

    def _saved(self, path, extra=""):
        self.status.set(f"Arquivo salvo: {path}")
        if messagebox.askyesno("FileApp", f"Arquivo salvo com sucesso:\n{path}\n{extra}\nDeseja abrir o arquivo agora?"):
            try:
                os.startfile(path)  # type: ignore[attr-defined]
            except Exception:
                pass

    def do_compare(self):
        a, b = self.cmp_a.get(), self.cmp_b.get()
        if not self._check(a, b):
            return
        out = self._ask_save(_suggest(b, "_relatorio_comparacao", ".txt"), ".txt",
                             [("Arquivo de texto", "*.txt")])
        if not out:
            return

        def work():
            report, stats = compare_documents(a, b)
            save_text(report, out)
            return stats

        def done(stats):
            total = stats["alterados"] + stats["adicionados"] + stats["removidos"]
            extra = (f"\n{total} alteração(ões): {stats['alterados']} alterado(s), "
                     f"{stats['adicionados']} adicionado(s), {stats['removidos']} removido(s).\n")
            self._saved(out, extra)

        self._run("Comparando documentos...", work, done)

    def do_pdf(self):
        src = self.pdf_src.get()
        if not self._check(src):
            return
        out = self._ask_save(_suggest(src, "", ".pdf"), ".pdf", [("Arquivo PDF", "*.pdf")])
        if not out:
            return
        prefer = self.pdf_word.get()
        self._run("Convertendo para PDF...", lambda: convert_to_pdf(src, out, prefer),
                  lambda method: self._saved(out, f"\nConversão feita por: {method}\n"))

    def do_text(self):
        src = self.txt_src.get()
        if not self._check(src):
            return
        out = self._ask_save(_suggest(src, "", ".txt"), ".txt", [("Arquivo de texto", "*.txt")])
        if not out:
            return
        hf = self.txt_hf.get()

        def work():
            save_text(extract_text(src, include_header_footer=hf), out)

        self._run("Extraindo texto...", work, lambda _r: self._saved(out))


def main():
    app = FileAppWindow()
    app.mainloop()
