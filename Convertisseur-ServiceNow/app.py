"""Interface de bureau. Lancer ce fichier dans Visual Studio Code."""

from pathlib import Path
from queue import Empty, Queue
import re
from tempfile import TemporaryDirectory
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from convertisseur import convertir
from sorties import apercu_html, enregistrer

PAPER = "#F4F5F0"
WHITE = "#FFFFFF"
INK = "#142F2B"
MUTED = "#526661"
GREEN = "#096450"
LINE = "#D5DFD8"
EDITOR = "#142D2C"
PALE = "#DFF0E5"
FONT = "Segoe UI"


def label(parent, text, size=10, color=INK, bg=WHITE, bold=False, **kw):
    return tk.Label(parent, text=text, bg=bg, fg=color, bd=0, anchor="w",
                    font=(FONT, size, "bold" if bold else "normal"), **kw)


def sheet_icon(parent, bg, ink, size):
    canvas = tk.Canvas(parent, width=size, height=size, bg=bg, highlightthickness=0)
    def line(*points, width=2):
        canvas.create_line(*(n * size / 48 for n in points), fill=ink, width=width, joinstyle="round")
    line(9, 32, 9, 7, 30, 7, 38, 15, 38, 40, 18, 40)
    line(30, 7, 30, 15, 38, 15)
    line(18, 22, 12, 27, 18, 32)
    line(27, 22, 33, 27, 27, 32)
    return canvas


def lire_document(path, events):
    """Le fil de lecture ne possède aucune référence à la fenêtre Tk."""
    try:
        events.put((convertir(path), None))
    except Exception as exc:
        events.put((None, exc))


class Application:
    def __init__(self, root):
        self.root = root
        self.source = None
        self.result = None
        self.busy = False
        self.events = Queue()
        self.previews = None
        self.root.title("Word vers ServiceNow")
        self.root.configure(bg=PAPER)
        self.root.geometry(f"{min(1080, root.winfo_screenwidth()-36)}x{min(710, root.winfo_screenheight()-90)}")
        self.root.minsize(750, 520)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)
        self.styles()
        self.header()
        main = tk.Frame(root, bg=PAPER)
        main.grid(row=1, column=0, sticky="nsew", padx=22, pady=18)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)
        self.sidebar(main)
        self.editor(main)
        self.status = tk.StringVar(value="Choisissez un document Word pour commencer.")
        foot = tk.Frame(root, bg=WHITE, padx=22, pady=8)
        foot.grid(row=2, column=0, sticky="ew")
        foot.columnconfigure(0, weight=1)
        label(foot, "", 9, MUTED, textvariable=self.status).grid(row=0, column=0, sticky="ew")
        self.progress = ttk.Progressbar(foot, mode="indeterminate", length=95)
        self.progress.grid(row=0, column=1, padx=(8,0))
        self.progress.grid_remove()
        self.root.bind("<Control-o>", lambda e: self.choose())
        self.root.bind("<Control-Return>", lambda e: self.convert())
        self.root.bind("<Control-Shift-C>", lambda e: self.copy())
        self.root.bind("<Control-s>", lambda e: self.save(".html"))
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.buttons()

    def styles(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        for name, background, foreground, edge, active in [
            ("Primary", GREEN, WHITE, GREEN, "#075443"),
            ("Light", "#F1F4F0", INK, LINE, "#E5EFE7"),
            ("Soft", PALE, "#124C3D", PALE, "#CBE8D5"),
        ]:
            key = name + ".TButton"
            style.configure(key, background=background, foreground=foreground, font=(FONT, 10, "bold"),
                            padding=(10, 7), borderwidth=1, relief="flat",
                            lightcolor=edge, darkcolor=edge, bordercolor=edge, focuscolor="#70A58C")
            style.map(key, background=[("disabled", "#EDF0EC"), ("active", active)],
                      foreground=[("disabled", "#65726D")], bordercolor=[("focus", GREEN)])
        style.configure("Vertical.TScrollbar", background="#A7B8B0", troughcolor=EDITOR,
                        arrowcolor=INK, borderwidth=0, arrowsize=12)

    def header(self):
        bar = tk.Frame(self.root, bg=INK, padx=22, pady=13)
        bar.grid(row=0, column=0, sticky="ew")
        sheet_icon(bar, INK, "#A5E3B2", 41).pack(side="left", padx=(0, 12))
        label(bar, "Word vers ServiceNow", 19, WHITE, INK, True).pack(side="left")
        label(bar, "●   Traitement local", 10, "#B4E8C3", INK).pack(side="right")

    def card(self, main, col):
        panel = tk.Frame(main, bg=WHITE, highlightthickness=1, highlightbackground=LINE)
        panel.grid(row=0, column=col, sticky="nsew", padx=(0, 14) if col == 0 else 0)
        panel.columnconfigure(0, weight=1)
        return panel

    def sidebar(self, main):
        panel = self.card(main, 0)
        panel.configure(width=254)
        panel.grid_propagate(False)
        label(panel, "Document source", 14, bold=True).grid(row=0, column=0, sticky="w", padx=16, pady=(15, 13))
        filebox = tk.Frame(panel, bg="#F0F5F0", padx=12, pady=12)
        filebox.grid(row=1, column=0, sticky="ew", padx=16)
        label(filebox, "DOCX", 9, GREEN, "#F0F5F0", True).pack(anchor="w")
        self.file_label = label(filebox, "Aucun fichier choisi", 11, bg="#F0F5F0", bold=True,
                                wraplength=190, justify="left")
        self.file_label.pack(anchor="w", pady=(5, 0))
        self.choose_btn = ttk.Button(panel, text="Choisir un fichier…", command=self.choose, style="Primary.TButton")
        self.choose_btn.grid(row=2, column=0, sticky="ew", padx=16, pady=(10, 6))
        self.convert_btn = ttk.Button(panel, text="Convertir en HTML", command=self.convert, style="Primary.TButton")
        self.convert_btn.grid(row=3, column=0, sticky="ew", padx=16)
        tk.Frame(panel, bg=LINE, height=1).grid(row=4, column=0, sticky="ew", padx=16, pady=16)
        label(panel, "Contenu détecté", 11, bold=True).grid(row=5, column=0, sticky="w", padx=16)
        self.metrics = []
        for i, name in enumerate(("Tiroirs", "Tableaux", "Repères IMAGE")):
            row = tk.Frame(panel, bg=WHITE)
            row.grid(row=6+i, column=0, sticky="ew", padx=16, pady=(5,0))
            label(row, name, 10, MUTED).pack(side="left")
            value = label(row, "—", 10, bold=True)
            value.pack(side="right")
            self.metrics.append(value)
        self.warn_btn = ttk.Button(panel, text="Voir les points à vérifier", style="Soft.TButton", command=self.warnings)
        self.warn_btn.grid(row=9, column=0, sticky="ew", padx=16, pady=8)
        self.warn_btn.grid_remove()

    def editor(self, main):
        panel = self.card(main, 1)
        panel.rowconfigure(1, weight=1)
        top = tk.Frame(panel, bg=WHITE)
        top.grid(row=0, column=0, sticky="ew", padx=14, pady=10)
        label(top, "Code HTML", 14, bold=True).pack(side="left")
        self.preview_btn = ttk.Button(top, text="Aperçu local ↗", command=self.preview, style="Light.TButton")
        self.preview_btn.pack(side="right")
        self.surface = tk.Frame(panel, bg=EDITOR)
        self.surface.grid(row=1, column=0, sticky="nsew", padx=1)
        self.surface.rowconfigure(0, weight=1)
        self.surface.columnconfigure(0, weight=1)
        self.code = tk.Text(self.surface, bg=EDITOR, fg="#E4EEE8", wrap="word", width=1, height=1,
                            padx=15, pady=14, relief="flat", borderwidth=0, highlightthickness=0,
                            selectbackground="#366E60", selectforeground=WHITE, font=("Consolas", 10),
                            spacing1=1, state="disabled")
        self.code.grid(row=0, column=0, sticky="nsew")
        self.scroll = ttk.Scrollbar(self.surface, command=self.code.yview)
        self.scroll.grid(row=0, column=1, sticky="ns")
        self.code.configure(yscrollcommand=self.scroll.set)
        self.code.tag_configure("markup", foreground="#9DDDB6")
        self.code.bind("<Control-a>", self.select_code)
        self.empty = tk.Frame(self.surface, bg=EDITOR)
        self.empty.place(relx=.5, rely=.5, anchor="center")
        sheet_icon(self.empty, EDITOR, "#91CFA9", 52).pack()
        label(self.empty, "En attente du document", 14, "#E4EEE8", EDITOR, True).pack(pady=(6,4))
        label(self.empty, "Le code apparaîtra ici après la conversion.", 10, "#B0C8BF", EDITOR).pack()
        self.scroll.grid_remove()
        bottom = tk.Frame(panel, bg=WHITE)
        bottom.grid(row=2, column=0, sticky="ew", padx=12, pady=11)
        self.copy_btn = ttk.Button(bottom, text="Copier tout le HTML", style="Soft.TButton", command=self.copy)
        self.copy_btn.pack(side="left")
        self.save_btn = ttk.Button(bottom, text="Enregistrer ▾", style="Light.TButton", command=self.save_menu)
        self.save_btn.pack(side="right")
        self.menu = tk.Menu(self.root, tearoff=False, font=(FONT, 10))
        for title, ext in (("HTML ServiceNow (.html)", ".html"), ("Texte brut (.txt)", ".txt"),
                           ("Code copiable dans Word (.docx)", ".docx")):
            self.menu.add_command(label=title, command=lambda ext=ext: self.save(ext))

    def select_code(self, _event):
        self.code.tag_add("sel", "1.0", "end-1c")
        return "break"

    def buttons(self):
        self.choose_btn.state(["disabled" if self.busy else "!disabled"])
        self.convert_btn.state(["!disabled" if self.source and not self.busy else "disabled"])
        for btn in (self.preview_btn, self.copy_btn, self.save_btn):
            btn.state(["!disabled" if self.result and not self.busy else "disabled"])

    def choose(self):
        if self.busy:
            return
        path = filedialog.askopenfilename(parent=self.root, title="Choisir le document Word",
                                          filetypes=[("Documents Word", "*.docx")])
        if path:
            self.set_source(Path(path))

    def set_source(self, path):
        self.source = path
        self.file_label.configure(text=path.name)
        self.choose_btn.configure(text="Changer de fichier…", style="Light.TButton")
        self.reset_output()
        self.status.set("Document sélectionné. Lancez la conversion.")
        self.buttons()

    def reset_output(self):
        self.result = None
        self.code.configure(state="normal")
        self.code.delete("1.0", "end")
        self.code.configure(state="disabled")
        self.empty.place(relx=.5, rely=.5, anchor="center")
        self.scroll.grid_remove()
        self.warn_btn.grid_remove()
        for metric in self.metrics:
            metric.configure(text="—")

    def convert(self):
        if self.busy or self.source is None:
            return
        self.reset_output()
        self.busy = True
        self.buttons()
        self.progress.grid()
        self.progress.start(14)
        self.status.set("Lecture du document Word…")
        Thread(target=lire_document, args=(self.source, self.events), daemon=True).start()
        self.root.after(35, self.poll)

    def poll(self):
        try:
            result, error = self.events.get_nowait()
        except Empty:
            self.root.after(50, self.poll)
            return
        self.busy = False
        self.progress.stop()
        self.progress.grid_remove()
        self.result = result
        self.buttons()
        if error is not None:
            self.status.set("Échec de la conversion.")
            messagebox.showerror("Conversion impossible", str(error), parent=self.root)
            return
        self.empty.place_forget()
        self.scroll.grid()
        self.code.configure(state="normal")
        self.code.insert("1.0", result.html)
        if len(result.html) < 180000:
            for line_no, line in enumerate(result.html.splitlines(), 1):
                for m in re.finditer(r"</?[a-z][a-z0-9]*", line):
                    self.code.tag_add("markup", f"{line_no}.{m.start()}", f"{line_no}.{m.end()}")
        self.code.configure(state="disabled")
        for metric, value in zip(self.metrics, (result.tiroirs, result.tableaux, result.images)):
            metric.configure(text=str(value))
        self.status.set(f"Conversion terminée · {len(result.html.splitlines())} lignes de HTML.")
        if result.avertissements:
            self.warn_btn.grid()

    def warnings(self):
        if self.result and self.result.avertissements:
            messagebox.showinfo("Points à vérifier", "\n\n".join(self.result.avertissements), parent=self.root)

    def copy(self):
        if self.result and not self.busy:
            try:
                self.root.clipboard_clear()
                self.root.clipboard_append(self.result.html)
                self.status.set("Tout le code HTML a été copié.")
            except tk.TclError:
                messagebox.showerror("Copie impossible", "Le presse-papiers est occupé. Réessayez.", parent=self.root)

    def save_menu(self):
        self.menu.tk_popup(self.save_btn.winfo_rootx(), self.save_btn.winfo_rooty()+self.save_btn.winfo_height())

    def save(self, ext):
        if not self.result or self.busy:
            return
        title = {".html": "HTML ServiceNow", ".txt": "Texte brut", ".docx": "Code copiable dans Word"}[ext]
        target = filedialog.asksaveasfilename(parent=self.root, title=title, defaultextension=ext,
                                               initialfile=self.source.stem + " - HTML" + ext,
                                               filetypes=[(title, "*" + ext)])
        if target:
            try:
                if Path(target).suffix.lower() != ext:
                    raise ValueError("Le nom choisi doit se terminer par " + ext + ".")
                enregistrer(target, self.result.html, self.source)
                self.status.set("Enregistré · " + Path(target).name)
            except (OSError, ValueError) as exc:
                messagebox.showerror("Enregistrement impossible", str(exc), parent=self.root)

    def preview(self):
        if not self.result or self.busy:
            return
        try:
            if self.previews is None:
                self.previews = TemporaryDirectory(prefix="apercu-servicenow-")
            path = Path(self.previews.name) / "apercu.html"
            path.write_text(apercu_html(self.result.html, self.source.stem), encoding="utf-8")
            if not webbrowser.open(path.as_uri(), new=2):
                raise OSError("Le navigateur par défaut n’a pas pu ouvrir l’aperçu.")
            self.status.set("Aperçu ouvert dans le navigateur local.")
        except (OSError, webbrowser.Error) as exc:
            messagebox.showerror("Aperçu indisponible", str(exc), parent=self.root)

    def close(self):
        if self.previews is not None:
            self.previews.cleanup()
        self.root.destroy()


if __name__ == "__main__":
    window = tk.Tk()
    Application(window)
    window.mainloop()
