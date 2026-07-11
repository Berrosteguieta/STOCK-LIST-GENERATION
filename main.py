"""
main.py  — v2
Interfaz gráfica (tkinter) del Generador de Lista de Precios PDF.
Mejoras v2:
  - Panel de selección de categorías (todas / algunas)
  - Botones Seleccionar Todo / Deseleccionar Todo
  - Recarga categorías al cambiar lista
"""

import os
import sys
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from excel_reader import read_excel, load_category_names, save_category_names
from pdf_generator import generate_pdf

# ── Base dir ─────────────────────────────────────────────────────────────────
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DEFAULT_EXCEL = os.path.join(BASE_DIR, "LISTA ENTERA.xlsx")

# ── Tema ──────────────────────────────────────────────────────────────────────
BG_DARK   = "#1A1A2E"
BG_PANEL  = "#0F3460"
BG_CARD   = "#16213E"
BG_INPUT  = "#0D1B2A"
CLR_RED   = "#E94560"
CLR_GOLD  = "#F5A623"
CLR_GREEN = "#2ECC71"
CLR_TEXT  = "#FFFFFF"
CLR_MUTED = "#8899BB"
CLR_BORD  = "#334466"

FNT_H1    = ("Segoe UI", 18, "bold")
FNT_H2    = ("Segoe UI", 11, "bold")
FNT_BODY  = ("Segoe UI", 10)
FNT_SMALL = ("Segoe UI", 9)
FNT_MONO  = ("Consolas", 9)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Generador de Lista de Precios PDF")
        self.geometry("960x700")
        self.minsize(860, 600)
        self.configure(bg=BG_DARK)
        self.resizable(True, True)

        # Estado
        self.excel_path  = tk.StringVar(value=DEFAULT_EXCEL if os.path.exists(DEFAULT_EXCEL) else "")
        self.stock_path  = tk.StringVar(value=os.path.join(BASE_DIR, "stock.xlsx") if os.path.exists(os.path.join(BASE_DIR, "stock.xlsx")) else "")
        self.filter_stock_var = tk.BooleanVar(value=False)
        self.lista_var   = tk.IntVar(value=1)
        self.status_var  = tk.StringVar(value="Cargá un archivo Excel para comenzar.")
        self.all_categories = {}        # {key: cat_data} del Excel completo
        self.cat_vars       = {}        # {key: BooleanVar} — selección por categoría

        self._build_ui()
        self._try_load_default()

    # ─────────────────────────────────────────────────────────────────────────
    # UI
    # ─────────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=BG_DARK)
        hdr.pack(fill="x", padx=24, pady=(18, 0))
        tk.Label(hdr, text="📋  GENERADOR DE LISTA DE PRECIOS",
                 font=FNT_H1, bg=BG_DARK, fg=CLR_RED).pack(side="left")

        tk.Frame(self, height=2, bg=CLR_RED).pack(fill="x")

        # Cuerpo
        body = tk.Frame(self, bg=BG_DARK)
        body.pack(fill="both", expand=True, padx=16, pady=14)

        # ── Columna izquierda ─────────────────────────────────────────────
        left = tk.Frame(body, bg=BG_DARK)
        left.pack(side="left", fill="both", expand=True)

        self._card(left, "📂  ARCHIVO EXCEL",        self._section_file)
        self._card(left, "📦  FILTRAR POR STOCK (OPCIONAL)", self._section_stock)
        self._card(left, "💲  SELECCIONÁ LA LISTA",  self._section_lista)
        self._card(left, "🚀  GENERAR PDF",          self._section_generar)

        # ── Columna derecha: categorías ───────────────────────────────────
        right = tk.Frame(body, bg=BG_DARK, width=320)
        right.pack(side="right", fill="both", padx=(14, 0))
        right.pack_propagate(False)
        self._section_categorias(right)

        # Status bar
        bar = tk.Frame(self, bg=BG_PANEL, height=30)
        bar.pack(fill="x", side="bottom")
        tk.Label(bar, textvariable=self.status_var,
                 font=FNT_SMALL, bg=BG_PANEL, fg=CLR_MUTED,
                 padx=12).pack(side="left", pady=5)

    # ── Helpers UI ────────────────────────────────────────────────────────────
    def _card(self, parent, title, builder_fn):
        frame = tk.Frame(parent, bg=BG_CARD)
        frame.pack(fill="x", pady=(0, 12))
        title_bar = tk.Frame(frame, bg=BG_PANEL)
        title_bar.pack(fill="x")
        tk.Label(title_bar, text=title, font=FNT_H2,
                 bg=BG_PANEL, fg=CLR_TEXT, padx=14, pady=8).pack(side="left")
        inner = tk.Frame(frame, bg=BG_CARD, padx=14, pady=10)
        inner.pack(fill="x")
        builder_fn(inner)

    def _btn(self, parent, text, cmd, color=BG_PANEL, big=False, fg=CLR_TEXT):
        return tk.Button(
            parent, text=text, command=cmd,
            font=FNT_H2 if big else FNT_BODY,
            bg=color, fg=fg,
            activebackground=CLR_GOLD, activeforeground=BG_DARK,
            relief="flat", bd=0,
            padx=16, pady=10 if big else 6,
            cursor="hand2"
        )

    # ── Sección: Archivo ──────────────────────────────────────────────────────
    def _section_file(self, p):
        row = tk.Frame(p, bg=BG_CARD)
        row.pack(fill="x")
        tk.Entry(
            row, textvariable=self.excel_path,
            font=FNT_MONO, bg=BG_INPUT, fg=CLR_TEXT,
            insertbackground=CLR_TEXT, relief="flat",
            bd=0, highlightthickness=1, highlightbackground=CLR_BORD
        ).pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 10))
        self._btn(row, "Examinar", self._browse_excel, CLR_RED).pack(side="right")

        self._btn(p, "↺  Recargar / Nueva lista", self._load_excel, BG_PANEL
                  ).pack(anchor="w", pady=(8, 0))

    # ── Sección: Stock ────────────────────────────────────────────────────────
    def _section_stock(self, p):
        cb_row = tk.Frame(p, bg=BG_CARD)
        cb_row.pack(fill="x", pady=(0, 6))

        cb = tk.Checkbutton(
            cb_row,
            text="Activar filtro de stock (Solo artículos con stock > 0)",
            variable=self.filter_stock_var,
            font=FNT_BODY,
            bg=BG_CARD, fg=CLR_TEXT,
            selectcolor=BG_PANEL,
            activebackground=BG_CARD,
            activeforeground=CLR_TEXT,
            bd=0, padx=4,
            command=self._on_toggle_stock
        )
        cb.pack(side="left")

        self.stock_file_row = tk.Frame(p, bg=BG_CARD)
        self.stock_file_row.pack(fill="x")

        self.stock_entry = tk.Entry(
            self.stock_file_row, textvariable=self.stock_path,
            font=FNT_MONO, bg=BG_INPUT, fg=CLR_TEXT,
            insertbackground=CLR_TEXT, relief="flat",
            bd=0, highlightthickness=1, highlightbackground=CLR_BORD
        )
        self.stock_entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 10))

        self.stock_btn = self._btn(self.stock_file_row, "Examinar", self._browse_stock, CLR_RED)
        self.stock_btn.pack(side="right")

        self._update_stock_ui_state()

    def _on_toggle_stock(self):
        self._update_stock_ui_state()
        if self.excel_path.get() and os.path.exists(self.excel_path.get()):
            self._load_excel(silent=True)

    def _update_stock_ui_state(self):
        active = self.filter_stock_var.get()
        state = "normal" if active else "disabled"
        self.stock_entry.config(state=state)
        self.stock_btn.config(state=state)

    def _browse_stock(self):
        path = filedialog.askopenfilename(
            title="Seleccioná el archivo de Stock",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")],
            initialdir=BASE_DIR
        )
        if path:
            self.stock_path.set(path)
            if self.excel_path.get() and os.path.exists(self.excel_path.get()):
                self._load_excel()

    # ── Sección: Lista ────────────────────────────────────────────────────────
    def _section_lista(self, p):
        tk.Label(p, text="¿Qué precios querés publicar?",
                 font=FNT_SMALL, bg=BG_CARD, fg=CLR_MUTED).pack(anchor="w", pady=(0, 8))

        row = tk.Frame(p, bg=BG_CARD)
        row.pack(fill="x")
        self._radio_card(row, 1, "Lista 1",    "Precio público")
        self._radio_card(row, 2, "Lista 2 ML", "MercadoLibre / especial")

    def _radio_card(self, parent, value, label, desc):
        frame = tk.Frame(parent, bg=BG_PANEL, cursor="hand2")
        frame.pack(side="left", expand=True, fill="x", padx=(0, 8))

        def toggle():
            self.lista_var.set(value)
            self._update_radio_styles()
            # Recargar con la nueva lista si ya hay un Excel
            if self.excel_path.get() and os.path.exists(self.excel_path.get()):
                self._load_excel(silent=True)

        frame.bind("<Button-1>", lambda e: toggle())

        rb = tk.Radiobutton(
            frame, variable=self.lista_var, value=value,
            bg=BG_PANEL, fg=CLR_TEXT, selectcolor=CLR_RED,
            activebackground=BG_PANEL, bd=0, command=toggle
        )
        rb.pack(side="left", padx=(10, 4), pady=10)

        inner = tk.Frame(frame, bg=BG_PANEL)
        inner.pack(side="left", pady=8)
        tk.Label(inner, text=label, font=FNT_H2, bg=BG_PANEL, fg=CLR_TEXT).pack(anchor="w")
        tk.Label(inner, text=desc,  font=FNT_SMALL, bg=BG_PANEL, fg=CLR_MUTED).pack(anchor="w")

        if not hasattr(self, "_radio_frames"):
            self._radio_frames = {}
        self._radio_frames[value] = (frame, rb, inner)

        frame.bind("<Button-1>", lambda e: toggle())
        for w in inner.winfo_children():
            w.bind("<Button-1>", lambda e: toggle())

    def _update_radio_styles(self):
        if not hasattr(self, "_radio_frames"):
            return
        for value, (frame, rb, inner) in self._radio_frames.items():
            active = self.lista_var.get() == value
            col = CLR_RED if active else BG_PANEL
            frame.configure(bg=col)
            rb.configure(bg=col, activebackground=col, selectcolor=BG_DARK if active else CLR_RED)
            inner.configure(bg=col)
            for w in inner.winfo_children():
                try:
                    w.configure(bg=col)
                except Exception:
                    pass

    # ── Sección: Generar ──────────────────────────────────────────────────────
    def _section_generar(self, p):
        tk.Label(
            p,
            text="Se generará un PDF con índice clickeable y precios en pesos.\n"
                 "Solo se incluirán las categorías seleccionadas.",
            font=FNT_SMALL, bg=BG_CARD, fg=CLR_MUTED, justify="left"
        ).pack(anchor="w", pady=(0, 10))

        self.progress = ttk.Progressbar(p, mode="indeterminate", length=200)
        self.progress.pack(fill="x", pady=(0, 10))

        self.btn_gen = self._btn(p, "⚡  CREAR PDF", self._on_generate, CLR_RED, big=True)
        self.btn_gen.pack(side="left")

    # ── Panel de categorías ───────────────────────────────────────────────────
    def _section_categorias(self, parent):
        # Título + controles
        tk.Label(parent, text="📁  CATEGORÍAS",
                 font=FNT_H2, bg=BG_DARK, fg=CLR_GOLD).pack(anchor="w", pady=(0, 4))

        ctrl_row = tk.Frame(parent, bg=BG_DARK)
        ctrl_row.pack(fill="x", pady=(0, 6))
        self._btn(ctrl_row, "✔ Todas",  self._select_all,   BG_PANEL).pack(side="left", padx=(0, 6))
        self._btn(ctrl_row, "✘ Ninguna", self._deselect_all, BG_PANEL).pack(side="left")

        # Frame scrollable con checkboxes
        container = tk.Frame(parent, bg=BG_CARD)
        container.pack(fill="both", expand=True)

        canvas_w = tk.Canvas(container, bg=BG_CARD, highlightthickness=0)
        sb = tk.Scrollbar(container, orient="vertical", command=canvas_w.yview)
        canvas_w.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas_w.pack(side="left", fill="both", expand=True)

        self.check_frame = tk.Frame(canvas_w, bg=BG_CARD)
        self.canvas_window = canvas_w.create_window((0, 0), window=self.check_frame, anchor="nw")

        def _on_resize(e):
            canvas_w.itemconfig(self.canvas_window, width=e.width)
        canvas_w.bind("<Configure>", _on_resize)

        def _on_frame_resize(e):
            canvas_w.configure(scrollregion=canvas_w.bbox("all"))
        self.check_frame.bind("<Configure>", _on_frame_resize)

        # Scroll con rueda del mouse
        def _mouse_scroll(e):
            canvas_w.yview_scroll(int(-1 * (e.delta / 120)), "units")
        canvas_w.bind_all("<MouseWheel>", _mouse_scroll)

        self.cat_canvas = canvas_w

        # Resumen
        self.cat_summary = tk.StringVar(value="")
        tk.Label(parent, textvariable=self.cat_summary,
                 font=FNT_SMALL, bg=BG_DARK, fg=CLR_MUTED,
                 justify="left").pack(anchor="w", pady=(6, 0))

    # ─────────────────────────────────────────────────────────────────────────
    # Lógica
    # ─────────────────────────────────────────────────────────────────────────
    def _try_load_default(self):
        if self.excel_path.get() and os.path.exists(self.excel_path.get()):
            self._load_excel()

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="Seleccioná el archivo Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")],
            initialdir=BASE_DIR
        )
        if path:
            self.excel_path.set(path)
            self._load_excel()

    def _load_excel(self, silent=False):
        path = self.excel_path.get().strip()
        if not path or not os.path.exists(path):
            if not silent:
                messagebox.showerror(
                    "Error",
                    "No se encontró el archivo Excel.\nUsá 'Examinar' para seleccionarlo."
                )
            return

        self.status_var.set("⏳ Leyendo Excel…")
        self.update_idletasks()

        try:
            lista = self.lista_var.get()

            # Cargar stock si el filtro está activo
            stock_codes = None
            if self.filter_stock_var.get():
                stock_file = self.stock_path.get().strip()
                if stock_file and os.path.exists(stock_file):
                    from excel_reader import read_stock_codes
                    stock_codes = read_stock_codes(stock_file)
                elif not silent:
                    messagebox.showwarning(
                        "Advertencia",
                        "El filtrado de stock está activo, pero no se seleccionó un archivo de stock válido."
                    )

            categories, _ = read_excel(path, lista, stock_codes)
            self.all_categories = categories
            self._rebuild_checkboxes()
            total_prod = sum(len(c["products"]) for c in categories.values())

            status_text = f"✅  Lista {lista}  |  {len(categories)} categorías  |  {total_prod} productos"
            if stock_codes is not None:
                status_text += f" (Filtrado por Stock: {len(stock_codes)} arts con stock)"
            self.status_var.set(status_text)
        except Exception as ex:
            messagebox.showerror("Error al leer Excel", str(ex))
            self.status_var.set("❌ Error al leer el Excel.")

    def _rebuild_checkboxes(self):
        """Reconstruye el panel de checkboxes con las categorías actuales."""
        # Limpiar
        for w in self.check_frame.winfo_children():
            w.destroy()
        self.cat_vars.clear()

        for cat_key, cat_data in self.all_categories.items():
            var = tk.BooleanVar(value=True)
            self.cat_vars[cat_key] = var

            row = tk.Frame(self.check_frame, bg=BG_CARD)
            row.pack(fill="x", padx=4, pady=1)

            cb = tk.Checkbutton(
                row,
                variable=var,
                bg=BG_CARD, fg=CLR_TEXT,
                selectcolor=BG_PANEL,
                activebackground=BG_CARD,
                activeforeground=CLR_TEXT,
                bd=0, padx=4,
                command=self._update_summary
            )
            cb.pack(side="left")

            tk.Label(
                row,
                text=cat_data["name"],
                font=FNT_BODY, bg=BG_CARD, fg=CLR_TEXT,
                anchor="w"
            ).pack(side="left", fill="x", expand=True)

            tk.Label(
                row,
                text=f"{len(cat_data['products'])}",
                font=FNT_SMALL, bg=BG_CARD, fg=CLR_MUTED
            ).pack(side="right", padx=(0, 8))

        self._update_summary()

    def _update_summary(self):
        selected = [k for k, v in self.cat_vars.items() if v.get()]
        total_prods = sum(
            len(self.all_categories[k]["products"])
            for k in selected if k in self.all_categories
        )
        self.cat_summary.set(
            f"{len(selected)} de {len(self.cat_vars)} categorías seleccionadas\n"
            f"→ {total_prods} productos en el PDF"
        )

    def _select_all(self):
        for var in self.cat_vars.values():
            var.set(True)
        self._update_summary()

    def _deselect_all(self):
        for var in self.cat_vars.values():
            var.set(False)
        self._update_summary()

    def _get_selected_categories(self):
        return {
            k: self.all_categories[k]
            for k, var in self.cat_vars.items()
            if var.get() and k in self.all_categories
        }

    def _on_generate(self):
        path = self.excel_path.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showerror("Error", "Primero cargá un archivo Excel válido.")
            return

        selected = self._get_selected_categories()
        if not selected:
            messagebox.showwarning("Sin categorías", "Seleccioná al menos una categoría.")
            return

        lista = self.lista_var.get()
        lista_name = "Lista 1" if lista == 1 else "Lista 2 ML"
        default_name = f"Lista_Precios_{lista_name.replace(' ', '_')}.pdf"

        save_path = filedialog.asksaveasfilename(
            title="Guardar PDF como…",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile=default_name,
            initialdir=BASE_DIR
        )
        if not save_path:
            return

        self.btn_gen.config(state="disabled", text="⏳  Generando…")
        self.progress.start(10)
        self.status_var.set(f"⏳ Generando PDF — {lista_name}…")
        self.update_idletasks()

        def worker():
            try:
                # Re-leer con la lista actual para tener precios frescos y stock
                stock_codes = None
                if self.filter_stock_var.get():
                    stock_file = self.stock_path.get().strip()
                    if stock_file and os.path.exists(stock_file):
                        from excel_reader import read_stock_codes
                        stock_codes = read_stock_codes(stock_file)

                cats_full, _ = read_excel(path, lista, stock_codes)
                # Filtrar solo las seleccionadas
                cats_filtered = {
                    k: cats_full[k]
                    for k in selected
                    if k in cats_full
                }
                if not cats_filtered:
                    self.after(0, lambda: messagebox.showwarning(
                        "Advertencia",
                        f"Las categorías seleccionadas no tienen productos con precio y stock en {lista_name}."
                    ))
                    return
                generate_pdf(save_path, cats_filtered, lista_name)
                self.after(0, lambda: self._on_done(save_path, lista_name, cats_filtered))
            except Exception as ex:
                err = str(ex)
                self.after(0, lambda: self._on_error(err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_done(self, save_path, lista_name, cats):
        self.progress.stop()
        self.btn_gen.config(state="normal", text="⚡  CREAR PDF")
        count = sum(len(c["products"]) for c in cats.values())
        self.status_var.set(
            f"✅ PDF listo: {os.path.basename(save_path)}  |  "
            f"{len(cats)} categorías  |  {count} productos"
        )
        if messagebox.askyesno("¡PDF listo!", f"Generado correctamente:\n{save_path}\n\n¿Abrirlo ahora?"):
            try:
                os.startfile(save_path)
            except Exception:
                subprocess.Popen(["xdg-open", save_path])

    def _on_error(self, err):
        self.progress.stop()
        self.btn_gen.config(state="normal", text="⚡  CREAR PDF")
        self.status_var.set("❌ Error al generar el PDF.")
        messagebox.showerror("Error al generar PDF", err)


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
