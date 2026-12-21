from __future__ import annotations

import io
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from formatter_core import DEFAULTS, detect_settings, extract_pdf_text, make_docx

APP_NAME = "Текстформат"
BG = "#f4f5f1"
GREEN = "#315b3e"
TEXT = "#202820"
MUTED = "#737b72"


class DesktopFormatter(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1240x840")
        self.minsize(1000, 680)
        self.configure(bg=BG)
        self.settings = DEFAULTS.copy()
        self.variables: dict[str, tk.Variable] = {}
        self._setup_style()
        self._build()

    def _setup_style(self):
        style = ttk.Style(self)
        try:
            # clam honors our neutral cards and green action color consistently on Windows.
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=BG)
        style.configure("Header.TFrame", background="#ffffff")
        style.configure("Card.TFrame", background="#ffffff", relief="solid", borderwidth=1)
        style.configure("TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background="#ffffff", foreground=TEXT, font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background="#ffffff", foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Privacy.TLabel", background="#edf4ed", foreground=GREEN, font=("Segoe UI", 8, "bold"), padding=(10, 7))
        style.configure("Brand.TLabel", background="#ffffff", foreground=TEXT, font=("Segoe UI", 11, "bold"))
        style.configure("Logo.TLabel", background=GREEN, foreground="#ffffff", font=("Georgia", 15, "bold"), padding=(9, 3))
        style.configure("Title.TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 25, "bold"))
        style.configure("Section.TLabel", background="#ffffff", foreground=TEXT, font=("Segoe UI", 12, "bold"))
        style.configure("Small.TLabel", background="#ffffff", foreground=MUTED, font=("Segoe UI", 9))
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(14, 9), font=("Segoe UI", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#ffffff"), ("!selected", "#e9ede7")],
                  foreground=[("selected", GREEN), ("!selected", MUTED)])
        style.configure("TButton", font=("Segoe UI", 9), padding=(10, 7))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 9),
                        background=GREEN, foreground="white")
        style.map("Accent.TButton", background=[("active", "#24452f"), ("disabled", "#8da291")],
                  foreground=[("disabled", "white")])
        style.configure("TEntry", padding=6)
        style.configure("TCombobox", padding=5)

    def _card(self, parent, **kwargs):
        frame = ttk.Frame(parent, style="Card.TFrame", padding=16, **kwargs)
        frame.grid_columnconfigure(0, weight=1)
        return frame

    def _build(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        header = ttk.Frame(self, padding=(24, 12, 24, 13))
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)
        topbar = ttk.Frame(header, style="Header.TFrame", padding=(12, 9))
        topbar.grid(row=0, column=0, sticky="ew")
        topbar.grid_columnconfigure(1, weight=1)
        ttk.Label(topbar, text="т", style="Logo.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 9))
        ttk.Label(topbar, text="Текстформат", style="Brand.TLabel").grid(row=0, column=1, sticky="w")
        ttk.Label(topbar, text="ЛОКАЛЬНО · ФАЙЛЫ НЕ ПОКИДАЮТ КОМПЬЮТЕР",
                  style="Privacy.TLabel").grid(row=0, column=2, sticky="e", padx=(8, 12))
        self.export_button = ttk.Button(topbar, text="Сохранить в DOCX", style="Accent.TButton", command=self.export_docx)
        self.export_button.grid(row=0, column=3, sticky="e")
        ttk.Label(header, text="Ваш текст. Правильный формат.", style="Title.TLabel").grid(row=1, column=0, sticky="w", pady=(18, 3))
        ttk.Label(header, text="Вставьте текст любого объёма, добавьте PDF с правилами и настройте оформление.").grid(row=2, column=0, sticky="w")

        body = ttk.Frame(self, padding=(24, 0, 24, 14))
        body.grid(row=1, column=0, sticky="nsew")
        body.grid_columnconfigure(0, weight=3, uniform="col")
        body.grid_columnconfigure(1, weight=2, uniform="col")
        body.grid_rowconfigure(0, weight=1)

        left = ttk.Frame(body)
        right = ttk.Frame(body)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 9))
        right.grid(row=0, column=1, sticky="nsew", padx=(9, 0))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(0, weight=1)

        text_card = self._card(left)
        text_card.grid(row=0, column=0, sticky="nsew")
        text_card.grid_rowconfigure(2, weight=1)
        text_card.grid_columnconfigure(0, weight=1)
        title_row = ttk.Frame(text_card, style="Card.TFrame")
        title_row.grid(row=0, column=0, sticky="ew")
        title_row.grid_columnconfigure(0, weight=1)
        ttk.Label(title_row, text="Исходный текст", style="Section.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Button(title_row, text="Очистить", command=self.clear_text).grid(row=0, column=1, sticky="e")
        ttk.Label(text_card, text="Пустые строки будут убраны; остальной текст не переписывается.", style="Muted.TLabel").grid(row=1, column=0, sticky="nw", pady=(3, 10))
        self.text_tabs = ttk.Notebook(text_card)
        self.text_tabs.grid(row=2, column=0, sticky="nsew")
        source_tab = ttk.Frame(self.text_tabs, padding=5)
        preview_tab = ttk.Frame(self.text_tabs, padding=5)
        source_tab.grid_columnconfigure(0, weight=1)
        source_tab.grid_rowconfigure(0, weight=1)
        preview_tab.grid_columnconfigure(0, weight=1)
        preview_tab.grid_rowconfigure(1, weight=1)
        self.text_tabs.add(source_tab, text="Исходный текст")
        self.text_tabs.add(preview_tab, text="Предпросмотр изменений")

        edit_area = ttk.Frame(source_tab, style="Card.TFrame")
        edit_area.grid(row=0, column=0, sticky="nsew")
        edit_area.grid_columnconfigure(0, weight=1)
        edit_area.grid_rowconfigure(0, weight=1)
        self.text = tk.Text(edit_area, wrap="word", undo=True, maxundo=-1, font=("Segoe UI", 10),
                            bg="#fcfcfa", fg=TEXT, insertbackground=GREEN,
                            relief="solid", borderwidth=1, highlightthickness=0,
                            padx=12, pady=11, spacing1=2, spacing3=2)
        scroll = ttk.Scrollbar(edit_area, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        self.text.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.text.insert("1.0", "Вставьте или напишите текст здесь…\n\nМожно вставить текст любого объёма из документа, сайта или ответа ИИ.\n\nИсходный стиль и шрифт не сохраняются — программа применит выбранные параметры.")
        self.text.edit_modified(False)
        self.text.bind("<FocusIn>", self._remove_placeholder)
        self.text.bind("<<Modified>>", self._on_source_modified)
        # On Windows, Ctrl+V can arrive with a Cyrillic keysym under a Russian layout.
        # Check the physical V key as well as the translated symbol.
        self.text.bind("<Control-KeyPress>", self._layout_independent_paste, add="+")
        self.text.bind("<Shift-Insert>", self.paste_from_clipboard)
        self.text_menu = tk.Menu(self, tearoff=0, font=("Segoe UI", 9))
        self.text_menu.add_command(label="Вырезать", command=self.cut_selection)
        self.text_menu.add_command(label="Копировать", command=self.copy_selection)
        self.text_menu.add_command(label="Вставить", command=self.paste_from_clipboard)
        self.text_menu.add_separator()
        self.text_menu.add_command(label="Выделить всё", command=self.select_all)
        self.text.bind("<Button-3>", self._show_text_menu)

        ttk.Label(preview_tab, text="Вид обновляется автоматически. Предпросмотр приблизительный; в DOCX применятся точные настройки.",
                  style="Muted.TLabel", wraplength=520).grid(row=0, column=0, sticky="ew", pady=(2, 8))
        preview_area = ttk.Frame(preview_tab, style="Card.TFrame")
        preview_area.grid(row=1, column=0, sticky="nsew")
        preview_area.grid_columnconfigure(0, weight=1)
        preview_area.grid_rowconfigure(0, weight=1)
        self.preview = tk.Text(preview_area, wrap="word", state="disabled", font=("Times New Roman", 14),
                               bg="white", fg=TEXT, relief="solid", borderwidth=1,
                               highlightthickness=0, padx=0, pady=0, cursor="arrow")
        preview_scroll = ttk.Scrollbar(preview_area, orient="vertical", command=self.preview.yview)
        self.preview.configure(yscrollcommand=preview_scroll.set)
        self.preview.grid(row=0, column=0, sticky="nsew")
        preview_scroll.grid(row=0, column=1, sticky="ns")
        self.preview.tag_configure("formatted", font=("Times New Roman", 14))
        bottom = ttk.Frame(text_card, style="Card.TFrame")
        bottom.grid(row=3, column=0, sticky="ew", pady=(9, 0))
        bottom.grid_columnconfigure(0, weight=1)
        ttk.Label(bottom, text="Нет ограничений по длине текста", style="Muted.TLabel").grid(row=0, column=0, sticky="w")

        # Right column: requirement PDF and formatting options in a scrollable area.
        right.grid_rowconfigure(1, weight=1)
        pdf_card = self._card(right)
        pdf_card.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(pdf_card, text="Требования из PDF", style="Section.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(pdf_card, text="Загрузите файл — параметры будут распознаны автоматически.", style="Muted.TLabel", wraplength=360).grid(row=1, column=0, sticky="w", pady=(4, 10))
        pdf_actions = ttk.Frame(pdf_card, style="Card.TFrame")
        pdf_actions.grid(row=2, column=0, sticky="ew")
        pdf_actions.grid_columnconfigure(0, weight=1)
        self.pdf_label = ttk.Label(pdf_actions, text="PDF не выбран", style="Muted.TLabel")
        self.pdf_label.grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Button(pdf_actions, text="Выбрать PDF…", command=self.choose_pdf).grid(row=0, column=1, sticky="e")
        self.detected_label = ttk.Label(pdf_card, text="", style="Muted.TLabel", wraplength=360)
        self.detected_label.grid(row=3, column=0, sticky="w", pady=(8, 0))

        settings_card = self._card(right)
        settings_card.grid(row=1, column=0, sticky="nsew")
        settings_card.grid_columnconfigure(0, weight=1)
        ttk.Label(settings_card, text="Параметры документа", style="Section.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(settings_card, text="Предустановлены распространённые академические значения.", style="Muted.TLabel", wraplength=360).grid(row=1, column=0, sticky="w", pady=(4, 12))

        settings_grid = ttk.Frame(settings_card, style="Card.TFrame")
        settings_grid.grid(row=2, column=0, sticky="ew")
        settings_grid.grid_columnconfigure(1, weight=1)
        self._combo(settings_grid, 0, "Шрифт", "font", list(("Times New Roman", "Arial", "Calibri", "Georgia")))
        self._entry(settings_grid, 1, "Размер шрифта", "font_size", "пт")
        self._combo(settings_grid, 2, "Межстрочный интервал", "line_spacing", [("Одинарный", "1"), ("1,15", "1.15"), ("Полуторный", "1.5"), ("Двойной", "2")])
        self._entry(settings_grid, 3, "Отступ первой строки", "first_line", "см")
        ttk.Separator(settings_grid, orient="horizontal").grid(row=4, column=0, columnspan=3, sticky="ew", pady=9)
        self._entry(settings_grid, 5, "Левое поле", "margin_left", "см")
        self._entry(settings_grid, 6, "Правое поле", "margin_right", "см")
        self._entry(settings_grid, 7, "Верхнее поле", "margin_top", "см")
        self._entry(settings_grid, 8, "Нижнее поле", "margin_bottom", "см")
        ttk.Label(settings_grid, text="Выравнивание", style="Card.TLabel").grid(row=9, column=0, sticky="w", pady=(7, 0))
        alignment_var = tk.StringVar(value="По ширине")
        self.variables["alignment"] = alignment_var
        self.alignment_combo = ttk.Combobox(settings_grid, textvariable=alignment_var, state="readonly", values=("По ширине", "Слева", "По центру"), width=18)
        self.alignment_combo.grid(row=9, column=1, columnspan=2, sticky="ew", pady=(7, 0))
        ttk.Button(settings_card, text="Сбросить настройки", command=self.reset_settings).grid(row=3, column=0, sticky="w", pady=(10, 0))

        footer = ttk.Frame(self, padding=(24, 0, 24, 18))
        footer.grid(row=2, column=0, sticky="ew")
        footer.grid_columnconfigure(0, weight=1)
        self.status = ttk.Label(footer, text="Готово к работе", foreground=MUTED)
        self.status.grid(row=0, column=0, sticky="w")
        for variable in self.variables.values():
            variable.trace_add("write", self._schedule_preview)
        self._preview_after = None
        self.after(100, self.update_preview)

    def _combo(self, parent, row, label, key, options):
        ttk.Label(parent, text=label, style="Card.TLabel").grid(row=row, column=0, sticky="w", pady=3)
        variable = tk.StringVar(value=str(DEFAULTS[key]))
        self.variables[key] = variable
        values = [item[0] for item in options] if options and isinstance(options[0], tuple) else options
        box = ttk.Combobox(parent, textvariable=variable, values=values, state="readonly", width=18)
        if key == "line_spacing":
            box.current(2)
        box.grid(row=row, column=1, columnspan=2, sticky="ew", pady=3)

    def _entry(self, parent, row, label, key, unit):
        ttk.Label(parent, text=label, style="Card.TLabel").grid(row=row, column=0, sticky="w", pady=3)
        variable = tk.StringVar(value=str(DEFAULTS[key]))
        self.variables[key] = variable
        entry = ttk.Entry(parent, textvariable=variable, width=11, justify="right")
        entry.grid(row=row, column=1, sticky="ew", pady=3)
        ttk.Label(parent, text=unit, style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(7, 0))

    def _remove_placeholder(self, _event=None):
        if self.text.get("1.0", "end-1c").startswith("Вставьте или напишите текст здесь…"):
            self.text.delete("1.0", "end")
            self.text.unbind("<FocusIn>")

    def _on_source_modified(self, _event=None):
        if self.text.edit_modified():
            self.text.edit_modified(False)
            self._schedule_preview()

    def _schedule_preview(self, *_args):
        if self._preview_after is not None:
            try:
                self.after_cancel(self._preview_after)
            except tk.TclError:
                pass
        # Debounce fast typing/pasting so long documents don't redraw on every keystroke.
        self._preview_after = self.after(350, self.update_preview)

    def update_preview(self):
        self._preview_after = None
        source = self.text.get("1.0", "end-1c")
        placeholder = source.startswith("Вставьте или напишите текст здесь…")
        paragraphs = []
        if not placeholder:
            for raw in io.StringIO(source):
                line = raw.rstrip("\r\n")
                if line.strip():
                    paragraphs.append(line)
        display_text = "\n".join(paragraphs)

        font = self.variables["font"].get() or "Times New Roman"
        try:
            size = max(8, min(24, int(float(self.variables["font_size"].get().replace(",", ".")))))
        except (ValueError, tk.TclError):
            size = 14
        try:
            indent = max(0, min(3, float(self.variables["first_line"].get().replace(",", "."))))
            left = max(.5, min(6, float(self.variables["margin_left"].get().replace(",", "."))))
            right = max(.5, min(6, float(self.variables["margin_right"].get().replace(",", "."))))
        except (ValueError, tk.TclError):
            indent, left, right = 1.25, 3, 1.5
        spacing_value = self.variables["line_spacing"].get()
        spacing = {"Одинарный": 1, "1,15": 1.15, "Полуторный": 1.5, "Двойной": 2}.get(spacing_value, 1.5)
        alignment_value = self.variables["alignment"].get()
        alignment = {"По центру": "center", "Слева": "left"}.get(alignment_value, "left")
        try:
            pixels = lambda cm: int(self.winfo_fpixels(f"{cm}c"))
            self.preview.tag_configure(
                "formatted", font=(font, size), justify=alignment,
                lmargin1=pixels(left + indent), lmargin2=pixels(left), rmargin=pixels(right),
                spacing2=max(0, int(self.winfo_fpixels(f"{size * (spacing - 1)}p"))),
            )
        except tk.TclError:
            self.preview.tag_configure("formatted", font=("Times New Roman", size), justify=alignment)

        current_y = self.preview.yview()[0] if self.preview.index("end-1c") != "1.0" else 0
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        if display_text:
            self.preview.insert("1.0", display_text, "formatted")
        else:
            self.preview.insert("1.0", "Предпросмотр появится здесь после ввода текста.", "formatted")
        self.preview.configure(state="disabled")
        self.preview.yview_moveto(current_y)

    def _layout_independent_paste(self, event):
        keysym = str(event.keysym).lower()
        character = str(getattr(event, "char", "")).lower()
        try:
            keycode = int(event.keycode)
        except (AttributeError, TypeError, ValueError):
            keycode = 0
        # Windows virtual-key code 0x56 is the physical V key in every layout.
        if keycode == 0x56 or keysym in {"v", "м", "cyrillic_em"} or character == "м":
            return self.paste_from_clipboard()
        return None

    def paste_from_clipboard(self, _event=None):
        try:
            value = self.clipboard_get()
        except tk.TclError:
            self.bell()
            return "break"
        try:
            self.text.delete("sel.first", "sel.last")
        except tk.TclError:
            pass
        self.text.insert("insert", value)
        self.text.see("insert")
        self.text.focus_set()
        return "break"

    def copy_selection(self):
        try:
            value = self.text.get("sel.first", "sel.last")
        except tk.TclError:
            return
        self.clipboard_clear()
        self.clipboard_append(value)

    def cut_selection(self):
        self.copy_selection()
        try:
            self.text.delete("sel.first", "sel.last")
        except tk.TclError:
            pass
        self.text.focus_set()

    def select_all(self):
        self.text.tag_add("sel", "1.0", "end-1c")
        self.text.focus_set()

    def _show_text_menu(self, event):
        self.text_menu.tk_popup(event.x_root, event.y_root)
        self.text_menu.grab_release()
        return "break"

    def clear_text(self):
        self.text.delete("1.0", "end")
        self.text.focus_set()

    def reset_settings(self):
        for key, value in DEFAULTS.items():
            if key == "alignment":
                self.variables[key].set("По ширине")
            elif key == "line_spacing":
                self.variables[key].set("Полуторный")
            else:
                self.variables[key].set(str(value))
        self.status.configure(text="Настройки сброшены к значениям по умолчанию")

    def choose_pdf(self):
        path = filedialog.askopenfilename(title="Выберите PDF с требованиями", filetypes=[("PDF-файлы", "*.pdf")])
        if not path:
            return
        self.pdf_label.configure(text=Path(path).name)
        self.status.configure(text="Читаем PDF и ищем параметры…")
        threading.Thread(target=self._read_pdf, args=(path,), daemon=True).start()

    def _read_pdf(self, path):
        try:
            data = Path(path).read_bytes()
            text = extract_pdf_text(data)
            if not text:
                raise ValueError("В PDF нет текстового слоя. Если это скан, сначала выполните OCR.")
            settings, found = detect_settings(text)
            self.after(0, self._pdf_done, settings, found)
        except Exception as exc:
            self.after(0, self._pdf_error, str(exc))

    def _pdf_done(self, settings, found):
        self.apply_settings(settings)
        if found:
            self.detected_label.configure(text="Найдено: " + " · ".join(found))
            self.status.configure(text=f"PDF обработан · распознано параметров: {len(found)} · проверьте результат")
        else:
            self.detected_label.configure(text="PDF прочитан, явные параметры не найдены — задайте значения вручную.")
            self.status.configure(text="Текст требований извлечён")

    def _pdf_error(self, error):
        self.status.configure(text="Не удалось прочитать PDF")
        messagebox.showerror("Ошибка PDF", error, parent=self)

    def apply_settings(self, settings):
        for key, value in settings.items():
            if key == "alignment":
                self.variables[key].set({"left": "Слева", "center": "По центру"}.get(value, "По ширине"))
            elif key == "line_spacing":
                self.variables[key].set({1: "Одинарный", 1.15: "1,15", 1.5: "Полуторный", 2: "Двойной"}.get(value, str(value)).replace("1.15", "1,15"))
            elif key in self.variables:
                self.variables[key].set(str(value))

    def read_settings(self):
        settings = {}
        for key, variable in self.variables.items():
            value = variable.get().strip()
            if key == "font":
                settings[key] = value
            elif key == "alignment":
                settings[key] = {"Слева": "left", "По центру": "center"}.get(value, "justify")
            elif key == "line_spacing":
                settings[key] = {"Одинарный": 1, "1,15": 1.15, "Полуторный": 1.5, "Двойной": 2}.get(value, 1.5)
            else:
                try:
                    settings[key] = float(value.replace(",", "."))
                except ValueError:
                    raise ValueError(f"Проверьте значение «{key}»: нужно ввести число.") from None
        return settings

    def export_docx(self):
        text = self.text.get("1.0", "end-1c")
        if not text.strip():
            messagebox.showwarning("Нет текста", "Сначала вставьте текст для оформления.", parent=self)
            return
        try:
            settings = self.read_settings()
        except ValueError as exc:
            messagebox.showerror("Проверьте параметры", str(exc), parent=self)
            return
        path = filedialog.asksaveasfilename(title="Сохранить документ Word", defaultextension=".docx",
                                            initialfile="formatted_document.docx",
                                            filetypes=[("Документ Word", "*.docx")])
        if not path:
            return
        self.export_button.configure(state="disabled")
        self.status.configure(text="Создаём DOCX… объёмный текст может обрабатываться дольше")
        threading.Thread(target=self._make_docx, args=(text, settings, path), daemon=True).start()

    def _make_docx(self, text, settings, path):
        try:
            document = make_docx(text, settings)
            with open(path, "wb") as output:
                output.write(document.getbuffer())
            self.after(0, self._export_done, path)
        except Exception as exc:
            self.after(0, self._export_error, str(exc))

    def _export_done(self, path):
        self.export_button.configure(state="normal")
        self.status.configure(text=f"Документ сохранён: {path}")
        messagebox.showinfo("Готово", f"Документ Word успешно сохранён:\n{path}", parent=self)

    def _export_error(self, error):
        self.export_button.configure(state="normal")
        self.status.configure(text="Ошибка при создании DOCX")
        messagebox.showerror("Ошибка экспорта", error, parent=self)


if __name__ == "__main__":
    DesktopFormatter().mainloop()
