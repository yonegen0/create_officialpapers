"""Three-step Word→Markdown tab with read-only preview."""
from __future__ import annotations

import tkinter as tk
from tkinter import font as tkfont, ttk

from ..markdown_output import validate_name
from .visuals import Card, px, step_heading


class MarkdownTab:
    def __init__(self, parent, root):
        self.root = root
        self.controller = None
        self.batch = False
        self.output_dir = tk.StringVar()
        self.output_name = tk.StringVar()
        self.metrics = tk.StringVar(value="事前確認を実行してください。")
        self.metric_values = [tk.StringVar(value="—") for _ in range(4)]
        self.warning = tk.StringVar()
        self.result = tk.StringVar()
        self.file_count = tk.StringVar(value="Wordファイルは未選択です")
        self.selected_path = tk.StringVar()
        self.aggregate = tk.StringVar()
        self.preview_title = tk.StringVar(value="プレビュー未選択")
        self._scroll_pending = None
        self._metric_columns = None
        self._settings_columns = None
        self._popup = None
        self._previous_result = False
        self._operation = None
        colors = root._word_colors
        families = set(tkfont.families(root))
        mono = next((name for name in ("MS Gothic", "ＭＳ ゴシック", "Consolas") if name in families),
                    tkfont.nametofont("TkFixedFont").cget("family"))
        self.preview_font = (mono, 10)
        self.canvas = tk.Canvas(parent, background=colors["bg"], borderwidth=0, highlightthickness=0, takefocus=0)
        scroll = ttk.Scrollbar(parent, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = ttk.Frame(self.canvas, style="App.TFrame", padding=(px(root, 20), px(root, 18)))
        self.window = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._schedule_scroll)
        self.canvas.bind("<Configure>", self._resize)

        card = self._card("STEP 1  Wordファイルを選択")
        ttk.Label(card, text=".docxファイルを1件または複数選択できます。",
                  style="CardMuted.TLabel").pack(anchor="w", pady=(0, px(root, 8)))
        self.file_button = ttk.Button(card, text="Wordファイルを選択…", style="App.TButton",
                                      command=lambda: self.controller.choose_files())
        self.file_button.pack(anchor="w")
        ttk.Label(card, textvariable=self.file_count, style="CardMuted.TLabel").pack(anchor="w", pady=px(root, 5))
        self.listing = ttk.Frame(card, style="Card.TFrame")
        self.file_list = tk.Listbox(self.listing, height=1, exportselection=False, selectmode="browse",
                                    activestyle="none", relief="solid", borderwidth=1,
                                    font=(root._word_font_family, 9), bg=colors["card"], fg=colors["text"])
        self.file_scroll = ttk.Scrollbar(self.listing, orient="vertical", command=self.file_list.yview)
        horizontal = ttk.Scrollbar(self.listing, orient="horizontal", command=self.file_list.xview)
        self.file_list.configure(yscrollcommand=self.file_scroll.set, xscrollcommand=horizontal.set)
        self.file_list.grid(row=0, column=0, sticky="nsew")
        self.file_scroll.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        self.listing.columnconfigure(0, weight=1)
        self.file_list.bind("<<ListboxSelect>>", lambda e: self.controller.select_preview())
        self.file_list.bind("<MouseWheel>", lambda e: self._wheel(self.file_list, e))
        self.path_entry = ttk.Entry(card, textvariable=self.selected_path, state="readonly", style="App.TEntry")
        self.path_caption = ttk.Label(card, text="選択中のパス（横スクロールで確認できます）",
                                      style="CardMuted.TLabel")

        card = self._card("STEP 2  変換内容の事前確認")
        ttk.Label(card, text="一覧から確認するファイルを選択し、Markdownの全文を確認できます。",
                  style="CardMuted.TLabel", wraplength=px(root, 450), justify="left").pack(fill="x", pady=(0, px(root, 8)))
        self.preview_button = ttk.Button(card, text="事前確認", style="App.TButton",
                                         command=lambda: self.controller.confirm(), state="disabled")
        self.preview_button.pack(anchor="w")
        self.aggregate_label = ttk.Label(card, textvariable=self.aggregate, style="CardMuted.TLabel", justify="left")
        self.aggregate_label.pack(fill="x", pady=px(root, 5))
        self.title_label = ttk.Label(card, textvariable=self.preview_title, style="CardMuted.TLabel", justify="left")
        self.title_label.pack(fill="x")
        self.metric_frame = ttk.Frame(card, style="Card.TFrame")
        self.metric_frame.pack(fill="x", pady=px(root, 6))
        self.metric_tiles = []
        for label, value in zip(("文字数", "見出し", "表", "箇条書き"), self.metric_values):
            tile = ttk.Frame(self.metric_frame, style="Metric.TFrame", padding=px(root, 10))
            ttk.Frame(tile, style="MetricAccent.TFrame", width=px(root, 19), height=px(root, 3)).pack(anchor="w", pady=(0, px(root, 7)))
            ttk.Label(tile, text=label, style="MetricTitle.TLabel").pack(anchor="w")
            ttk.Label(tile, textvariable=value, style="MetricValue.TLabel").pack(anchor="w", pady=(px(root, 3), 0))
            self.metric_tiles.append(tile)
        self.metric_frame.bind("<Configure>", self._adapt_metrics)
        self._adapt_metrics()
        self.warning_label = ttk.Label(card, textvariable=self.warning, style="CardMuted.TLabel", justify="left")
        self.warning_label.pack(fill="x")
        card.bind("<Configure>", lambda e: self._wrap(e, self.warning_label, self.aggregate_label, self.title_label), add="+")
        frame = ttk.Frame(card, style="Card.TFrame")
        frame.pack(fill="x", pady=px(root, 6))
        self.preview_text, _ = self._text_area(frame, height=12, wrap="word")
        self.preview_text.bind("<MouseWheel>", lambda e: self._wheel(self.preview_text, e))
        actions = ttk.Frame(card, style="Card.TFrame")
        actions.pack(fill="x")
        self.copy_button = ttk.Button(actions, text="Markdownをコピー", style="App.TButton",
                                      command=lambda: self.controller.copy(), state="disabled")
        self.copy_button.pack(side="right")
        self.expand_button = ttk.Button(actions, text="拡大表示", style="App.TButton",
                                        command=self.expand_preview, state="disabled")
        self.expand_button.pack(side="right", padx=(0, px(root, 8)))

        card = self._card("STEP 3  Markdownを保存")
        self.settings = ttk.Frame(card, style="Card.TFrame")
        self.settings.pack(fill="x")
        name_group = ttk.Frame(self.settings, style="Card.TFrame")
        ttk.Label(name_group, text="出力ファイル名", style="CardMuted.TLabel").pack(anchor="w", pady=(0, px(root, 5)))
        self.name_entry = ttk.Entry(name_group, textvariable=self.output_name, style="App.TEntry")
        self.name_entry.pack(fill="x")
        folder_group = ttk.Frame(self.settings, style="Card.TFrame")
        ttk.Label(folder_group, text="保存先フォルダー", style="CardMuted.TLabel").pack(anchor="w", pady=(0, px(root, 5)))
        row = ttk.Frame(folder_group, style="Card.TFrame")
        row.pack(fill="x")
        self.folder_button = ttk.Button(row, text="参照…", style="App.TButton",
                                        command=lambda: self.controller.choose_folder())
        self.folder_button.pack(side="right", padx=(px(root, 6), 0))
        self.dir_entry = ttk.Entry(row, textvariable=self.output_dir, style="App.TEntry")
        self.dir_entry.pack(side="left", fill="x", expand=True)
        self.setting_groups = (name_group, folder_group)
        self.settings.bind("<Configure>", self._adapt_settings)
        self._adapt_settings()
        self.save_hint = ttk.Label(card, style="CardMuted.TLabel", justify="left")
        self.save_hint.pack(fill="x", pady=(px(root, 8), 0))
        self.save_button = ttk.Button(card, text="Markdownを保存", style="Primary.TButton",
                                      command=lambda: self.controller.save(), state="disabled")
        self.save_button.pack(anchor="w", pady=(px(root, 8), 0))
        self.result_label = ttk.Label(card, textvariable=self.result, style="CardMuted.TLabel", justify="left")
        self.result_label.pack(fill="x", pady=px(root, 8))
        card.bind("<Configure>", lambda e: self._wrap(e, self.result_label, self.save_hint), add="+")
        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill="x")
        self.open_button = ttk.Button(row, text="Markdownを開く", style="App.TButton", state="disabled",
                                      command=lambda: self.controller.open_result(False))
        self.open_button.pack(side="left", padx=(0, px(root, 8)))
        self.open_folder_button = ttk.Button(row, text="保存先を開く", style="App.TButton", state="disabled",
                                             command=lambda: self.controller.open_result(True))
        self.open_folder_button.pack(side="left")
        for var in (self.output_dir, self.output_name):
            var.trace_add("write", self._settings_changed)
        self._settings_changed()

    def _card(self, title):
        card = Card(self.inner, padding=16)
        card.pack(fill="x", pady=(0, px(self.root, 10)))
        step_heading(card.content, self.root, title)
        return card.content

    def _wrap(self, event, *labels):
        width = max(100, event.width - px(self.root, 12))
        for label in labels:
            if int(label.cget("wraplength")) != width:
                label.configure(wraplength=width)

    def _resize(self, event):
        width = max(1, event.width)
        if self.canvas.itemcget(self.window, "width") != str(width):
            self.canvas.itemconfigure(self.window, width=width)
        self._schedule_scroll()

    def _schedule_scroll(self, event=None):
        if self._scroll_pending is None:
            self._scroll_pending = self.canvas.after_idle(self._finish_scroll)

    def _finish_scroll(self):
        self._scroll_pending = None
        if self.canvas.winfo_exists():
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _wheel(self, widget, event):
        units = -int(event.delta / 120)
        first, last = widget.yview()
        if (units < 0 and first <= 0) or (units > 0 and last >= 1):
            self.canvas.yview_scroll(units, "units")
        elif units:
            widget.yview_scroll(units, "units")
        return "break"

    def _adapt_metrics(self, event=None):
        width = event.width if event else self.metric_frame.winfo_width()
        columns = 4 if width >= px(self.root, 550) else 2
        if columns == self._metric_columns:
            return
        self._metric_columns = columns
        for tile in self.metric_tiles:
            tile.grid_forget()
        for col in range(4):
            self.metric_frame.columnconfigure(col, weight=1 if col < columns else 0)
        for index, tile in enumerate(self.metric_tiles):
            tile.grid(row=index // columns, column=index % columns, sticky="nsew",
                      padx=(0, px(self.root, 8)) if index % columns != columns - 1 else 0,
                      pady=(0, px(self.root, 8)) if index < 4 - columns else 0)

    def _adapt_settings(self, event=None):
        width = event.width if event else self.settings.winfo_width()
        columns = 2 if width >= px(self.root, 720) else 1
        if columns == self._settings_columns:
            return
        self._settings_columns = columns
        for group in self.setting_groups:
            group.grid_forget()
        for col in range(2):
            self.settings.columnconfigure(col, weight=(2, 3)[col] if columns == 2 else int(col == 0))
        for index, group in enumerate(self.setting_groups):
            group.grid(row=0 if columns == 2 else index, column=index if columns == 2 else 0,
                       sticky="ew", padx=(0, px(self.root, 10)) if columns == 2 and index == 0 else 0,
                       pady=(0, px(self.root, 9)) if columns == 1 and index == 0 else 0)

    def _text_area(self, frame, *, height, wrap):
        colors = self.root._word_colors
        widget = tk.Text(frame, height=height, wrap=wrap, state="disabled", font=self.preview_font,
                         bg=colors["card"], fg=colors["text"], relief="solid", borderwidth=1,
                         padx=px(self.root, 8), pady=px(self.root, 8))
        vertical = ttk.Scrollbar(frame, orient="vertical", command=widget.yview)
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=widget.xview)
        widget.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        widget.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        if wrap == "none":
            horizontal.grid(row=1, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)
        widget.bind("<<Copy>>", self._copy_event)
        return widget, horizontal

    def _copy_event(self, event=None):
        if self.controller:
            self.controller.copy()
        return "break"

    @staticmethod
    def _put_text(widget, value):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", value)
        widget.configure(state="disabled")

    def expand_preview(self):
        item = self.controller.current_item()
        if self.controller.owner.busy or not item or not item.preview:
            return
        if self._popup is not None:
            self._popup.lift()
            return
        popup = tk.Toplevel(self.root)
        self._popup = popup
        popup.title("Markdownプレビュー")
        popup.transient(self.root)
        popup.geometry(f"{min(px(self.root, 900), popup.winfo_screenwidth())}x{min(px(self.root, 650), popup.winfo_screenheight())}")
        outer = ttk.Frame(popup, style="App.TFrame", padding=px(self.root, 16))
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=item.path.name, style="Muted.TLabel", wraplength=px(self.root, 480)).pack(anchor="w")
        frame = ttk.Frame(outer, style="App.TFrame")
        frame.pack(fill="both", expand=True, pady=px(self.root, 8))
        widget, horizontal = self._text_area(frame, height=12, wrap="word")
        self._put_text(widget, item.preview.markdown)
        row = ttk.Frame(outer, style="App.TFrame")
        row.pack(fill="x")
        def toggle():
            nowrap = widget.cget("wrap") != "none"
            widget.configure(wrap="none" if nowrap else "word")
            if nowrap:
                horizontal.grid(row=1, column=0, sticky="ew")
            else:
                horizontal.grid_remove()
        ttk.Button(row, text="折り返し切替", style="App.TButton", command=toggle).pack(side="left")
        ttk.Button(row, text="閉じる", style="App.TButton", command=self.close_preview).pack(side="right")
        self.popup_copy = ttk.Button(row, text="全文をコピー", style="Primary.TButton", command=lambda: self.controller.copy())
        self.popup_copy.pack(side="right", padx=px(self.root, 8))
        popup.protocol("WM_DELETE_WINDOW", self.close_preview)
        popup.bind("<Escape>", lambda e: self.close_preview())
        popup.grab_set()
        popup.focus_set()

    def close_preview(self):
        if self._popup is not None:
            popup, self._popup = self._popup, None
            popup.destroy()

    def set_selection(self, paths):
        self.close_preview()
        self.batch = len(paths) > 1
        self.output_dir.set(str(paths[0].parent))
        self.output_name.set("元ファイル名を使用" if self.batch else paths[0].stem + ".md")
        self.file_count.set(f"{len(paths)}件選択中")
        self.listing.pack(fill="x")
        self.path_caption.pack(anchor="w", pady=(px(self.root, 5), 0))
        self.path_entry.pack(fill="x")
        self.file_list.configure(height=min(4, len(paths)))
        if self.batch:
            self.file_scroll.grid()
        else:
            self.file_scroll.grid_remove()
        self.set_items(paths, None, preserve=False)
        self.show_preview(None)
        self.clear_result()
        self.canvas.yview_moveto(0)

    def set_items(self, paths, items, preserve=True):
        sel = self.file_list.curselection()
        index = sel[0] if preserve and sel and sel[0] < len(paths) else 0
        self.file_list.delete(0, "end")
        for i, path in enumerate(paths):
            status = "未確認"
            if items:
                item = items[i]
                status = ("読込失敗・要再確認" if item.preview is None else
                          "警告あり" if item.preview.extraction.warnings or not item.preview.extraction.compatible else "確認済み")
            self.file_list.insert("end", f"［{status}］ {path.name}")
        if paths:
            self.file_list.selection_set(index)
            self.file_list.activate(index)
            self.file_list.see(index)
            self.selected_path.set(str(paths[index]))
        if self.batch and items:
            ok = sum(i.preview is not None for i in items)
            warned = sum(bool(i.preview and (i.preview.extraction.warnings or not i.preview.extraction.compatible)) for i in items)
            self.aggregate.set(f"選択 {len(paths)}件 ｜ 保存可能 {ok}件 ｜ 警告あり {warned}件 ｜ 失敗 {len(items) - ok}件")
        else:
            self.aggregate.set("複数ファイルは一括で事前確認できます。" if self.batch else "")

    def show_preview(self, item):
        self.close_preview()
        selected = self.file_list.curselection()
        paths = self.controller.paths if self.controller else ()
        path = paths[selected[0]] if selected and selected[0] < len(paths) else None
        self.selected_path.set(str(path) if path else "")
        self.preview_title.set(f"確認対象：{path.name}" if path else "プレビュー未選択")
        self._put_text(self.preview_text, item.preview.markdown if item and item.preview else "")
        values = ("—",) * 4
        if item and item.preview:
            data = item.preview.extraction
            values = (f"{data.characters:,}", str(data.headings), str(data.tables), str(data.list_items))
            self.metrics.set(f"文字数：{data.characters:,}  見出し：{data.headings}  表：{data.tables}  箇条書き：{data.list_items}")
            status = "既存パーサー確認済み" if data.compatible else "再生成互換性は保証されません"
            self.warning.set(status + f"｜警告 {len(data.warnings)}件" + ("\n" + "\n".join(data.warnings) if data.warnings else ""))
            self.warning_label.configure(style="Success.TLabel" if data.compatible and not data.warnings else "Warning.TLabel")
        else:
            self.metrics.set("事前確認を実行してください。" if not item else "読込失敗")
            self.warning.set(item.error or "読込失敗" if item else "事前確認を実行してください。")
            self.warning_label.configure(style="Error.TLabel" if item else "CardMuted.TLabel")
        for var, value in zip(self.metric_values, values):
            var.set(value)

    def _settings_changed(self, *args):
        if self.controller is not None:
            self.set_busy(self.controller.owner.busy)
        else:
            self.save_hint.configure(text="UTF-8（BOMなし）で保存します。元のWordは変更しません。")

    def _valid_settings(self):
        if not self.output_dir.get().strip():
            return False
        if not self.batch:
            try:
                validate_name(self.output_name.get())
            except ValueError:
                return False
        return True

    def set_busy(self, busy):
        if self.controller is None:
            return
        controller = self.controller
        for widget in (self.file_button, self.folder_button, self.dir_entry, self.name_entry, self.file_list):
            widget.configure(state="disabled" if busy else "normal")
        if self.batch:
            self.name_entry.configure(state="disabled")
        item = controller.current_item()
        self.preview_button.configure(state="normal" if not busy and controller.paths else "disabled")
        can_copy = bool(not busy and item and item.preview)
        self.copy_button.configure(state="normal" if can_copy else "disabled")
        self.expand_button.configure(state="normal" if can_copy else "disabled")
        if self._popup is not None:
            self.popup_copy.configure(state="normal" if can_copy else "disabled")
        ok = sum(i.preview is not None for i in controller.items)
        valid = self._valid_settings()
        self.save_button.configure(state="normal" if not busy and ok and valid else "disabled",
                                   text="保存中…" if busy and self._operation == "save" else
                                   f"Markdownを{ok}件まとめて保存" if self.batch and ok else "Markdownを保存")
        hint = "UTF-8（BOMなし）で保存します。元のWordは変更しません。"
        if ok and not valid:
            hint = "保存先と有効な出力ファイル名を指定してください。"
        elif self.batch and ok:
            hint += f" 保存可能 {ok}件／選択 {len(controller.paths)}件。同名は自動連番。"
        self.save_hint.configure(text=hint)
        result = controller.last_result
        self.open_button.configure(state="normal" if not busy and result and result.total == 1 and result.saved else "disabled")
        self.open_folder_button.configure(state="normal" if not busy and result and result.saved else "disabled")

    def clear_result(self):
        self._previous_result = False
        self.result.set("")
        self.result_label.configure(style="CardMuted.TLabel")

    def mark_previous(self):
        if self.controller.last_result:
            self.show_result(self.controller.last_result, previous=True)

    def show_result(self, result, previous=False):
        self._previous_result = previous
        prefix = "前回の保存結果：" if previous else ""
        lines = [prefix + f"Markdown保存{'停止' if result.stopped_reason else '完了'}：成功 {len(result.saved)}件・失敗 {len(result.failures)}件・未処理 {result.total - result.processed}件・警告 {len(result.warnings)}件"]
        lines.extend(f"成功：{p.name}" for p in result.saved)
        lines.extend(f"失敗：{p.name} — {reason}" for p, reason in result.failures)
        lines.extend(f"警告：{p.name} — {reason}" for p, reason in result.warnings)
        if result.stopped_reason:
            lines.append("停止：" + result.stopped_reason)
        lines.append(f"保存先：{result.folder}")
        self.result.set("\n".join(lines))
        self.result_label.configure(style="Error.TLabel" if not result.saved else
                                    "Warning.TLabel" if result.failures or result.warnings or result.stopped_reason else "Success.TLabel")
        self.set_busy(self.controller.owner.busy)
