"""Three-step Word→Markdown tab with read-only preview."""
from __future__ import annotations
import tkinter as tk
from tkinter import ttk
from .visuals import Card, px, step_heading


class MarkdownTab:
    def __init__(self, parent, root):
        self.root = root
        self.controller = None
        self.batch = False
        self.output_dir = tk.StringVar()
        self.output_name = tk.StringVar()
        self.metrics = tk.StringVar(value="事前確認を実行してください。")
        self.warning = tk.StringVar()
        self.result = tk.StringVar()
        self.file_count = tk.StringVar(value="Wordファイルは未選択です")
        colors = root._word_colors
        self.canvas = tk.Canvas(parent, background=colors["bg"], borderwidth=0, highlightthickness=0)
        scroll = ttk.Scrollbar(parent, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = ttk.Frame(self.canvas, style="App.TFrame", padding=(px(root, 20), px(root, 18)))
        window = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(window, width=max(1, e.width)))
        card = self._card("STEP 1  Wordファイルを選択")
        self.file_button = ttk.Button(card, text="Wordファイルを選択…", style="App.TButton",
                                      command=lambda: self.controller.choose_files())
        self.file_button.pack(anchor="w")
        ttk.Label(card, textvariable=self.file_count, style="CardMuted.TLabel").pack(anchor="w", pady=px(root, 5))
        listing = ttk.Frame(card, style="Card.TFrame")
        listing.pack(fill="x")
        self.file_list = tk.Listbox(listing, height=4, exportselection=False,
                                    font=(root._word_font_family, 9), bg=colors["card"], fg=colors["text"])
        bar = ttk.Scrollbar(listing, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=bar.set)
        self.file_list.pack(side="left", fill="both", expand=True)
        bar.pack(side="right", fill="y")
        self.file_list.bind("<<ListboxSelect>>", lambda e: self.controller.select_preview())
        self.file_list.bind("<MouseWheel>", lambda e: self._wheel(self.file_list, e))
        card = self._card("STEP 2  変換内容の事前確認")
        self.preview_button = ttk.Button(card, text="事前確認", style="Primary.TButton",
                                         command=lambda: self.controller.confirm(), state="disabled")
        self.preview_button.pack(anchor="w")
        ttk.Label(card, textvariable=self.metrics, style="CardMuted.TLabel").pack(anchor="w", pady=px(root, 6))
        warning = ttk.Label(card, textvariable=self.warning, style="Warning.TLabel", justify="left")
        warning.pack(fill="x")
        card.bind("<Configure>", lambda e: warning.configure(wraplength=max(100, e.width - px(root, 12))), add="+")
        frame = ttk.Frame(card, style="Card.TFrame")
        frame.pack(fill="x", pady=px(root, 6))
        self.preview_text = tk.Text(frame, height=10, wrap="word", state="disabled",
                                    font=(root._word_font_family, 10), bg=colors["card"], fg=colors["text"])
        bar = ttk.Scrollbar(frame, orient="vertical", command=self.preview_text.yview)
        self.preview_text.configure(yscrollcommand=bar.set)
        self.preview_text.pack(side="left", fill="both", expand=True)
        bar.pack(side="right", fill="y")
        self.preview_text.bind("<MouseWheel>", lambda e: self._wheel(self.preview_text, e))
        self.copy_button = ttk.Button(card, text="Markdownをコピー", style="App.TButton",
                                      command=lambda: self.controller.copy(), state="disabled")
        self.copy_button.pack(anchor="e")
        card = self._card("STEP 3  Markdownを保存")
        ttk.Label(card, text="保存先フォルダー", style="CardMuted.TLabel").pack(anchor="w")
        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill="x", pady=px(root, 5))
        self.dir_entry = ttk.Entry(row, textvariable=self.output_dir, style="App.TEntry")
        self.dir_entry.pack(side="left", fill="x", expand=True)
        self.folder_button = ttk.Button(row, text="参照…", style="App.TButton",
                                        command=lambda: self.controller.choose_folder())
        self.folder_button.pack(side="right", padx=px(root, 5))
        ttk.Label(card, text="ファイル名（1件のみ編集可能）", style="CardMuted.TLabel").pack(anchor="w")
        self.name_entry = ttk.Entry(card, textvariable=self.output_name, style="App.TEntry")
        self.name_entry.pack(fill="x", pady=px(root, 5))
        self.save_button = ttk.Button(card, text="Markdownを生成", style="Primary.TButton",
                                      command=lambda: self.controller.save(), state="disabled")
        self.save_button.pack(anchor="w")
        result = ttk.Label(card, textvariable=self.result, style="CardMuted.TLabel", justify="left")
        result.pack(fill="x", pady=px(root, 8))
        card.bind("<Configure>", lambda e: result.configure(wraplength=max(100, e.width - px(root, 12))), add="+")
        row = ttk.Frame(card, style="Card.TFrame")
        row.pack(fill="x")
        self.open_button = ttk.Button(row, text="Markdownを開く", style="App.TButton", state="disabled",
                                      command=lambda: self.controller.open_result(False))
        self.open_button.pack(side="left", padx=(0, px(root, 8)))
        self.open_folder_button = ttk.Button(row, text="保存先を開く", style="App.TButton", state="disabled",
                                             command=lambda: self.controller.open_result(True))
        self.open_folder_button.pack(side="left")

    def _card(self, title):
        card = Card(self.inner, padding=16)
        card.pack(fill="x", pady=(0, px(self.root, 10)))
        step_heading(card.content, self.root, title)
        return card.content

    def _wheel(self, widget, event):
        widget.yview_scroll(-int(event.delta / 120) if event.delta else 0, "units")
        return "break"

    def set_selection(self, paths):
        self.batch = len(paths) > 1
        self.output_dir.set(str(paths[0].parent))
        self.output_name.set("元ファイル名を使用" if self.batch else paths[0].stem + ".md")
        self.file_count.set(f"{len(paths)}件選択中")
        self.set_items(paths, None)
        self.show_preview(None)
        self.result.set("")

    def set_items(self, paths, items):
        self.file_list.delete(0, "end")
        for index, path in enumerate(paths):
            status = ""
            if items:
                item = items[index]
                status = ("［失敗］" if item.preview is None else
                          "［警告］" if item.preview.extraction.warnings else "［確認済］")
            self.file_list.insert("end", status + str(path))
        if paths:
            self.file_list.selection_set(0)

    def show_preview(self, item):
        self.preview_text.configure(state="normal")
        self.preview_text.delete("1.0", "end")
        if item and item.preview:
            data = item.preview.extraction
            self.preview_text.insert("1.0", data.markdown)
            self.metrics.set(f"文字数：{data.characters:,}  見出し：{data.headings}  表：{data.tables}  箇条書き：{data.list_items}")
            status = "既存パーサー確認済み" if data.compatible else "再生成互換性は保証されません"
            self.warning.set(status + f"｜警告 {len(data.warnings)}件\n" + "\n".join(data.warnings))
        else:
            self.metrics.set("事前確認を実行してください。" if not item else "読込失敗")
            self.warning.set(item.error or "" if item else "")
        self.preview_text.configure(state="disabled")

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
        self.copy_button.configure(state="normal" if not busy and item and item.preview else "disabled")
        self.save_button.configure(state="normal" if not busy and any(i.preview for i in controller.items) else "disabled")
        result = controller.last_result
        self.open_button.configure(state="normal" if not busy and result and result.total == 1 and result.saved else "disabled")
        self.open_folder_button.configure(state="normal" if not busy and result and result.saved else "disabled")

    def show_result(self, result):
        lines = [f"Markdown生成{'停止' if result.stopped_reason else '完了'}：成功 {len(result.saved)}件・失敗 {len(result.failures)}件・未処理 {result.total - result.processed}件・警告 {len(result.warnings)}件"]
        lines.extend(f"成功：{p.name}" for p in result.saved)
        lines.extend(f"失敗：{p.name} — {reason}" for p, reason in result.failures)
        lines.extend(f"警告：{p.name} — {reason}" for p, reason in result.warnings)
        if result.stopped_reason:
            lines.append("停止：" + result.stopped_reason)
        self.result.set("\n".join(lines))
        self.set_busy(False)
