"""Word→Markdown actions using the existing shared executor/dispatcher."""
from __future__ import annotations
import os
from pathlib import Path
from tkinter import filedialog
from ..markdown_service import prepare_batch, fresh, save_batch
from ..markdown_output import validate_name
from ..pdf_output import fingerprint, unique_path
from . import dialogs


class MarkdownController:
    def __init__(self, owner):
        self.owner = owner
        self.view = owner.view.markdown_tab
        self.view.controller = self
        self.paths = ()
        self.items = ()
        self.last_result = None

    @property
    def root(self):
        return self.owner.view.root

    def _status(self, message):
        self.owner.view.set_status(message, tab=1)

    def current_item(self):
        sel = self.view.file_list.curselection()
        return self.items[sel[0]] if sel and sel[0] < len(self.items) else None

    def choose_files(self):
        if self.owner.busy:
            return
        names = filedialog.askopenfilenames(parent=self.root, filetypes=[("Word文書", "*.docx")])
        if not names:
            return
        unique = {}
        for name in names:
            path = Path(name)
            unique.setdefault(os.path.normcase(os.path.realpath(path)).casefold(), path)
        self.paths = tuple(unique.values())
        self.items = ()
        self.last_result = None
        self.view.set_selection(self.paths)
        self.view.set_busy(False)
        self._status(f"Wordファイルを{len(self.paths)}件選択しました")

    def choose_folder(self):
        if not self.owner.busy:
            folder = filedialog.askdirectory(parent=self.root)
            if folder:
                self.view.output_dir.set(folder)

    def select_preview(self):
        if not self.owner.busy:
            self.view.show_preview(self.current_item())
            self.view.set_busy(False)

    def _error(self, exc):
        self._status("Word→Markdown処理に失敗しました")
        dialogs.error("処理できませんでした", str(exc), self.root)

    def confirm(self):
        if self.owner.busy or not self.paths:
            return
        paths = self.paths
        self.items = ()
        self.view.mark_previous()
        self.view.set_items(paths, None)
        self.view.show_preview(None)
        self.view._operation = "confirm"
        progress = self.owner._progress("Markdown事前確認", tab=1)
        self.owner.submit_job(lambda: prepare_batch(paths, progress), self._confirmed, "Wordを読み取っています…", tab=1)

    def _confirmed(self, items, error):
        self.view._operation = None
        if error:
            self._error(error)
            return
        self.items = items
        self.view.set_items(self.paths, items)
        self.select_preview()
        ok = sum(i.preview is not None for i in items)
        self._status(f"事前確認：成功 {ok}件・失敗 {len(items) - ok}件")

    def copy(self):
        item = self.current_item()
        if self.owner.busy or item is None or item.preview is None:
            return
        def done(md, error):
            if error:
                self._invalidate(item.path)
                self._error(error)
                return
            self.root.clipboard_clear()
            self.root.clipboard_append(md)
            self._status("Markdownをコピーしました")
        self.owner.submit_job(lambda: fresh(item.preview), done, "入力の変更を確認しています…", tab=1)

    def _invalidate(self, path):
        from ..markdown_service import PreviewItem
        self.items = tuple(PreviewItem(i.path, error="Wordが変更・削除されたため再確認してください。") if i.path == path else i for i in self.items)
        self.view.set_items(self.paths, self.items)
        self.select_preview()

    def save(self):
        if self.owner.busy or not any(i.preview for i in self.items):
            return
        try:
            folder_text = self.view.output_dir.get().strip()
            if not folder_text or not Path(folder_text).is_dir():
                raise ValueError("保存先フォルダーを選択してください。")
            folder = Path(folder_text)
            name, replace, expected = None, False, None
            if len(self.items) == 1:
                name = validate_name(self.view.output_name.get())
                target = folder / name
                before = fingerprint(target)
                if before is not None:
                    choice = dialogs.conflict(self.root, target, kind="Markdown")
                    if choice == "cancel":
                        self._status("Markdownの保存をキャンセルしました")
                        return
                    if choice == "replace":
                        replace, expected = True, before
                    else:
                        name = unique_path(target).name
                        self.view.output_name.set(name)
            items = self.items
            self.view.mark_previous()
            self.view._operation = "save"
            progress = self.owner._progress("Markdown保存", tab=1)
            self.owner.submit_job(lambda: save_batch(items, folder, output_name=name, replace=replace,
                                                     expected=expected, progress=progress),
                                  self._saved, "Markdownを保存しています…", tab=1)
        except (OSError, ValueError) as exc:
            self._error(exc)

    def _saved(self, result, error):
        self.view._operation = None
        self.view.set_busy(False)
        if error:
            self._error(error)
            return
        self.last_result = result
        for path, reason in result.failures:
            if "再確認してください" in reason or not path.exists():
                self._invalidate(path)
        self.view.show_result(result)
        self._status(f"Markdown保存：成功 {len(result.saved)}件・失敗 {len(result.failures)}件")

    def open_result(self, folder):
        result = self.last_result
        if self.owner.busy or not result or not result.saved or (not folder and result.total != 1):
            return
        path = result.folder if folder else result.saved[0]
        try:
            if os.name == "nt":
                os.startfile(path)
            else:
                dialogs.info("保存先", str(path), self.root)
        except OSError as exc:
            self._error(exc)
