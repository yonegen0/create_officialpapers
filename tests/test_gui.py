import time
import tkinter as tk

import pytest


def _window():
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("GUI display unavailable")
    root.withdraw()
    from markdown_to_word.gui.view import TkView
    return root, TkView(root)


def test_input_modes_preserve_text_and_file_selection(tmp_path, monkeypatch):
    root, view = _window()
    try:
        assert not hasattr(view, "style")
        assert not hasattr(view, "style_combo")
        assert len(view.setting_groups) == 2
        assert view.output_name.get().startswith("職務経歴書_")
        source = tmp_path / "架空.md"
        source.write_text("# ファイル", encoding="utf-8")
        from markdown_to_word.gui import controller
        monkeypatch.setattr(controller.filedialog, "askopenfilenames", lambda **kw: (str(source),))
        view.controller.choose_file()
        assert view.file_path.get() == str(source)
        assert view.output_name.get() == "架空.docx"
        assert view.output_dir.get() == str(tmp_path)
        view.input_text.insert("1.0", "# 貼り付け内容")
        view.input_mode.set("paste")
        assert view.input_text.get("1.0", "end-1c") == "# 貼り付け内容"
        view.input_mode.set("file")
        assert view.file_path.get() == str(source)
    finally:
        view.controller.close()


def test_gui_preview_generate_busy_and_success(tmp_path):
    root, view = _window()
    try:
        view.input_mode.set("paste")
        view.input_text.insert("1.0", "# 見出し\n\n本文です。")
        view.output_name.set("出力.docx")
        view.output_dir.set(str(tmp_path))
        root.update()
        view.controller.confirm()
        assert view.controller.preview is not None
        view.controller.generate()
        assert view.controller.busy
        assert str(view.input_text.cget("state")) == "disabled"
        for _ in range(200):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert (tmp_path / "出力.docx").exists()
        assert view.controller.last_output is not None
        assert "完了" in view.status.get()
    finally:
        view.controller.close()


def test_open_failures_keep_generated_document(tmp_path, monkeypatch):
    root, view = _window()
    try:
        from markdown_to_word.gui import controller, dialogs
        output = tmp_path / "既存.docx"
        output.write_bytes(b"existing")
        view.controller.last_output = output
        errors = []
        monkeypatch.setattr(controller.os, "startfile", lambda _: (_ for _ in ()).throw(OSError("起動できません")), raising=False)
        monkeypatch.setattr(dialogs, "error", lambda title, message, parent: errors.append(title))
        view.controller.open_word()
        view.controller.open_folder()
        assert len(errors) == 2
        assert output.read_bytes() == b"existing"
    finally:
        view.controller.close()


def test_preview_metrics_invalidate_without_losing_last_output(tmp_path):
    root, view = _window()
    try:
        view.input_mode.set("paste")
        view.input_text.insert("1.0", "# 見出し\n\n本文")
        root.update()
        view.controller.confirm()
        assert view.metric_values["headings"].get() == "1"
        assert view.metric_values["characters"].get() != "—"
        previous = tmp_path / "前回.docx"
        previous.write_bytes(b"previous")
        view.controller.last_output = previous
        view.show_success(previous)

        view.input_text.insert("end-1c", "\n追加")
        root.update()
        assert view.controller.preview is None
        assert all(metric.get() == "—" for metric in view.metric_values.values())
        assert "前回生成したWordファイル" in view.success.get()
        assert view.controller.last_output == previous

        view.controller.confirm()
        assert view.controller.preview is not None
        view.output_name.set("別名.docx")
        view.output_dir.set(str(tmp_path))
        assert view.controller.preview is not None
    finally:
        view.controller.close()


def test_busy_disables_editing_and_output_actions(tmp_path):
    root, view = _window()
    try:
        path = tmp_path / "前回.docx"
        path.write_bytes(b"previous")
        view.controller.last_output = path
        view.show_success(path)

        view.set_busy(True)
        assert view.progress.winfo_manager() == "place"
        assert str(view.name_entry.cget("state")) == "disabled"
        assert str(view.dir_entry.cget("state")) == "disabled"
        assert str(view.input_text.cget("state")) == "disabled"
        assert str(view.open_button.cget("state")) == "disabled"
        assert str(view.open_folder_button.cget("state")) == "disabled"
        assert "前回生成したWordファイル" in view.success.get()

        view.set_busy(False)
        assert view.progress.winfo_manager() == ""
        assert str(view.input_text.cget("state")) == "normal"
        assert not hasattr(view, "style_combo")
        assert str(view.name_entry.cget("state")) == "normal"
        assert str(view.open_button.cget("state")) == "normal"
    finally:
        view.controller.close()



def test_gui_batch_selection_preview_generation_and_paste_compatibility(tmp_path, monkeypatch):
    root, view = _window()
    try:
        from markdown_to_word.gui import controller
        paths = [tmp_path / f"企業{i}.md" for i in range(3)]
        for index, path in enumerate(paths):
            path.write_text(f"# 会社{index}\n\n本文", encoding="utf-8")
        files = tuple(str(path) for path in paths)
        monkeypatch.setattr(controller.filedialog, "askopenfilenames", lambda **kw: files)
        view.controller.choose_file()
        assert len(view.controller.selected_files) == 3
        assert view.file_count.get() == "3件選択中"
        assert view.output_name.get() == "元ファイル名を使用"
        assert str(view.name_entry.cget("state")) == "disabled"

        # Cancelling the dialog must leave the selection unchanged.
        monkeypatch.setattr(controller.filedialog, "askopenfilenames", lambda **kw: ())
        view.controller.choose_file()
        assert len(view.controller.selected_files) == 3

        view.input_text.insert("1.0", "# 貼り付けた文章")
        view.input_mode.set("paste")
        assert view.input_text.get("1.0", "end-1c") == "# 貼り付けた文章"
        assert str(view.name_entry.cget("state")) == "normal"
        view.input_mode.set("file")
        assert str(view.name_entry.cget("state")) == "disabled"

        view.controller.confirm()
        assert view.controller.busy
        assert str(view.file_button.cget("state")) == "disabled"
        for _ in range(300):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert view.metric_values["headings"].get() == "3"  # batch '生成可能' tile

        view.controller.generate()
        assert view.controller.busy
        assert str(view.dir_entry.cget("state")) == "disabled"
        assert str(view.exit_button.cget("state")) == "disabled"
        for _ in range(400):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert len(list(tmp_path.glob("*.docx"))) == 3
        assert view.controller.last_batch_result is not None
        assert len(view.controller.last_batch_result.saved) == 3
        assert str(view.open_button.cget("state")) == "disabled"
        assert str(view.open_folder_button.cget("state")) == "normal"
        assert "3件成功" in view.success.get()

        # Switching back to a single file restores the editable filename.
        monkeypatch.setattr(controller.filedialog, "askopenfilenames", lambda **kw: (str(paths[0]),))
        view.controller.choose_file()
        assert view.output_name.get() == "企業0.docx"
        assert str(view.name_entry.cget("state")) == "normal"
    finally:
        view.controller.close()


def test_pdf_tab_preserves_markdown_state_and_shares_busy(tmp_path, monkeypatch):
    root, view = _window()
    try:
        import threading
        from markdown_to_word.gui import pdf_controller
        from markdown_to_word.pdf_converter import PdfBatchResult
        document = tmp_path / "職務経歴書.docx"
        document.write_bytes(b"old Word")
        view.input_mode.set("paste")
        view.input_text.insert("1.0", "# Wordタブの入力")
        view.output_name.set("word-result.docx")
        root.update()
        assert len(view.notebook.tabs()) == 3
        assert view.notebook.tab(0, "text") == "Markdown → Word"
        assert view.notebook.tab(1, "text") == "Word → Markdown"
        assert view.notebook.tab(2, "text") == "Word → PDF"
        assert view.notebook.index("current") == 0
        monkeypatch.setattr(
            pdf_controller.filedialog, "askopenfilenames", lambda **kwargs: (str(document), str(document)),
        )
        view.controller.pdf.choose_files()
        assert view.pdf_tab.file_count.get() == "1件選択中"
        assert view.pdf_tab.output_dir.get() == str(tmp_path)
        view.notebook.select(2)
        root.update()
        assert view.input_text.get("1.0", "end-1c") == "# Wordタブの入力"
        release = threading.Event()
        def mock_convert(files, folder, **kwargs):
            release.wait(5)
            output = folder / "職務経歴書.pdf"
            output.write_bytes(b"%PDF-1.7\n%%EOF")
            return PdfBatchResult(folder, 1, 1, (output,), ())
        monkeypatch.setattr(pdf_controller, "convert_pdf_files", mock_convert)
        view.controller.pdf.convert()
        assert view.controller.busy
        assert str(view.pdf_tab.convert_button.cget("state")) == "disabled"
        assert str(view.markdown_tab.file_button.cget("state")) == "disabled"
        assert str(view.generate_button.cget("state")) == "disabled"
        assert str(view.file_button.cget("state")) == "disabled"
        assert str(view.pdf_tab.name_entry.cget("state")) == "disabled"
        view.controller.generate()  # Must not start a second job while PDF is running.
        assert view.controller.busy
        release.set()
        for _ in range(200):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert str(view.pdf_tab.convert_button.cget("state")) == "normal"
        assert str(view.pdf_tab.open_button.cget("state")) == "normal"
        assert view.input_text.get("1.0", "end-1c") == "# Wordタブの入力"
        assert view.output_name.get() == "word-result.docx"
        view.notebook.select(0)
        assert view.pdf_tab.result.get().startswith("PDF変換完了")
        assert document.read_bytes() == b"old Word"
    finally:
        if view.controller.busy:
            release.set()
            for _ in range(200):
                root.update()
                if not view.controller.busy:
                    break
                time.sleep(0.01)
        view.controller.close()


def test_word_to_markdown_tab_preview_and_save(tmp_path, monkeypatch):
    from docx import Document
    from markdown_to_word.gui import markdown_controller
    path = tmp_path / "resume.docx"
    doc = Document()
    doc.add_paragraph("職務経歴書")
    doc.add_paragraph("氏名：架空")
    doc.add_paragraph("本文")
    doc.save(path)
    root, view = _window()
    try:
        monkeypatch.setattr(markdown_controller.filedialog, "askopenfilenames", lambda **kw: (str(path),))
        ctrl = view.controller.markdown
        view.notebook.select(1)
        ctrl.choose_files()
        ctrl.confirm()
        assert view.controller.busy
        assert str(view.pdf_tab.convert_button.cget("state")) == "disabled"
        for _ in range(400):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert ctrl.items[0].preview is not None
        preview = ctrl.items[0].preview.markdown
        assert view.markdown_tab.preview_text.get("1.0", "end-1c") == preview
        view.notebook.select(0)
        view.notebook.select(1)
        assert view.markdown_tab.preview_text.get("1.0", "end-1c") == preview
        ctrl.save()
        for _ in range(400):
            root.update()
            if not view.controller.busy:
                break
            time.sleep(0.01)
        assert not view.controller.busy
        assert (tmp_path / "resume.md").read_bytes() == preview.encode("utf-8")
    finally:
        view.controller.close()
