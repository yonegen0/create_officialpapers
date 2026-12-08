from docx import Document
import pytest

from markdown_to_word.errors import InputChangedError
from markdown_to_word.markdown_service import prepare, prepare_batch, save_batch, fresh
from markdown_to_word.markdown_output import save_markdown, validate_name
from markdown_to_word.pdf_output import fingerprint


def make(path, text):
    doc = Document()
    doc.add_paragraph("職務経歴書")
    doc.add_paragraph(text)
    doc.save(path)


def test_preview_copy_save_and_source_change(tmp_path):
    path = tmp_path / "履歴.docx"
    make(path, "日本語の本文")
    original = path.read_bytes()
    items = prepare_batch((path,))
    preview = items[0].preview
    assert preview is not None
    assert fresh(preview) == preview.markdown
    result = save_batch(items, tmp_path)
    assert result.saved[0].read_bytes() == preview.markdown.encode("utf-8")
    assert path.read_bytes() == original
    make(path, "変更後")
    with pytest.raises(InputChangedError):
        fresh(preview)
    assert save_batch(items, tmp_path).failures


def test_batch_collision_and_partial_failure(tmp_path):
    a = tmp_path / "A.docx"
    b = tmp_path / "B.docx"
    make(a, "本文")
    b.write_bytes(b"invalid")
    old = tmp_path / "A.md"
    old.write_text("existing", encoding="utf-8")
    result = save_batch(prepare_batch((a, b)), tmp_path)
    assert len(result.saved) == len(result.failures) == 1
    assert result.saved[0].name == "A (1).md"
    assert old.read_text(encoding="utf-8") == "existing"


def test_save_protects_existing_and_validates_name(tmp_path):
    target = tmp_path / "file.md"
    target.write_text("old", encoding="utf-8")
    before = fingerprint(target)
    target.write_text("modified existing", encoding="utf-8")
    with pytest.raises(ValueError):
        save_markdown("new\n", target, replace=True, expected=before)
    with pytest.raises(FileExistsError):
        save_markdown("new\n", target)
    assert target.read_text(encoding="utf-8") == "modified existing"
    assert not list(tmp_path.glob(".mtw-md-*"))
    for name in ("../a.md", "CON.md", "file.docx"):
        with pytest.raises(ValueError):
            validate_name(name)
