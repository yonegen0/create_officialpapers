"""Immutable preview, freshness checks and independent batch saves."""
from __future__ import annotations
import errno
import hashlib
import os
from dataclasses import dataclass
from pathlib import Path
from .errors import ConversionError, InputChangedError
from .word_to_markdown import Extraction, extract
from .markdown_output import save_markdown, validate_name


@dataclass(frozen=True)
class MarkdownPreview:
    source_path: Path
    fingerprint: str
    extraction: Extraction

    @property
    def markdown(self):
        return self.extraction.markdown


@dataclass(frozen=True)
class PreviewItem:
    path: Path
    preview: MarkdownPreview | None = None
    error: str | None = None


@dataclass(frozen=True)
class MarkdownBatchResult:
    folder: Path
    total: int
    saved: tuple[Path, ...]
    failures: tuple[tuple[Path, str], ...]
    warnings: tuple[tuple[Path, str], ...]
    stopped_reason: str | None = None

    @property
    def processed(self):
        return len(self.saved) + len(self.failures)


def prepare(path):
    path = Path(path)
    if path.suffix.lower() != ".docx":
        raise ConversionError(".docx ファイルを選択してください。")
    data = path.read_bytes()
    return MarkdownPreview(path, hashlib.sha256(data).hexdigest(), extract(data))


def fresh(preview):
    if hashlib.sha256(preview.source_path.read_bytes()).hexdigest() != preview.fingerprint:
        raise InputChangedError("事前確認後にWordが変更されました。再確認してください。")
    return preview.markdown


def prepare_batch(paths, progress=None):
    result = []
    for path in paths:
        try:
            result.append(PreviewItem(path, prepare(path)))
        except (OSError, ConversionError) as exc:
            result.append(PreviewItem(path, error=str(exc)))
        if progress:
            ok = sum(i.preview is not None for i in result)
            progress(len(result), len(paths), path.name, ok, len(result) - ok)
    return tuple(result)


def save_batch(items, folder, *, output_name=None, replace=False, expected=None, progress=None):
    folder = Path(folder)
    saved, failures, warnings = [], [], []
    stopped = None
    if not folder.is_dir():
        return MarkdownBatchResult(folder, len(items), (), (), (), "保存先フォルダーが存在しません。")
    for item in items:
        if not folder.is_dir():
            stopped = "保存先フォルダーが消失しました。"
            break
        if item.preview is None:
            failures.append((item.path, item.error or "事前確認失敗"))
        else:
            try:
                md = fresh(item.preview)
                name = validate_name(output_name if output_name is not None and len(items) == 1 else item.path.stem + ".md")
                target, cleanup = save_markdown(md, folder / name,
                                              replace=replace and len(items) == 1, expected=expected,
                                              auto_rename=len(items) > 1)
                saved.append(target)
                notes = item.preview.extraction.warnings + cleanup
                if notes:
                    warnings.append((target, "\n".join(notes)))
            except (OSError, ValueError, ConversionError) as exc:
                failures.append((item.path, str(exc)))
                if isinstance(exc, OSError) and exc.errno in (errno.ENOSPC, errno.EROFS, getattr(errno, "EDQUOT", -1)):
                    stopped = "保存先を利用できません：" + str(exc)
                if isinstance(exc, PermissionError) and not os.access(folder, os.W_OK):
                    stopped = "保存先に書き込めません。"
        if progress:
            progress(len(saved) + len(failures), len(items), item.path.name, len(saved), len(failures))
        if stopped:
            break
    return MarkdownBatchResult(folder, len(items), tuple(saved), tuple(failures), tuple(warnings), stopped)
