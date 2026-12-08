"""Safe UTF-8 Markdown publication."""
from __future__ import annotations
import os
import tempfile
from pathlib import Path
from .pdf_output import fingerprint, unique_path


def validate_name(name):
    name = name.strip()
    if (not name or any(ord(c) < 32 or c in '<>:"/\\|?*' for c in name)
            or Path(name).suffix.lower() != ".md" or not Path(name).stem.strip()
            or name.split(".")[0].rstrip().upper() in
            {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}):
        raise ValueError("有効な .md ファイル名を指定してください。")
    return name


def save_markdown(markdown, target, *, replace=False, expected=None, auto_rename=False):
    target = Path(target)
    validate_name(target.name)
    if not target.parent.is_dir():
        raise ValueError("保存先フォルダーが存在しません。")
    temp = None
    warnings = []
    try:
        fd, name = tempfile.mkstemp(prefix=".mtw-md-", suffix=".tmp", dir=target.parent)
        temp = Path(name)
        with os.fdopen(fd, "wb") as stream:
            stream.write(markdown.encode("utf-8"))
            stream.flush()
            os.fsync(stream.fileno())
        if temp.read_bytes().decode("utf-8") != markdown:
            raise ValueError("Markdownの書き込み検証に失敗しました。")
        if replace:
            if expected is None or fingerprint(target) != expected:
                raise ValueError("既存ファイルが確認後に変更されました。置換を中止しました。")
            os.replace(temp, target)
        else:
            for _ in range(10000):
                candidate = unique_path(target) if auto_rename else target
                try:
                    if os.name == "nt":
                        os.rename(temp, candidate)
                    else:
                        os.link(temp, candidate)
                    target = candidate
                    break
                except FileExistsError:
                    if not auto_rename:
                        raise
            else:
                raise ValueError("保存可能なファイル名が見つかりません。")
    finally:
        if temp is not None:
            try:
                temp.unlink(missing_ok=True)
            except OSError as exc:
                warnings.append(f"一時ファイルを削除できませんでした：{exc}")
    return target, tuple(warnings)
