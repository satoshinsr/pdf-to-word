"""Filesystem helpers: output path resolution, atomic writes, hashing."""

from __future__ import annotations

import contextlib
import hashlib
import json
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterator, Optional, Union

PathLike = Union[str, "os.PathLike[str]"]


class OutputExistsError(FileExistsError):
    """Raised when the target .docx exists and overwriting was not allowed."""


def default_output_path(pdf_path: PathLike) -> Path:
    """foo/bar.pdf -> foo/bar.docx"""
    return Path(pdf_path).with_suffix(".docx")


def resolve_output_path(pdf_path: PathLike, output: Optional[PathLike] = None) -> Path:
    """Work out where the .docx goes.

    * No output given -> same directory and stem as the PDF.
    * Output is an existing directory (or ends with a path separator) -> <dir>/<stem>.docx.
    * Otherwise the output is used as the file path; a missing .docx suffix is added.
    """
    src = Path(pdf_path)
    if output is None or str(output) == "":
        return default_output_path(src)
    out_str = str(output)
    out = Path(out_str).expanduser()
    if out.is_dir() or out_str.endswith(("/", os.sep)):
        return out / (src.stem + ".docx")
    if out.suffix.lower() != ".docx":
        out = out.with_name(out.name + ".docx")
    return out


def same_file(a: Path, b: Path) -> bool:
    try:
        return a.resolve() == b.resolve() or (a.exists() and b.exists() and os.path.samefile(a, b))
    except OSError:
        return False


@contextlib.contextmanager
def atomic_output(dest: PathLike, overwrite: bool = False) -> Iterator[Path]:
    """Yield a temporary path next to ``dest``; publish it atomically on success.

    The temp file lives in the destination directory so the final rename never
    crosses filesystems. On any exception the temp file is removed and ``dest``
    is left untouched. Without ``overwrite`` an existing ``dest`` is never
    replaced, including when it appears while the conversion is running.
    """
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and not overwrite:
        raise OutputExistsError(f"Output already exists: {dest} (use --overwrite to replace it)")

    fd, tmp_name = tempfile.mkstemp(prefix=f".{dest.stem}.", suffix=".partial.docx", dir=str(dest.parent))
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        yield tmp
        if not tmp.exists() or tmp.stat().st_size == 0:
            raise OSError(f"Converter produced no output for {dest}")
        _fsync_file(tmp)
        _publish(tmp, dest, overwrite)
    finally:
        with contextlib.suppress(FileNotFoundError):
            tmp.unlink()


def _fsync_file(path: Path) -> None:
    with contextlib.suppress(OSError):
        with open(path, "rb+") as fh:
            os.fsync(fh.fileno())


def _publish(tmp: Path, dest: Path, overwrite: bool) -> None:
    if overwrite:
        os.replace(tmp, dest)
        return
    # No-clobber publish: a hard link fails atomically if dest already exists.
    try:
        os.link(tmp, dest)
    except FileExistsError as exc:
        raise OutputExistsError(f"Output already exists: {dest} (use --overwrite to replace it)") from exc
    except (OSError, NotImplementedError):
        # Filesystems without hard links (FAT/exFAT, some network shares):
        # fall back to check-then-rename, which is still atomic for the write itself.
        if dest.exists():
            raise OutputExistsError(f"Output already exists: {dest} (use --overwrite to replace it)")
        os.replace(tmp, dest)
    # tmp (if still present) is removed by the caller's finally block.


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def append_jsonl(path: PathLike, entry: dict) -> None:
    """Append one timestamped JSON object to ``path`` and flush it to disk."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "a", encoding="utf-8") as fh:
        fh.write(json.dumps({"ts": utc_now(), **entry}, ensure_ascii=False) + "\n")
        fh.flush()
        with contextlib.suppress(OSError):
            os.fsync(fh.fileno())


def sha256_file(path: PathLike, chunk_size: int = 1 << 20) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(chunk_size), b""):
            h.update(chunk)
    return h.hexdigest()
