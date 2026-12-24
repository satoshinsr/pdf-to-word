from pathlib import Path

import pytest

from pdf_to_word.fsutil import (
    OutputExistsError,
    atomic_output,
    default_output_path,
    resolve_output_path,
    sha256_file,
)


def test_default_output_same_dir_and_stem(tmp_path):
    assert default_output_path(tmp_path / "foo.pdf") == tmp_path / "foo.docx"
    assert resolve_output_path(tmp_path / "a.b.PDF") == tmp_path / "a.b.docx"


def test_output_directory_and_suffix(tmp_path):
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    assert resolve_output_path(tmp_path / "foo.pdf", out_dir) == out_dir / "foo.docx"
    assert resolve_output_path(tmp_path / "foo.pdf", tmp_path / "bar") == tmp_path / "bar.docx"
    assert resolve_output_path(tmp_path / "foo.pdf", tmp_path / "x.docx") == tmp_path / "x.docx"


def test_atomic_write_publishes_and_cleans_temp(tmp_path):
    dest = tmp_path / "sub" / "out.docx"
    with atomic_output(dest) as tmp:
        assert tmp.parent == dest.parent and tmp != dest
        tmp.write_bytes(b"data")
        assert not dest.exists()
    assert dest.read_bytes() == b"data"
    assert [p.name for p in dest.parent.iterdir()] == ["out.docx"]


def test_atomic_write_refuses_existing(tmp_path):
    dest = tmp_path / "out.docx"
    dest.write_bytes(b"original")
    with pytest.raises(OutputExistsError):
        with atomic_output(dest) as tmp:
            tmp.write_bytes(b"new")
    assert dest.read_bytes() == b"original"


def test_atomic_write_no_clobber_if_dest_appears_mid_write(tmp_path):
    dest = tmp_path / "out.docx"
    with pytest.raises(OutputExistsError):
        with atomic_output(dest) as tmp:
            tmp.write_bytes(b"new")
            dest.write_bytes(b"someone else")
    assert dest.read_bytes() == b"someone else"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["out.docx"]


def test_atomic_write_overwrite(tmp_path):
    dest = tmp_path / "out.docx"
    dest.write_bytes(b"original")
    with atomic_output(dest, overwrite=True) as tmp:
        tmp.write_bytes(b"new")
    assert dest.read_bytes() == b"new"


def test_atomic_write_failure_leaves_nothing(tmp_path):
    dest = tmp_path / "out.docx"
    with pytest.raises(RuntimeError):
        with atomic_output(dest) as tmp:
            tmp.write_bytes(b"half")
            raise RuntimeError("boom")
    assert list(tmp_path.iterdir()) == []


def test_empty_output_is_an_error(tmp_path):
    dest = tmp_path / "out.docx"
    with pytest.raises(OSError):
        with atomic_output(dest):
            pass
    assert not dest.exists()


def test_sha256(tmp_path):
    f = tmp_path / "f"
    f.write_bytes(b"abc")
    assert sha256_file(f) == "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"


@pytest.mark.parametrize("err", [OSError(18, "Invalid cross-device link"), NotImplementedError()])
def test_publish_falls_back_when_hard_links_unsupported(tmp_path, monkeypatch, err):
    def no_link(*a, **k):
        raise err

    monkeypatch.setattr("pdf_to_word.fsutil.os.link", no_link)
    dest = tmp_path / "out.docx"
    with atomic_output(dest) as tmp:
        tmp.write_bytes(b"data")
    assert dest.read_bytes() == b"data"
    racer = tmp_path / "race.docx"
    with pytest.raises(OutputExistsError):  # still no-clobber on the fallback path
        with atomic_output(racer) as tmp:
            tmp.write_bytes(b"new")
            racer.write_bytes(b"appeared mid-write")
    assert racer.read_bytes() == b"appeared mid-write"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["out.docx", "race.docx"]
