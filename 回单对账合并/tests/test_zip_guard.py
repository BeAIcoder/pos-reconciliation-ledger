import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "回单分类合并"))

from zip_guard import ZipIntegrityError, verified_zip


def test_verified_zip_accepts_good_archive(tmp_path):
    path = tmp_path / "good.zip"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("a.pdf", b"abc")

    with verified_zip(path) as archive:
        assert archive.read("a.pdf") == b"abc"


def test_verified_zip_rejects_crc_error(tmp_path):
    path = tmp_path / "bad.zip"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_STORED) as archive:
        archive.writestr("a.pdf", b"abc")
    data = bytearray(path.read_bytes())
    data[data.find(b"abc") + 2] = ord("x")
    path.write_bytes(data)

    with pytest.raises(ZipIntegrityError, match="a.pdf"):
        with verified_zip(path):
            pass
