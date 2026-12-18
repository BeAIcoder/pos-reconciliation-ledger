"""ZIP 输入完整性预检。"""
from __future__ import annotations

import zipfile
from pathlib import Path


class ZipIntegrityError(RuntimeError):
    """ZIP 成员 CRC 校验失败。"""


def verified_zip(path: Path | str) -> zipfile.ZipFile:
    archive = zipfile.ZipFile(path)
    bad = archive.testzip()
    if bad is not None:
        name = Path(path).name
        archive.close()
        raise ZipIntegrityError(
            f"{name}: ZIP 成员 {bad} 校验失败，已中止以防空/坏包覆盖产物"
        )
    return archive
