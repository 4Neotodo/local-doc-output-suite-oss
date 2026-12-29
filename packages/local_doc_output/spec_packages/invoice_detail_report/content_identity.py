"""复用订单交期包的完整容器指纹，随独立包分发，避免依赖其他已安装规格包。

来源：order_delivery_management/content_identity.py @ dd697c4；算法保持一致。
"""
from __future__ import annotations
import hashlib
import json
from zipfile import ZipFile, BadZipFile

ALGORITHM = "complete-workbook-container-content:v1"
MAX_EXPANDED_BYTES = 256 * 1024 * 1024


def _digest(parts):
    digest = hashlib.sha256()
    digest.update(ALGORITHM.encode())
    for name, content in sorted(parts):
        encoded = name.encode("utf-8")
        digest.update(len(encoded).to_bytes(8, "big"))
        digest.update(encoded)
        digest.update(len(content).to_bytes(8, "big"))
        digest.update(content)
    return digest.hexdigest()


def content_fingerprint(path):
    """只忽略封装元数据，不忽略样式、公式、图像或其他工作簿成员。"""
    try:
        with path.open("rb") as stream:
            signature = stream.read(8)
        if signature.startswith(b"PK"):
            with ZipFile(path) as archive:
                entries = [info for info in archive.infolist() if not info.is_dir()]
                if (sum(info.file_size for info in entries) > MAX_EXPANDED_BYTES
                        or len(entries) != len({info.filename for info in entries})):
                    return None
                return _digest((info.filename, archive.read(info)) for info in entries)
        if signature == bytes.fromhex("D0CF11E0A1B11AE1"):
            import olefile
            with olefile.OleFileIO(str(path)) as archive:
                paths = archive.listdir(streams=True, storages=False)
                if sum(archive.get_size(item) for item in paths) > MAX_EXPANDED_BYTES:
                    return None
                parts = [(json.dumps(item, ensure_ascii=False), archive.openstream(item).read()) for item in paths]
                # 存储目录和类型也保留，不把不同目录结构当成等价。
                parts.append(("@directories", json.dumps(archive.listdir(streams=False, storages=True),
                                                       ensure_ascii=False, sort_keys=True).encode("utf-8")))
                return _digest(parts)
    except (OSError, ValueError, BadZipFile, KeyError, RuntimeError, ImportError):
        return None
    return None
