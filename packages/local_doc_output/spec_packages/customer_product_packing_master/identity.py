"""在内容转换之前核对原件字节，避免相同来源重复识别。"""
import hashlib
from zipfile import BadZipFile, ZipFile

ALGORITHM = "all-zip-members:v1"


def fingerprint(path):
    try:
        with ZipFile(path) as archive:
            entries = [item for item in archive.infolist() if not item.is_dir()]
            if len(entries) != len({item.filename for item in entries}) or sum(item.file_size for item in entries) > 256 * 1024 * 1024:
                return None
            digest = hashlib.sha256(ALGORITHM.encode())
            for item in sorted(entries, key=lambda value: value.filename):
                name, content = item.filename.encode(), archive.read(item)
                digest.update(len(name).to_bytes(8, "big") + name)
                digest.update(len(content).to_bytes(8, "big") + content)
            return digest.hexdigest()
    except (BadZipFile, OSError, ValueError, RuntimeError):
        return None
