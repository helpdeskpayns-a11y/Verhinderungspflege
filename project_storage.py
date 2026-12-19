import hashlib
import msvcrt
import os
import tempfile
from pathlib import Path


UNCHECKED = object()


class ProjectChangedError(OSError):
    pass


def project_revision(path):
    try:
        return hashlib.sha256(Path(path).read_bytes()).digest()
    except FileNotFoundError:
        return None


def replace_project(path, payload, expected_revision=UNCHECKED):
    target = Path(path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.with_suffix(".vhp.lock").open("a+b") as lock:
        lock.seek(0)
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        try:
            if expected_revision is not UNCHECKED and project_revision(target) != expected_revision:
                raise ProjectChangedError("Die Projektdatei wurde außerhalb dieses Fensters geändert.")
            temp_target = None
            try:
                with tempfile.NamedTemporaryFile(dir=target.parent, prefix=f".{target.name}.", suffix=".tmp", delete=False) as handle:
                    temp_target = Path(handle.name)
                    handle.write(payload)
                    handle.flush()
                    os.fsync(handle.fileno())
                os.replace(temp_target, target)
            finally:
                if temp_target:
                    temp_target.unlink(missing_ok=True)
        finally:
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_UNLCK, 1)
    return hashlib.sha256(payload).digest()
