"""Immutable File Vault: keeps untouched copies of every uploaded report forever.

How it guarantees multi-year verifiability:
1. Every file is fingerprinted with SHA-256 (a unique mathematical signature).
2. Copies are stored under `YYYY/MM/<sha256>.<ext>` and marked read-only so
   they cannot be accidentally overwritten or renamed.
3. Uploading the exact same file twice detects the duplicate via its fingerprint.
4. `verify_integrity()` re-computes the SHA-256 fingerprint years later to prove
   the stored report has not been altered or corrupted.
"""

import hashlib
import os
import shutil
import stat
from dataclasses import dataclass
from datetime import date
from pathlib import Path


@dataclass(frozen=True)
class StoredFileInfo:
    """Metadata returned after archiving a file in the vault."""

    sha256_hash: str
    relative_path: str
    absolute_path: Path
    size_bytes: int
    already_existed: bool


def compute_sha256(file_path: Path, chunk_size: int = 1024 * 1024) -> str:
    """Compute SHA-256 fingerprint of a file without loading it all into RAM."""
    digest = hashlib.sha256()
    with file_path.open("rb") as handle:
        while chunk := handle.read(chunk_size):
            digest.update(chunk)
    return digest.hexdigest()


class ImmutableFileVault:
    """Manages read-only, content-addressed archival of daily operational reports."""

    def __init__(self, vault_root: Path) -> None:
        self.vault_root = vault_root.resolve()
        self.vault_root.mkdir(parents=True, exist_ok=True)

    def store_file(self, source_path: Path, report_date: date) -> StoredFileInfo:
        """Archive a copy of `source_path` untouched inside the vault."""
        src = source_path.resolve()
        if not src.is_file():
            raise FileNotFoundError(f"Source report file not found: {src}")

        file_hash = compute_sha256(src)
        suffix = src.suffix.lower() or ".bin"
        rel_path = Path(f"{report_date.year:04d}") / f"{report_date.month:02d}" / f"{file_hash}{suffix}"
        dest = self.vault_root / rel_path
        dest.parent.mkdir(parents=True, exist_ok=True)

        if dest.exists():
            # Same exact bytes already archived — never overwrite.
            size_bytes = dest.stat().st_size
            return StoredFileInfo(
                sha256_hash=file_hash,
                relative_path=rel_path.as_posix(),
                absolute_path=dest,
                size_bytes=size_bytes,
                already_existed=True,
            )

        # Copy atomically via a temporary file in the same folder, then lock read-only.
        tmp_path = dest.with_suffix(dest.suffix + ".tmp")
        try:
            shutil.copy2(src, tmp_path)
            os.chmod(tmp_path, stat.S_IRUSR | stat.S_IRGRP | stat.S_IROTH)  # 0o444 read-only
            os.replace(tmp_path, dest)
        except Exception:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
            raise

        return StoredFileInfo(
            sha256_hash=file_hash,
            relative_path=rel_path.as_posix(),
            absolute_path=dest,
            size_bytes=dest.stat().st_size,
            already_existed=False,
        )

    def resolve_path(self, relative_path: str) -> Path:
        """Safely resolve a vault-relative path and block path traversal attempts."""
        candidate = (self.vault_root / relative_path).resolve()
        try:
            candidate.relative_to(self.vault_root)
        except ValueError as exc:
            raise ValueError(f"Invalid vault path outside vault root: {relative_path}") from exc
        return candidate

    def verify_integrity(self, relative_path: str, expected_sha256: str) -> bool:
        """Re-hash an archived file to confirm it still matches its original fingerprint."""
        target = self.resolve_path(relative_path)
        if not target.is_file():
            return False
        return compute_sha256(target) == expected_sha256
