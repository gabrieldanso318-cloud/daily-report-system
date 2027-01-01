"""Password hashing and simple 4-role permission matrix (no external crypto deps).

Roles (from least to most privileged):
- viewer:   View dashboards, search notes, verify lineage, refresh Excel.
- uploader: Viewer + upload reports and check extraction status.
- reviewer: Uploader + approve, correct, or reject flagged items & historical diffs.
- admin:    Reviewer + manage user accounts, facilities, and validation thresholds.
"""

import base64
import hashlib
import hmac
import secrets

from app.db.models import UserRole

# Uses Python's standard-library scrypt algorithm (strong against brute-force attacks).
_SCRYPT_N = 2**14
_SCRYPT_R = 8
_SCRYPT_P = 1
_KEY_LEN = 32
_SALT_BYTES = 16


def hash_password(plain_password: str) -> str:
    """Return a salted scrypt hash string suitable for storing in `users.password_hash`."""
    if not plain_password or len(plain_password) < 8:
        raise ValueError("Password must be at least 8 characters long.")
    salt = secrets.token_bytes(_SALT_BYTES)
    derived = hashlib.scrypt(
        plain_password.encode("utf-8"),
        salt=salt,
        n=_SCRYPT_N,
        r=_SCRYPT_R,
        p=_SCRYPT_P,
        dklen=_KEY_LEN,
    )
    salt_b64 = base64.b64encode(salt).decode("ascii")
    key_b64 = base64.b64encode(derived).decode("ascii")
    return f"scrypt${_SCRYPT_N}${_SCRYPT_R}${_SCRYPT_P}${salt_b64}${key_b64}"


def verify_password(plain_password: str, stored_hash: str) -> bool:
    """Verify a plaintext password against a stored scrypt hash in constant time."""
    try:
        scheme, n_str, r_str, p_str, salt_b64, key_b64 = stored_hash.split("$", 5)
        if scheme != "scrypt":
            return False
        salt = base64.b64decode(salt_b64.encode("ascii"))
        expected = base64.b64decode(key_b64.encode("ascii"))
        candidate = hashlib.scrypt(
            plain_password.encode("utf-8"),
            salt=salt,
            n=int(n_str),
            r=int(r_str),
            p=int(p_str),
            dklen=len(expected),
        )
        return hmac.compare_digest(candidate, expected)
    except Exception:
        return False


# Explicit permission mapping so every future endpoint can check one single source.
ROLE_PERMISSIONS: dict[UserRole, frozenset[str]] = {
    UserRole.VIEWER: frozenset({"view_data", "search_notes", "view_lineage", "export_data"}),
    UserRole.UPLOADER: frozenset(
        {"view_data", "search_notes", "view_lineage", "export_data", "upload_report"}
    ),
    UserRole.REVIEWER: frozenset(
        {
            "view_data",
            "search_notes",
            "view_lineage",
            "export_data",
            "upload_report",
            "review_flagged",
            "approve_revision",
        }
    ),
    UserRole.ADMIN: frozenset(
        {
            "view_data",
            "search_notes",
            "view_lineage",
            "export_data",
            "upload_report",
            "review_flagged",
            "approve_revision",
            "manage_users",
            "manage_facilities",
            "manage_rules",
        }
    ),
}


def has_permission(role: UserRole, permission: str) -> bool:
    """Return True if `role` is allowed to perform `permission`."""
    return permission in ROLE_PERMISSIONS.get(role, frozenset())
