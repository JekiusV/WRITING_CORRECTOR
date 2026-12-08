"""Pure validation, separate from Windows COM for portable tests."""
import hashlib


def digest(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8", errors="surrogatepass")).hexdigest()


def validate_edit(text: str, old: str, new: str) -> None:
    if not old or len(old) > 200 or len(new) > 200:
        raise ValueError("Use a nonempty old_text and replacements of at most 200 characters.")
    if old == new:
        raise ValueError("Replacement is identical to original.")
    if any(c in old + new for c in "\r\n\x07\x0b\x0c\x13\x14\x15"):
        raise ValueError("Structural characters, paragraph breaks and fields cannot be edited.")
    if text.count(old) != 1:
        raise ValueError("old_text must occur exactly once in the block. Include more context.")
