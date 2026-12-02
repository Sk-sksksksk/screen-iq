"""Small validation helpers shared by the updater and site builder."""
import re


LANGUAGES = (
    "Hindi", "Tamil", "Telugu", "Malayalam", "Kannada", "English",
    "Bengali", "Punjabi", "Marathi", "Gujarati",
)

_LANGUAGE_ALT = "|".join(LANGUAGES)
_PAGE_METADATA = re.compile(rf"(?:{_LANGUAGE_ALT})\s*·", re.IGNORECASE)
_LANGUAGE_SHARE = re.compile(
    rf"(?:{_LANGUAGE_ALT})\s*\d+(?:\.\d+)?%", re.IGNORECASE
)
_APPENDED_RUN = re.compile(r"\bDay\s+\d+\s*₹", re.IGNORECASE)


def looks_like_polluted_title(value):
    """Recognize Sacnilk page metadata accidentally stored as a film title."""
    title = str(value or "").strip()
    return bool(
        title
        and (
            _PAGE_METADATA.search(title)
            or _LANGUAGE_SHARE.fullmatch(title)
            or _APPENDED_RUN.search(title)
        )
    )
