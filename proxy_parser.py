"""Parse a pasted proxy list into validated, unique proxy URLs."""
import re
from urllib.parse import urlsplit

_SCHEME = re.compile(r"(?i)(?=https?://|socks[45]://)")
_ALLOWED = {"http", "https", "socks4", "socks5"}


def parse_proxy_list(raw: str) -> list[str]:
    """Accept one-line or multi-line proxy lists, including literal \\n separators."""
    if not isinstance(raw, str):
        raise TypeError("Proxy list must be text.")

    # Some CI secrets are pasted with the two literal characters '\\' and 'n'.
    text = raw.replace("\\r\\n", "\n").replace("\\n", "\n").replace("\\r", "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")

    entries = []
    for piece in _SCHEME.split(text):
        item = piece.strip().strip("\"' ,;\t")
        if not item:
            continue

        # Remove whitespace around an entry, but do not silently alter its URL.
        item = item.rstrip(",;")
        try:
            parsed = urlsplit(item)
            scheme = parsed.scheme.lower()
            if scheme not in _ALLOWED:
                raise ValueError("unsupported scheme")
            if not parsed.hostname:
                raise ValueError("missing host")
            port = parsed.port
            if port is None or not 1 <= port <= 65535:
                raise ValueError("invalid port")
            if parsed.path not in ("", "/") or parsed.query or parsed.fragment:
                raise ValueError("unexpected path, query, or fragment")
        except ValueError as exc:
            raise ValueError(
                "Invalid proxy entry. Each proxy must be a complete URL "
                "such as https://host:port or https://user:pass@host:port."
            ) from exc

        # Keep first occurrence and preserve original order.
        if item not in entries:
            entries.append(item)

    return entries
