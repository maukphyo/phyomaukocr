import json
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path

AUTOSAVE_DIR = (
    Path(os.environ.get("XDG_STATE_HOME", Path.home() / ".local/state"))
    / "phyomaukocr/autosave"
)

def _safe_name(name: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in ("-", "_", ".") else "_" for ch in (name or "session"))
    return cleaned.strip("._") or "session"

def autosave(name: str, data: dict) -> Path:
    AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
    target = AUTOSAVE_DIR / f"{_safe_name(name)}.json"
    payload = dict(data or {})
    payload.setdefault("saved_at", datetime.now(timezone.utc).isoformat())

    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=str(AUTOSAVE_DIR))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, target)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise
    return target
