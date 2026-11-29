# -*- coding: utf-8 -*-
"""Offline-safe locks and durable successful Gemini response cache. v4.4.1"""
import os, json, hashlib, tempfile, functools, re
from pathlib import Path
from datetime import datetime, timezone, timedelta
from contextlib import contextmanager

@contextmanager
def process_lock(path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a+b") as handle:
        handle.seek(0, 2)
        if handle.tell() == 0:
            handle.write(b"0")
            handle.flush()
        handle.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise RuntimeError("GTI_ALREADY_RUNNING: " + path.name) from exc
        try:
            yield
        finally:
            handle.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def single_instance(base, name):
    def decorate(function):
        @functools.wraps(function)
        def wrapped(*args, **kwargs):
            with process_lock(Path(base) / "logs" / ("gti_441_" + name + ".lock")):
                return function(*args, **kwargs)
        return wrapped
    return decorate


def atomic_json(path, payload):
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(dir=path.parent, suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


def cached_request(base, model, prompt, request, log, secret=""):
    # Limit reuse to the same KST day and exact model/prompt.
    day = datetime.now(timezone(timedelta(hours=9))).strftime("%Y-%m-%d")
    key = hashlib.sha256(("441\0" + model + "\0" + prompt).encode()).hexdigest()
    path = Path(base) / "cache" / "gti_news_ai_441" / day / (key + ".json")
    try:
        cached = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(cached, dict) and cached and "_error" not in cached:
            log("AI CACHE HIT: " + key[:12])
            return cached
    except (OSError, ValueError):
        pass
    result = request()
    if not isinstance(result, dict):
        result = {"_error": "INVALID_RESPONSE_TYPE"}
    if isinstance(result, dict) and result and "_error" not in result:
        # Cache before subsequent selection/report gates can abort the run.
        atomic_json(path, result)
    else:
        error = str(result.get("_error", "EMPTY_RESPONSE")) if isinstance(result, dict) else "INVALID_RESPONSE"
        if secret:
            error = error.replace(secret, "***REDACTED***")
        error = re.sub(r"([?&]key=)[^&\s]+", r"\1***REDACTED***", error, flags=re.I)
        log("AI REQUEST ERROR: " + key[:12] + " / " + error[:500])
    return result
