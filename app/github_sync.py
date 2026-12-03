import base64
import datetime
import json
import os
import threading
import urllib.error
import urllib.request
from typing import Any, Dict, Optional, Tuple

DEFAULT_REPO = "ashoknshd-crypto/ma-kaushlya-vihar-colony"
DEFAULT_BASE_BRANCH = "main"
DEFAULT_SYNC_BRANCH = "colony-data"
SETTINGS_FILENAME = "colony_settings.json"

_GH_LOCK = threading.Lock()
_GH_COND = threading.Condition(_GH_LOCK)
_GH_PENDING: Optional[Tuple[str, str]] = None  # (db_path, data_dir)
_GH_WORKER_STARTED = False
_GH_STATUS: Dict[str, Any] = {
    "enabled": False,
    "ok": True,
    "branch": DEFAULT_SYNC_BRANCH,
    "last_synced": "",
    "error": "",
}


def get_config() -> Dict[str, str]:
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    repo = os.environ.get("GITHUB_REPO", DEFAULT_REPO).strip()
    branch = os.environ.get("GITHUB_SYNC_BRANCH", DEFAULT_SYNC_BRANCH).strip() or DEFAULT_SYNC_BRANCH
    base_branch = os.environ.get("GITHUB_BASE_BRANCH", DEFAULT_BASE_BRANCH).strip() or DEFAULT_BASE_BRANCH
    return {
        "token": token,
        "repo": repo,
        "branch": branch,
        "base_branch": base_branch,
    }


def is_enabled() -> bool:
    cfg = get_config()
    return bool(cfg["token"] and cfg["repo"])


def get_status() -> Dict[str, Any]:
    with _GH_LOCK:
        st = dict(_GH_STATUS)
    cfg = get_config()
    st["enabled"] = bool(cfg["token"] and cfg["repo"])
    st["repo"] = cfg["repo"]
    st["branch"] = cfg["branch"]
    return st


def _gh_request(
    method: str,
    url: str,
    token: str,
    payload: Optional[Dict[str, Any]] = None,
    timeout: int = 20,
) -> Dict[str, Any]:
    body = json.dumps(payload).encode("utf-8") if payload is not None else None
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "ColonySheet-Sync/1.0",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    if body is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8")
        return json.loads(raw) if raw else {}


def _ensure_sync_branch(cfg: Dict[str, str]) -> None:
    repo = cfg["repo"]
    branch = cfg["branch"]
    base_branch = cfg["base_branch"]
    token = cfg["token"]

    ref_url = f"https://api.github.com/repos/{repo}/git/ref/heads/{branch}"
    try:
        _gh_request("GET", ref_url, token)
        return
    except urllib.error.HTTPError as exc:
        if exc.code != 404:
            raise

    base_url = f"https://api.github.com/repos/{repo}/git/ref/heads/{base_branch}"
    base_ref = _gh_request("GET", base_url, token)
    base_sha = base_ref["object"]["sha"]

    create_url = f"https://api.github.com/repos/{repo}/git/refs"
    try:
        _gh_request(
            "POST",
            create_url,
            token,
            {"ref": f"refs/heads/{branch}", "sha": base_sha},
        )
    except urllib.error.HTTPError as exc:
        if exc.code != 422:  # 422 if created concurrently
            raise


def _get_remote_file(cfg: Dict[str, str], remote_path: str) -> Tuple[Optional[bytes], Optional[str]]:
    """Fetch file bytes and sha from GitHub Contents API, returning (None, None) on 404."""
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{remote_path}?ref={cfg['branch']}"
    try:
        data = _gh_request("GET", url, cfg["token"])
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return None, None
        raise

    sha = data.get("sha")
    content_b64 = (data.get("content") or "").replace("\n", "")
    if content_b64:
        return base64.b64decode(content_b64), sha

    # Fallback via Git Blob API if file > 1MB
    if sha:
        blob_url = f"https://api.github.com/repos/{cfg['repo']}/git/blobs/{sha}"
        blob = _gh_request("GET", blob_url, cfg["token"])
        b_content = (blob.get("content") or "").replace("\n", "")
        if b_content:
            return base64.b64decode(b_content), sha
    return None, sha


def _put_remote_file(
    cfg: Dict[str, str], remote_path: str, file_bytes: bytes, message: str
) -> None:
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{remote_path}"
    b64 = base64.b64encode(file_bytes).decode("ascii")

    for attempt in range(2):
        _, sha = _get_remote_file(cfg, remote_path)
        payload: Dict[str, Any] = {
            "message": message,
            "content": b64,
            "branch": cfg["branch"],
        }
        if sha:
            payload["sha"] = sha
        try:
            _gh_request("PUT", url, cfg["token"], payload)
            return
        except urllib.error.HTTPError as exc:
            if exc.code == 409 and attempt == 0:
                continue
            raise


def pull_backup_on_startup(data_dir: str, master_filename: str) -> Dict[str, Any]:
    """Pull latest Colony_Master_Database.xlsx and colony_settings.json from GitHub sync branch."""
    if not is_enabled():
        return {"enabled": False}

    cfg = get_config()
    try:
        _ensure_sync_branch(cfg)
        pulled_files = []

        excel_bytes, _ = _get_remote_file(cfg, master_filename)
        if excel_bytes:
            target = os.path.join(data_dir, master_filename)
            tmp = f"{target}.pull.tmp"
            with open(tmp, "wb") as f:
                f.write(excel_bytes)
            os.replace(tmp, target)
            pulled_files.append(master_filename)

        settings_bytes, _ = _get_remote_file(cfg, SETTINGS_FILENAME)
        if settings_bytes:
            s_target = os.path.join(data_dir, SETTINGS_FILENAME)
            tmp_s = f"{s_target}.pull.tmp"
            with open(tmp_s, "wb") as f:
                f.write(settings_bytes)
            os.replace(tmp_s, s_target)
            pulled_files.append(SETTINGS_FILENAME)

        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with _GH_LOCK:
            _GH_STATUS.update(
                {"enabled": True, "ok": True, "last_synced": now, "error": ""}
            )
        return {"enabled": True, "ok": True, "pulled": pulled_files}
    except Exception as exc:
        with _GH_LOCK:
            _GH_STATUS.update({"enabled": True, "ok": False, "error": str(exc)})
        return {"enabled": True, "ok": False, "error": str(exc)}


def push_backup_now(
    data_dir: str, master_filename: str, settings_snapshot: Optional[Dict[str, str]] = None
) -> Dict[str, Any]:
    """Push Colony_Master_Database.xlsx and settings snapshot to GitHub sync branch."""
    if not is_enabled():
        return {"enabled": False}

    cfg = get_config()
    try:
        _ensure_sync_branch(cfg)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        commit_msg = f"[skip ci] [skip render] Auto-sync colony data ({ts})"

        master_path = os.path.join(data_dir, master_filename)
        if os.path.isfile(master_path):
            with open(master_path, "rb") as f:
                _put_remote_file(cfg, master_filename, f.read(), commit_msg)

        if settings_snapshot is not None:
            safe_settings = {
                k: v
                for k, v in settings_snapshot.items()
                if k != "last_excel_sync_mtime"
            }
            s_bytes = json.dumps(safe_settings, ensure_ascii=False, indent=2).encode("utf-8")
            s_path = os.path.join(data_dir, SETTINGS_FILENAME)
            with open(s_path, "wb") as f:
                f.write(s_bytes)
            _put_remote_file(cfg, SETTINGS_FILENAME, s_bytes, commit_msg)

        with _GH_LOCK:
            _GH_STATUS.update(
                {"enabled": True, "ok": True, "last_synced": ts, "error": ""}
            )
        return get_status()
    except Exception as exc:
        with _GH_LOCK:
            _GH_STATUS.update({"enabled": True, "ok": False, "error": str(exc)})
        return get_status()


def _gh_worker_loop(get_settings_fn, master_filename: str) -> None:
    global _GH_PENDING
    while True:
        with _GH_LOCK:
            while _GH_PENDING is None:
                _GH_COND.wait()
            db_path, data_dir = _GH_PENDING
            _GH_PENDING = None
        try:
            snapshot = get_settings_fn(db_path, include_pin=True)
        except Exception:
            snapshot = None
        push_backup_now(data_dir, master_filename, snapshot)


def schedule_github_push(
    db_path: str, data_dir: str, get_settings_fn, master_filename: str
) -> None:
    global _GH_WORKER_STARTED, _GH_PENDING
    if not is_enabled():
        return
    with _GH_LOCK:
        if not _GH_WORKER_STARTED:
            t = threading.Thread(
                target=_gh_worker_loop,
                args=(get_settings_fn, master_filename),
                daemon=True,
            )
            t.start()
            _GH_WORKER_STARTED = True
        _GH_PENDING = (db_path, data_dir)
        _GH_COND.notify_all()
