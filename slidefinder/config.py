"""Configuration and paths for SlideFinder."""
import json
import os
import sys

APP_NAME = "SlideFinder"
IS_WINDOWS = sys.platform == "win32"

DATA_DIR = os.environ.get("SLIDEFINDER_DATA") or os.path.join(
    os.environ.get("LOCALAPPDATA") or os.path.expanduser("~/.local/share"), APP_NAME
)
CONFIG_PATH = os.path.join(DATA_DIR, "config.json")
DB_PATH = os.path.join(DATA_DIR, "index.sqlite")
IMG_DIR = os.path.join(DATA_DIR, "img")
THUMB_DIR = os.path.join(DATA_DIR, "thumb")
LOG_DIR = os.path.join(DATA_DIR, "logs")
STATUS_PATH = os.path.join(DATA_DIR, "status.json")
LOCK_PATH = os.path.join(DATA_DIR, "indexer.lock")

DEFAULTS = {
    # Folders to index (recursively). Filled in on first run if empty.
    "folders": [],
    # Any file/folder path containing one of these substrings is skipped entirely.
    "exclude": [],
    "captions": {
        "enabled": True,
        "model": "claude-sonnet-5-5",
        "use_batch": True,          # Batch API: half price, results within hours
        # Path substrings never sent to the API (e.g. partner-confidential folders).
        "exclude": [],
        # Optional: what your slides are about, to help Claude describe them
        # (e.g. "drug discovery and structural biology", "marketing and sales").
        "context": "",
    },
    "render_width": 1280,
    "thumb_width": 400,
    "port": 8765,
}


def default_folders():
    """Desktop, Documents and OneDrive folders that exist on this PC."""
    home = os.path.expanduser("~")
    cands = []
    for env in ("OneDriveCommercial", "OneDriveConsumer", "OneDrive"):
        od = os.environ.get(env)
        if od:
            cands.append(od)
    try:
        for name in sorted(os.listdir(home)):
            if name == "OneDrive" or name.startswith("OneDrive - "):
                cands.append(os.path.join(home, name))
    except OSError:
        pass
    cands += [os.path.join(home, "Desktop"), os.path.join(home, "Documents")]
    out = []
    for c in cands:
        if not os.path.isdir(c):
            continue
        c = os.path.abspath(c)
        k = os.path.normcase(c)
        # skip duplicates and folders already inside another chosen folder
        if any(k == os.path.normcase(o) or k.startswith(os.path.normcase(o) + os.sep) for o in out):
            continue
        out = [o for o in out if not os.path.normcase(o).startswith(k + os.sep)]
        out.append(c)
    return out


def _merge(base, over):
    out = dict(base)
    for k, v in (over or {}).items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            out[k] = _merge(base[k], v)
        else:
            out[k] = v
    return out


def load():
    os.makedirs(DATA_DIR, exist_ok=True)
    cfg = {}
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
    cfg = _merge(DEFAULTS, cfg)
    if not cfg["folders"]:
        cfg["folders"] = default_folders()
        save(cfg)
    return cfg


def save(cfg):
    os.makedirs(DATA_DIR, exist_ok=True)
    tmp = CONFIG_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)
    os.replace(tmp, CONFIG_PATH)


def get_api_key():
    key = os.environ.get("ANTHROPIC_API_KEY")
    if key:
        return key
    try:
        import keyring
        return keyring.get_password(APP_NAME, "anthropic")
    except Exception:
        return None


def set_api_key(key):
    import keyring
    keyring.set_password(APP_NAME, "anthropic", key)


def check_api_key(key):
    """Returns (ok, message). Free call: lists models, no tokens used."""
    try:
        import anthropic
        anthropic.Anthropic(api_key=key).models.list(limit=1)
        return True, "Key accepted by Anthropic."
    except Exception as e:
        name = type(e).__name__
        if "Authentication" in name or "401" in str(e):
            return False, "Anthropic rejected this key (invalid or revoked)."
        if "PermissionDenied" in name or "403" in str(e):
            return False, "Key is valid but not permitted; check the console account."
        return False, f"Could not check the key ({name}: {str(e)[:150]})."


if __name__ == "__main__":
    # python -m slidefinder.config            -> print config
    # python -m slidefinder.config --set-key  -> store API key (from SLIDEFINDER_NEWKEY or a prompt), verified first
    if "--folders" in sys.argv:
        # python -m slidefinder.config --folders "C:\\a;D:\\b"   (empty string = defaults)
        val = sys.argv[sys.argv.index("--folders") + 1] if len(sys.argv) > sys.argv.index("--folders") + 1 else ""
        cfg = load()
        chosen = [f.strip().strip('"') for f in val.split(";") if f.strip()]
        cfg["folders"] = chosen or default_folders()
        save(cfg)
        print("Folders to index:")
        for f in cfg["folders"]:
            print("  " + f)
        sys.exit(0)
    if "--context" in sys.argv:
        i = sys.argv.index("--context")
        cfg = load()
        cfg["captions"]["context"] = (sys.argv[i + 1] if len(sys.argv) > i + 1 else "").strip()
        save(cfg)
        sys.exit(0)
    if "--default-folders" in sys.argv:
        print("\n".join(default_folders()))
        sys.exit(0)
    if "--set-key" in sys.argv:
        import re
        k = os.environ.pop("SLIDEFINDER_NEWKEY", None)
        if k is None:
            k = input("Paste your Anthropic API key and press Enter (leave blank to skip captions): ")
        k = re.sub(r"\s+", "", k or "")
        m = re.search(r"sk-ant-[A-Za-z0-9_\-]+", k)
        if k and not m:
            print("That doesn't look like an Anthropic API key (they start with sk-ant-).")
            sys.exit(2)
        cfg = load()
        if not k:
            cfg["captions"]["enabled"] = False
            save(cfg)
            print("No key given: Claude descriptions turned off.")
            sys.exit(0)
        k = m.group(0)
        print(f"Key received: {k[:10]}...{k[-4:]}  ({len(k)} characters)")
        ok, msg = check_api_key(k)
        print(msg)
        if not ok:
            sys.exit(1)
        set_api_key(k)
        cfg["captions"]["enabled"] = True
        save(cfg)
        print("Saved to Windows Credential Manager.")
    else:
        print(json.dumps(load(), indent=2))
        print("Data folder:", DATA_DIR)
