"""Starts finsheet. The scripts beside this file find Python and run this; it needs only what comes with Python 3.9 or newer.

finsheet uses two libraries. They go in a private folder the first time, never in the computer's own Python. The versions and
the checksum of every download are fixed in requirements.txt.
"""
import hashlib
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LOCK = ROOT / "requirements.txt"
WINDOWS = os.name == "nt"


def home():
    """In a clone, .venv inside it. For the Claude Code plugin, whose folder is replaced on every update, the user's cache."""
    if os.environ.get("FINSHEET_HOME"):
        return Path(os.environ["FINSHEET_HOME"]).expanduser().resolve()
    if os.environ.get("FINSHEET_COMMAND") == "./finsheet" and os.access(ROOT, os.W_OK):
        return ROOT / ".venv"
    # Not AppData on Windows: Python from the Microsoft Store is shown a private copy of that folder.
    return Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache") / "finsheet"


def python_in(env):
    """Its Python, or None if it is missing or the Python it was made from has gone."""
    python = env / ("Scripts/python.exe" if WINDOWS else "bin/python")
    try:
        lines = (env / "pyvenv.cfg").read_text("utf-8").splitlines()
        base = next(x.partition("=")[2].strip() for x in lines if x.partition("=")[0].strip() == "home")
        return python if python.exists() and Path(base).is_dir() else None
    except (OSError, ValueError, StopIteration):
        return None


def ready(env):
    try:
        return python_in(env) and (env / ".ready").read_text("utf-8") == hashlib.sha256(LOCK.read_bytes()).hexdigest()
    except OSError:
        return False


def lock(file):
    """Two commands may start at the same moment: one sets up while the other waits. The lock ends with the process that holds it."""
    if WINDOWS:
        import msvcrt
        while True:
            try:
                return msvcrt.locking(file.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                time.sleep(0.5)
    import fcntl
    fcntl.flock(file, fcntl.LOCK_EX)


def set_up(env):
    env.parent.mkdir(parents=True, exist_ok=True)
    with open(env.with_name(env.name + ".lock"), "w") as file:
        lock(file)
        if ready(env):
            return
        print("Setting up, this happens once...", file=sys.stderr, flush=True)
        if not python_in(env):
            if (env / "pyvenv.cfg").exists():
                shutil.rmtree(env)
            made = subprocess.run([sys.executable, "-m", "venv", str(env)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            if made.returncode or not python_in(env):
                sys.exit(made.stdout.decode("utf-8", "replace") +
                         "Setup failed. On Ubuntu or Debian, run: sudo apt install python3-venv\nThen try again.")
        if subprocess.run([str(python_in(env)), "-m", "pip", "install", "-q", "--disable-pip-version-check", "--only-binary", ":all:",
                           "-r", str(LOCK)], stdout=sys.stderr).returncode:
            sys.exit("Setup failed. The first run needs the internet, to fetch two libraries from pypi.org.\n"
                     "If your company has its own package server, pip's usual settings are used.")
        (env / ".ready").write_text(hashlib.sha256(LOCK.read_bytes()).hexdigest(), "utf-8")


def main(args):
    if args[1:2] == ["example"] and args[0] in {"start", "explore"} and not Path("example").exists():
        args = [args[0], str(ROOT / "demo" / "company"), *args[2:]]
    env = home()
    if not ready(env):
        set_up(env)
    # The current folder holds someone's files. Python must never load code from it, so it is left off sys.path.
    os.environ.pop("PYTHONHOME", None)
    os.environ.update(PYTHONPATH=str(ROOT / "src"), PYTHONUTF8="1", PYTHONSAFEPATH="1")
    os.environ.setdefault("FINSHEET_COMMAND", "finsheet")
    run = "import sys; sys.path[:] = [p for p in sys.path if p]; from finsheet.cli import main; sys.exit(main())"
    command = [str(python_in(env)), "-c", run, *args]
    if WINDOWS:
        try:
            return subprocess.call(command)
        except KeyboardInterrupt:
            return 130
    os.execv(command[0], command)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
