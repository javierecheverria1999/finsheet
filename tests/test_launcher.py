"""The launchers, run the way Claude Code runs them: a line of text handed to Bash, PowerShell or the Command Prompt.

Needs the internet once, to fill a private folder. Runs on GitHub, or here with FINSHEET_TEST_LAUNCHERS=1.
"""
import base64
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).parent.parent
WINDOWS = os.name == "nt"
FOLDER = "Ünï cödé & Söhne"
online = pytest.mark.skipif(not (os.getenv("CI") or os.getenv("FINSHEET_TEST_LAUNCHERS")), reason="set FINSHEET_TEST_LAUNCHERS=1 to run")


def find(name):
    if name == "bash" and WINDOWS:  # the bash.exe that Windows finds first belongs to WSL
        return next((str(p) for p in [Path(os.environ["ProgramFiles"], "Git/bin/bash.exe")] if p.exists()), None)
    return shutil.which(name)


SHELLS = ["bash", "pwsh", *(["powershell", "cmd"] if WINDOWS else [])]


def run(shell, line, cwd, env):
    exe = find(shell)
    if shell == "bash":
        command = [exe, "-c", line]
    elif shell == "cmd":
        command = f'"{exe}" /d /s /c "{line}"'
    else:
        wrapped = f"try {{ [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) }} catch {{ }}; {line}; exit $LASTEXITCODE"
        command = [exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand",
                   base64.b64encode(wrapped.encode("utf-16-le")).decode()]
    # Files, not pipes: the app that "start" leaves running would keep a pipe open.
    with open(cwd / "out.txt", "wb") as out, open(cwd / "err.txt", "wb") as err:
        code = subprocess.run(command, cwd=cwd, env=env, stdin=subprocess.DEVNULL, stdout=out, stderr=err, timeout=300).returncode
    return code, (cwd / "out.txt").read_text("utf-8"), (cwd / "err.txt").read_text("utf-8", "replace")


@pytest.fixture(scope="module")
def env(tmp_path_factory):
    """A computer where finsheet was never used, and where the first "python" and "python3" are the Microsoft Store stand-ins."""
    stub = tmp_path_factory.mktemp("Store apps")
    for name in ("python", "python3"):
        if WINDOWS:
            shutil.copy(Path(os.environ["SystemRoot"], "System32", "where.exe"), stub / f"{name}.exe")  # fails, whatever it is asked
        else:
            (stub / name).write_text("#!/bin/sh\necho 'Python was not found' >&2\nexit 49\n")
            (stub / name).chmod(0o755)
    others = os.environ["PATH"] if WINDOWS else os.pathsep.join([str(stub.parent), os.environ["PATH"]])
    if not WINDOWS:  # py stands for the Python that does work
        (stub.parent / "py").unlink(missing_ok=True)
        (stub.parent / "py").symlink_to(sys.executable)
    keep = {k: v for k, v in os.environ.items() if not k.startswith(("PYTHON", "FINSHEET", "VIRTUAL_ENV"))}
    return {**keep, "PATH": os.pathsep.join([str(stub), others]), "FINSHEET_HOME": str(tmp_path_factory.mktemp("home") / "finsheet é")}


@pytest.fixture(params=SHELLS)
def shell(request):
    if not find(request.param):
        (pytest.fail if os.getenv("CI") else pytest.skip)(f"{request.param} is not on this computer")
    return request.param


@online
def test_the_whole_job_from_another_folder(shell, env, tmp_path):
    """As the plugin runs it: the command is on PATH and the current folder is someone's own."""
    shutil.copytree(ROOT / "demo" / "company", tmp_path / FOLDER)
    (tmp_path / "json.py").write_text("raise SystemExit('ran code from the folder being checked')")
    env = {**env, "PATH": os.pathsep.join([env["PATH"], str(ROOT / "bin")])}
    q = '"' if shell == "cmd" else "'"
    code, out, err = run(shell, f"finsheet start {q}{FOLDER}{q} --no-browser", tmp_path, env)
    assert code == 0 and "Read 14 files in 6 reports" in out, out + err
    if shell == "bash":  # PowerShell adds messages of its own
        assert err.strip() in {"", "Setting up, this happens once..."}
    try:
        code, out, err = run(shell, "finsheet overview", tmp_path, env)
        assert code == 0 and "management report" in out and "›" in out, out + err
        code, out, err = run(shell, f"finsheet calc costs {q}By category{q} {q}=SUM(B4:B11){q}", tmp_path, env)
        assert code == 0 and "costs_2025-03.xlsx: 83,805.3576" in out, out + err
        code, out, err = run(shell, f"finsheet calc costs {q}By category{q} {q}=B4/B5{q}", tmp_path, env)
        assert "costs_2025-01.xlsx: 6.9183" in out, out + err
        if shell != "cmd":  # quotes inside an argument cannot be passed on from the Command Prompt
            code, out, err = run(shell, "finsheet calc costs Ledger '=SUMIF(C:C,\"Rent\",F:F)'; finsheet decisions", tmp_path, env)
            assert "costs_2025-01.xlsx: 7,489.972" in out and "nothing decided yet" in out, out + err
        code, out, err = run(shell, "finsheet trace costs nothing", tmp_path, env)
        assert code == 1 and err.strip(), out + err
    finally:
        code, out, err = run(shell, "finsheet stop", tmp_path, env)
    assert "Stopped" in out, out + err


@online
def test_from_the_clone_with_the_example(shell, env, tmp_path):
    clone = tmp_path / "my clone"
    shutil.copytree(ROOT, clone, ignore=shutil.ignore_patterns(".git", ".venv", "results", "__pycache__"))
    name = ".\\finsheet" if shell == "cmd" else "./finsheet"
    code, out, err = run(shell, f"{name} start example --no-browser", clone, env)
    assert code == 0 and "Read 14 files in 6 reports" in out, out + err
    code, out, err = run(shell, f"{name} stop", clone, env)
    assert "Stopped" in out, out + err
    q = '"' if shell == "cmd" else "'"
    code, out, err = run(shell, f"{name} explore example -o {q}results/a report{q}", clone, env)
    assert code == 0 and (clone / "results" / "a report" / "report.html").exists(), out + err


def test_versions_agree():
    version = re.search(r'^version = "(.+)"', (ROOT / "pyproject.toml").read_text("utf-8"), re.M)[1]
    plugin = json.loads((ROOT / ".claude-plugin" / "plugin.json").read_text("utf-8"))
    market = json.loads((ROOT / ".claude-plugin" / "marketplace.json").read_text("utf-8"))
    assert plugin["version"] == version and "version" not in market["plugins"][0]
    assert f"## {version}" in (ROOT / "CHANGELOG.md").read_text("utf-8")
    for path in plugin["skills"]:
        assert list((ROOT / path).glob("*/SKILL.md"))


def test_the_fixed_versions_cover_every_dependency():
    fixed = (ROOT / "requirements.txt").read_text("utf-8").lower()
    wanted = re.search(r"^dependencies = \[(.*)\]", (ROOT / "pyproject.toml").read_text("utf-8"), re.M)[1]
    for name in re.findall(r'"([\w-]+)', wanted):
        assert re.search(rf"^{name}==.*\\\n +--hash=sha256:", fixed, re.M), f"{name} is not in requirements.txt"
