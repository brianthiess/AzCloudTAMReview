"""launch.py - set up and start the report wizard.

Keeps the report's Python packages in a per-user virtual environment outside
the report-app folder (which is shared through OneDrive and used from both Windows
and Mac, so a venv inside it would break). The environment is rebuilt when
requirements.txt changes or the Python it was made from goes away.

The START HERE launchers call this; it only needs the standard library.
    python launch.py               set up if needed, then open the wizard
    python launch.py --setup-only  set up if needed, don't open the wizard
    python launch.py --rebuild     throw the environment away and rebuild it
"""
import hashlib, json, os, shutil, subprocess, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
REQUIREMENTS = HERE / "requirements.txt"
APP_NAME = "CloudTAMReport"
MIN_PYTHON = (3, 9)
MIN_TK = 8.6


def _env_dir():
    if sys.platform == "win32":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share")
    return base / APP_NAME / "venv"


def _env_python(env, windowed=False):
    if sys.platform == "win32":
        return env / "Scripts" / ("pythonw.exe" if windowed else "python.exe")
    return env / "bin" / "python"


def _fail(message):
    print()
    print("  " + message.replace("\n", "\n  "))
    print()
    sys.exit(1)


def _check_base_python():
    if sys.version_info < MIN_PYTHON:
        _fail(f"Python {'.'.join(map(str, MIN_PYTHON))} or newer is needed; this is {sys.version.split()[0]}.")
    try:
        import tkinter
    except ImportError:
        if sys.platform == "darwin":
            _fail("This Python can't open windows (no Tk).\n"
                  "Install Python from https://www.python.org/downloads/macos/\n"
                  "or, with Homebrew:  brew install python-tk")
        _fail("This Python can't open windows (no Tk).\n"
              "Re-run the Python installer, choose Modify, and tick 'tcl/tk and IDLE'.")
    if tkinter.TkVersion < MIN_TK:
        _fail(f"This Python uses Tk {tkinter.TkVersion}, which is too old for the wizard\n"
              "(Apple's built-in Python ships it). Install Python from\n"
              "https://www.python.org/downloads/macos/  or run:  brew install python-tk")


def _stamp():
    digest = hashlib.sha256(REQUIREMENTS.read_bytes()).hexdigest()
    return {"requirements": digest, "base_python": sys.executable,
            "base_version": sys.version.split()[0]}


def _is_current(env):
    stamp_file = env / "setup-stamp.json"
    if not _env_python(env).exists() or not stamp_file.exists():
        return False
    try:
        return json.loads(stamp_file.read_text(encoding="utf-8")) == _stamp()
    except (OSError, ValueError):
        return False


def _build(env):
    print(f"  Setting up the report's Python packages (first run only, about a minute).")
    print(f"  Location: {env}")
    print()
    if env.exists():
        shutil.rmtree(env, ignore_errors=True)
    env.parent.mkdir(parents=True, exist_ok=True)
    if subprocess.run([sys.executable, "-m", "venv", str(env)]).returncode != 0:
        _fail("Couldn't create the Python environment (see the message above).")
    python = str(_env_python(env))
    install = subprocess.run([python, "-m", "pip", "install", "--disable-pip-version-check",
                              "--requirement", str(REQUIREMENTS)])
    if install.returncode != 0:
        shutil.rmtree(env, ignore_errors=True)
        _fail("Installing the packages failed (see the message above). Check the internet\n"
              "connection or proxy, then start the wizard again.")
    (env / "setup-stamp.json").write_text(json.dumps(_stamp()), encoding="utf-8")
    print()
    print("  Setup complete.")


def _open_wizard(env):
    wizard = str(HERE / "wizard.py")
    os.environ["TK_SILENCE_DEPRECATION"] = "1"
    os.chdir(HERE)
    if sys.platform == "win32":
        # Detach so the launcher's console window can close behind the wizard.
        flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
        subprocess.Popen([str(_env_python(env, windowed=True)), wizard], creationflags=flags,
                         close_fds=True)
        return
    python = str(_env_python(env))
    os.execv(python, [python, wizard])


def main(argv):
    _check_base_python()
    if not REQUIREMENTS.exists():
        _fail(f"requirements.txt is missing from {HERE}.")
    env = _env_dir()
    if "--rebuild" in argv or not _is_current(env):
        _build(env)
    if "--setup-only" not in argv:
        print("  Opening the report wizard...")
        _open_wizard(env)


if __name__ == "__main__":
    main(sys.argv[1:])
