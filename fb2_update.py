"""Checking whether a newer version of the program has been published on GitHub.

The program never goes on the internet by itself: only when Help > Check for updates is clicked does it ask
GitHub for the number of the newest version. It asks with the curl program that Windows 10 and later and
almost every Linux have, so the program itself needs no internet code of its own.

How the check is kept safe:
- Only HTTPS, with the site's certificate checked by curl; never plain http, and no redirect is followed,
  so the answer can only come from api.github.com.
- curl's own settings files are ignored (-q), so nothing on the computer can change these choices.
- The answer may be at most 64 KB and take at most 15 seconds.
- The answer is only read: the one thing taken from it is the version number, which must look like 1.2.3.
  Nothing from it is run, written to disk, or opened; the download page opened in the browser is the
  program's own fixed address.
- Nothing is downloaded or installed, and nothing about the computer or the user is sent: no settings,
  no identifier, not even the program's own version.
"""
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

PROJECT_URL = "https://github.com/Silent-m/Konvertum"
RELEASES_URL = PROJECT_URL + "/releases/latest"
LATEST_API = "https://api.github.com/repos/Silent-m/Konvertum/releases/latest"
MAX_ANSWER = 64 * 1024  # bytes; GitHub's answer is about 5 KB


class UpdateError(Exception):
    """GitHub could not be asked: no internet, no curl, or an answer that is not understood."""


def curl():
    """The curl program: Windows' own (never one from the current folder), or the one on the PATH."""
    if sys.platform == "win32":
        own = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "curl.exe"
        return str(own) if own.is_file() else None
    for own in ("/usr/bin/curl", "/bin/curl"):
        if os.path.isfile(own):
            return own
    return shutil.which("curl")


def version_tuple(text):
    """(0, 20, 0) for "v0.20.0" or "0.20.0"; raises ValueError for anything else."""
    m = re.fullmatch(r"v?(\d{1,4})\.(\d{1,4})\.(\d{1,4})", text or "", re.ASCII)
    if not m:
        raise ValueError(f"not a version number: {text!r}")
    return tuple(int(part) for part in m.groups())


NO_CONNECTION = "the computer is not connected to the internet, or GitHub cannot be reached"
TOO_SLOW = "GitHub did not answer in time"
NOT_SECURE = "the connection to GitHub could not be checked as secure"
NOT_UNDERSTOOD = "GitHub's answer was not understood"
TOO_LONG = "GitHub's answer was too long"
NO_CURL = "the curl program was not found"
REFUSED = "GitHub did not give the version number; please try again later"
CURL_ERRORS = {22: REFUSED, 5: NO_CONNECTION, 6: NO_CONNECTION, 7: NO_CONNECTION, 28: TOO_SLOW, 35: NOT_SECURE,
               51: NOT_SECURE, 53: NOT_SECURE, 58: NOT_SECURE, 59: NOT_SECURE, 60: NOT_SECURE, 63: TOO_LONG,
               77: NOT_SECURE, 83: NOT_SECURE, 90: NOT_SECURE, 91: NOT_SECURE}


def outside_environment():
    """The environment for a program outside this one. A PyInstaller build on Linux points LD_LIBRARY_PATH at
    its own libraries, which can crash other programs; they get the value from before."""
    env = os.environ.copy()
    if getattr(sys, "frozen", False) and "LD_LIBRARY_PATH" in env:
        orig = env.pop("LD_LIBRARY_PATH_ORIG", None)
        if orig:
            env["LD_LIBRARY_PATH"] = orig
        else:
            del env["LD_LIBRARY_PATH"]
    return env


def latest_version(timeout=15):
    """The number of the newest version published on GitHub, such as "0.21.0". UpdateError says, in plain
    words, why GitHub could not be asked."""
    program = curl()
    if not program:
        raise UpdateError(NO_CURL)
    command = [program, "-q",  # -q first: curl's own settings files are not read
               "--silent", "--fail", "--proto", "=https", "--tlsv1.2", "--max-redirs", "0",
               "--max-time", str(timeout), "--max-filesize", str(MAX_ANSWER),
               "--header", "Accept: application/vnd.github+json", LATEST_API]
    try:
        with subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL,
                              env=outside_environment(),
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)) as process:
            answer = process.stdout.read(MAX_ANSWER + 1)  # never more than this is kept
            if len(answer) > MAX_ANSWER:
                process.kill()
                raise UpdateError(TOO_LONG)
            code = process.wait(timeout + 5)
    except subprocess.TimeoutExpired as exc:
        raise UpdateError(TOO_SLOW) from exc
    except OSError as exc:
        raise UpdateError(NO_CURL) from exc
    if code != 0:
        raise UpdateError(CURL_ERRORS.get(code, NO_CONNECTION if code < 30 else NOT_UNDERSTOOD))
    try:
        tag = json.loads(answer.decode("utf-8"))["tag_name"]
        version_tuple(tag)
    except (ValueError, KeyError, TypeError) as exc:
        raise UpdateError(NOT_UNDERSTOOD) from exc
    return tag.lstrip("v")


def is_newer(latest, current):
    return version_tuple(latest) > version_tuple(current)
