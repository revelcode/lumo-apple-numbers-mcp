"""Private, single-folder workspace, cross-process lock and reversible commits."""

import fcntl
import hashlib
import json
import os
import re
import secrets
import shutil
import stat
import subprocess
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile, ZipFile

BASE = Path(__file__).resolve().parent
ROOT = Path(os.environ.get("NUMBERS_FOLDER", str(BASE / "Spreadsheets"))).expanduser()
BACKUPS = BASE / "Backups"
JOBS = BASE / ".jobs"
HELPER = BASE / "Numbers Actions.app"
MAX_BYTES = 64 * 1024 * 1024
TTL = 300
FORMATS = (".numbers", ".xlsx", ".csv", ".pdf")
ID = re.compile("[0-9a-f]{32}")


def setup():
    if not ROOT.is_absolute() or ROOT in (Path.home(), Path("/"), BASE, BACKUPS, JOBS):
        raise ValueError("Choose a dedicated, absolute spreadsheet folder.")
    for folder in (ROOT, BACKUPS, JOBS):
        if folder.is_symlink():
            raise ValueError("Spreadsheet and internal folders must not be symbolic links.")
        folder.mkdir(mode=0o700, exist_ok=True)
        if not folder.is_dir() or folder.resolve() != folder or folder.stat().st_uid != os.getuid():
            raise ValueError("Use an owned local folder without symbolic links.")
    if ROOT.is_relative_to(JOBS) or ROOT.is_relative_to(BACKUPS):
        raise ValueError("Internal folders cannot be the spreadsheet workspace.")


@contextmanager
def locked():
    setup()
    with os.fdopen(
        os.open(BASE / ".lock", os.O_RDWR | os.O_CREAT | os.O_NOFOLLOW, 0o600), "r+"
    ) as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        for d in JOBS.iterdir():
            if (
                ID.fullmatch(d.name)
                and not d.is_symlink()
                and d.is_dir()
                and time.time() - d.stat().st_mtime > TTL + 60
            ):
                shutil.rmtree(d, ignore_errors=True)
        yield


def resolve(name, extensions=(".numbers",), *, folder=None, new=False):
    if (
        not isinstance(name, str)
        or len(name.encode()) > 200
        or name != name.strip()
        or name.startswith(".")
        or any(c in name for c in "/\\:")
        or any(ord(c) < 32 for c in name)
        or Path(name).suffix.lower() not in extensions
    ):
        raise ValueError(
            f"Use one plain filename with extension {' or '.join(extensions)}. No folders."
        )
    path = (folder or ROOT) / name
    if path.is_symlink():
        raise ValueError("Symbolic links are not accepted.")
    if new:
        if path.exists():
            raise ValueError("That file already exists. Choose a new name.")
        return path
    if path.is_dir():
        raise ValueError("Package folders are not supported. Save a Single File copy in Numbers.")
    if not path.is_file():
        raise ValueError("File missing. Check list_files and the exact filename.")
    info = path.stat()
    if info.st_nlink != 1 or info.st_uid != os.getuid():
        raise ValueError("Use a private, regular file you own.")
    if info.st_size > MAX_BYTES:
        raise ValueError("File exceeds 64 MiB. Use a smaller copy.")
    return path


def validate_archive(path):
    if path.suffix.lower() not in (".numbers", ".xlsx"):
        return
    try:
        with ZipFile(path) as z:
            entries = z.infolist()
            if (
                len(entries) > 12000
                or sum(x.file_size for x in entries) > 200 * 1024 * 1024
                or any(
                    x.file_size > 64 * 1024 * 1024
                    or x.flag_bits & 1
                    or x.filename.startswith("/")
                    or ".." in Path(x.filename).parts
                    or "\\" in x.filename
                    or stat.S_ISLNK(x.external_attr >> 16)
                    for x in entries
                )
            ):
                raise ValueError("Unsupported archive layout or size.")
            if any(i.filename.endswith(".iwph") for i in entries):
                raise ValueError("Use an unencrypted copy. Do not send passwords to Lumo.")
    except BadZipFile:
        raise ValueError("This is not a supported single-file spreadsheet.") from None


def fingerprint(path):
    with path.open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def inventory(folder, types):
    rows = []
    for p in folder.iterdir():
        if (
            p.name.startswith(".")
            or p.is_symlink()
            or p.suffix.lower() not in types
            or not p.is_file()
        ):
            continue
        info = p.stat()
        if info.st_uid != os.getuid() or info.st_nlink != 1:
            continue
        rows.append(
            dict(
                file=p.name,
                bytes=info.st_size,
                modified=datetime.fromtimestamp(info.st_mtime)
                .astimezone()
                .isoformat(timespec="seconds"),
            )
        )
    return sorted(rows, key=lambda item: item["modified"], reverse=True)


def publish(candidate, dest):
    """Publish without ever clobbering an existing file, even across volumes."""
    if (
        not candidate.is_file()
        or candidate.is_symlink()
        or not 0 < candidate.stat().st_size <= MAX_BYTES
    ):
        raise ValueError("Unexpected output size or type.")
    tmp = dest.parent / (".numbers-" + secrets.token_hex(16))
    try:
        with tmp.open("xb") as out, candidate.open("rb") as src:
            os.fchmod(out.fileno(), 0o600)
            shutil.copyfileobj(src, out)
            out.flush()
            os.fsync(out.fileno())
        os.link(tmp, dest)
    finally:
        tmp.unlink(missing_ok=True)
    return {"file": dest.name, "bytes": dest.stat().st_size}


def backup(src):
    name = (
        datetime.now().strftime("%Y%m%d-%H%M%S-")
        + secrets.token_hex(4)
        + "-"
        + src.stem[:36]
        + ".numbers"
    )
    out = resolve(name, folder=BACKUPS, new=True)
    publish(src, out)
    if fingerprint(src) != fingerprint(out):
        raise ValueError("File changed during backup. Repeat the preview.")
    return name


def job():
    d = JOBS / secrets.token_hex(16)
    d.mkdir(mode=0o700)
    return d


def lookup(key):
    if not ID.fullmatch(key):
        raise ValueError("Invalid preview ID.")
    d = JOBS / key
    if d.is_symlink() or not d.is_dir() or not (d / "plan.json").is_file():
        raise ValueError("Preview missing, expired, canceled or already applied.")
    return d


def default_copy(src):
    stem = src.stem[:36]
    for suffix in [" edited"] + [f" edited {n}" for n in range(2, 1001)]:
        name = stem + suffix + ".numbers"
        if not os.path.lexists(ROOT / name):
            return name
    raise ValueError("Specify a new output filename.")


def preview(d, src, version, summary, output=None, replace_original=False, native=False):
    if replace_original and output is not None:
        raise ValueError("Choose a copy or replace_original, not both.")
    if fingerprint(src) != version:
        raise ValueError("Source changed. Preview again.")
    dest = src if replace_original else resolve(output or default_copy(src), new=True)
    plan = dict(
        source=src.name,
        source_version=version,
        root=str(ROOT),
        destination=dest.name,
        replace_original=replace_original,
        expires=time.time() + TTL,
        native=native,
        candidate=fingerprint(d / "edited.numbers"),
    )
    if native:
        plan["request"] = fingerprint(d / "actions.json")
    (d / "plan.json").write_text(json.dumps(plan))
    return {
        "status": "preview",
        "source": src.name,
        "destination": dest.name,
        "replace_original": replace_original,
        "backup_on_replace": replace_original,
        "changes": summary,
        "preview_id": d.name,
        "expires_seconds": TTL,
        "next": "Show the changes and destination. Get explicit user approval before apply_edit. Close the original in Numbers before replacing it.",
    }


def helper(d):
    if not HELPER.is_dir():
        raise ValueError("Numbers Actions is not built. Run bash install.sh on your Mac.")
    try:
        subprocess.run(
            ["/usr/bin/open", "-n", "-g", "-W", str(HELPER), "--args", d.name],
            timeout=100,
            check=True,
            stdin=subprocess.DEVNULL,
            capture_output=True,
        )
    except (OSError, subprocess.SubprocessError):
        raise RuntimeError(
            "Could not run Numbers Actions. Check macOS Automation permission. No original was changed."
        ) from None
    if not (d / "result.txt").is_file():
        raise RuntimeError("Numbers Actions did not return a result.")
    report = (d / "result.txt").read_text()
    if report != "OK":
        raise RuntimeError("Numbers Actions failed. " + report[:450])


def apply(key):
    d = lookup(key)
    plan = json.loads((d / "plan.json").read_text())
    if time.time() > plan["expires"] or plan["root"] != str(ROOT):
        raise ValueError("Preview expired or folder changed. Preview again.")
    src = resolve(plan["source"])
    expected = plan["source_version"]
    replace = plan["replace_original"]
    dest = src if replace else resolve(plan["destination"], new=True)
    if fingerprint(src) != expected:
        raise ValueError("The workbook changed since preview. Preview again.")
    candidate = d / "edited.numbers"
    if candidate.is_symlink() or fingerprint(candidate) != plan["candidate"]:
        raise ValueError("Staged file changed.")
    if plan["native"] and fingerprint(d / "actions.json") != plan["request"]:
        raise ValueError("Staged actions changed.")
    if replace:
        # A positive match is a reason to stop. Numbers may close its descriptor after reading.
        result = subprocess.run(
            ["/usr/sbin/lsof", "-t", "--", str(src)], capture_output=True, timeout=5
        )
        if result.returncode not in (0, 1) or result.stderr:
            raise ValueError("Could not check for open files. Save a copy instead.")
        if set(result.stdout.split()) - {str(os.getpid()).encode()}:
            raise ValueError("The original appears to be open. Close it or save a copy.")
    (d / "plan.json").unlink()
    try:
        if plan["native"]:
            helper(d)
            if not candidate.is_file() or candidate.is_symlink():
                raise ValueError("Unexpected native save result.")
        validate_archive(candidate)
        if not 0 < candidate.stat().st_size <= MAX_BYTES:
            raise ValueError("Unexpected workbook size.")
        if fingerprint(src) != expected:
            raise ValueError("Source changed. Retry with a fresh preview.")
        if not replace:
            return {"status": "created", **publish(candidate, dest), "original_preserved": True}
        saved = backup(src)
        tmp = ROOT / (".numbers-" + secrets.token_hex(16))
        try:
            publish(candidate, tmp)
            if (
                fingerprint(src) != expected
                or src.is_symlink()
                or fingerprint(BACKUPS / saved) != expected
            ):
                raise ValueError("Workbook changed. Original left in place.")
            os.replace(tmp, src)
        finally:
            tmp.unlink(missing_ok=True)
        return {"status": "replaced", "file": src.name, "backup": saved}
    finally:
        shutil.rmtree(d, ignore_errors=True)
