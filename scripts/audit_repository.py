import io
import json
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
GIT = os.environ.get("GIT_EXECUTABLE", "git")

IDENTITY_TERMS = [b"ser" + b"gi", b"ser" + b"hii", b"matu" + b"siak"]

PATTERNS = {
    "windows_absolute_path": re.compile(rb"(?i)(?:^|[^A-Za-z0-9])[A-Z]:[\\/](?:Users|Documents|Desktop|Temp|Windows|Program Files)[\\/]"),
    "posix_personal_path": re.compile(rb"(?i)(?:^|[\s\"'])/(?:Users|home|tmp|var/tmp)/[^\s\"']+"),
    "email_address": re.compile(rb"(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b"),
    "personal_identity": re.compile(rb"(?i)\b(?:" + b"|".join(IDENTITY_TERMS) + rb")\b"),
    "private_key": re.compile(rb"-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----"),
    "common_api_token": re.compile(rb"(?i)\b(?:AKIA[0-9A-Z]{16}|AIza[0-9A-Za-z_-]{30,}|ghp_[0-9A-Za-z]{30,}|github_pat_[0-9A-Za-z_]{30,}|sk-[0-9A-Za-z]{20,})\b"),
    "credential_assignment": re.compile(rb"(?i)\b(?:password|passwd|secret|api[_-]?key|access[_-]?token)\s*[:=]\s*[\"']?[^\s\"']{8,}"),
}


def git(*args):
    return subprocess.run(
        [GIT, *args],
        cwd=ROOT,
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    ).stdout


def scan_blob(label, data, findings, allow_nested=True):
    for pattern_name, pattern in PATTERNS.items():
        for match in pattern.finditer(data):
            snippet = match.group(0)[:120].decode("utf-8", "replace")
            findings.append({"location": label, "pattern": pattern_name, "snippet": snippet})
    if allow_nested and data.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as nested:
                for entry in nested.infolist():
                    if entry.is_dir():
                        continue
                    scan_blob(f"{label}!{entry.filename}", nested.read(entry), findings, allow_nested=False)
        except zipfile.BadZipFile:
            pass


tracked = [item.decode("utf-8") for item in git("ls-files", "-z").split(b"\0") if item]
tree_findings = []
for relative in tracked:
    scan_blob(relative, (ROOT / relative).read_bytes(), tree_findings)

archive_bytes = Path(sys.argv[1]).read_bytes() if len(sys.argv) > 1 else git("archive", "--format=zip", "HEAD")
archive_findings = []
archive_entries = 0
with zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
    for entry in archive.infolist():
        if entry.is_dir():
            continue
        archive_entries += 1
        scan_blob(f"archive:{entry.filename}", archive.read(entry), archive_findings)

result = {
    "trackedFilesScanned": len(tracked),
    "archiveEntriesScanned": archive_entries,
    "archiveBytes": len(archive_bytes),
    "patterns": list(PATTERNS),
    "trackedTreeFindings": tree_findings,
    "archiveFindings": archive_findings,
    "pass": not tree_findings and not archive_findings,
}
print(json.dumps(result, indent=2))
if not result["pass"]:
    sys.exit(1)
