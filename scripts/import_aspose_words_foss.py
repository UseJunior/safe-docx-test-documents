#!/usr/bin/env python3
# Copyright 2026 OM Innovation AI Inc. ("UseJunior")
# SPDX-License-Identifier: Apache-2.0
"""Import TestData/ and TestGold/ from a clone of Aspose.Words FOSS for .NET.

Usage:
    python3 -I scripts/import_aspose_words_foss.py <source-clone>

The clone must be checked out at the commit named below, with Git LFS bytes
pulled for *.docx, *.dotx and *.odt under TestData/ and TestGold/. Other
LFS-tracked files may stay as pointer files: their SHA-256 and size are taken
from the pointer. Writes sources/aspose-words-foss-dotnet/ (documents and
source.json) and excluded.json, then run build_manifest.py.
"""

import json
import os
import re
import shutil
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_manifest as bm  # noqa: E402

NAME = "aspose-words-foss-dotnet"
REPOSITORY = "https://github.com/aspose-words-foss/Aspose.Words-FOSS-for-.NET"
COMMIT = "5376f43fc14c9fa0a9786513e2379f318261b941"
FOLDERS = ("TestData", "TestGold")
POINTER_RE = re.compile(
    rb"\Aversion https://git-lfs\.github\.com/spec/v1\noid sha256:([0-9a-f]{64})\nsize (\d+)\n"
)
# Files excluded by name, with the reason and why. Customers/ folders are
# excluded by rule in build_manifest.py and need no entry here.
LISTED_EXCLUSIONS = {
    "TestData/Performance/CSharp Language Specification.docx": {
        "reason": "third-party-content",
        "note": "A specification written and published by Microsoft, not by Aspose.",
    },
    "TestData/ImportTxt/Test24408.docx": {
        "reason": "personal-data",
        "note": "The whole content is one person's name.",
    },
    "TestData/ImportTxt/Test24408.odt": {
        "reason": "personal-data",
        "note": "The whole content is one person's name.",
    },
}
# Order decides the one reason recorded when several apply.
REASON_ORDER = (
    "virus-sample",
    "macro-enabled",
    "format-not-read",
    "bytes-unavailable",
    "personal-data",
    "third-party-content",
    "too-large",
    "expansion-ratio",
    "embedded-fonts",
)


def git(src, *args):
    return subprocess.run(["git", "-C", src] + list(args), check=True, capture_output=True).stdout


def main(argv):
    if len(argv) != 2:
        print(__doc__, file=sys.stderr)
        return 2
    src = os.path.abspath(argv[1])
    head = git(src, "rev-parse", "HEAD").decode().strip()
    if head != COMMIT:
        print("source clone is at %s, expected %s" % (head, COMMIT), file=sys.stderr)
        return 1
    paths = [p.decode("utf-8") for p in git(src, "ls-files", "-z", "--", *FOLDERS).split(b"\0") if p]
    root = bm.repo_root()
    dest_base = os.path.join(root, "sources", NAME)
    for p in LISTED_EXCLUSIONS:
        assert p in paths, "listed exclusion not in source: " + p
    for entry in os.listdir(dest_base) if os.path.isdir(dest_base) else []:
        if entry in FOLDERS:
            shutil.rmtree(os.path.join(dest_base, entry))
    excluded, stored = [], 0
    for rel in sorted(paths):
        with open(os.path.join(src, rel), "rb") as fh:
            data = fh.read()
        m = POINTER_RE.match(data) if len(data) < 1024 else None
        ext = rel.rsplit(".", 1)[-1].lower() if "." in os.path.basename(rel) else ""
        if m:
            sha, size = m.group(1).decode(), int(m.group(2))
            problems = bm.path_problems(rel, LISTED_EXCLUSIONS)
            base = os.path.basename(rel).lower()
            if "virus" in base or "eicar" in base:
                problems.add("virus-sample")
            if ext in ("docm", "dotm"):
                problems.add("macro-enabled")
            elif ext not in bm.STORED_FORMATS:
                problems.add("format-not-read")
            else:
                problems.add("bytes-unavailable")
        else:
            sha, size = bm.sha256_bytes(data), len(data)
            _, problems = bm.inspect_bytes(rel, data, LISTED_EXCLUSIONS)
            problems = set(problems)
        if problems:
            reason = next(r for r in REASON_ORDER if r in problems)
            excluded.append({
                "path": "sources/%s/%s" % (NAME, rel),
                "sourceName": NAME,
                "source": {"repository": REPOSITORY, "commit": COMMIT, "path": rel},
                "sha256": sha,
                "size": size,
                "reason": reason,
            })
            continue
        out = os.path.join(dest_base, rel)
        os.makedirs(os.path.dirname(out), exist_ok=True)
        with open(out, "wb") as fh:
            fh.write(data)
        stored += 1
    assert stored + len(excluded) == len(paths), "count mismatch"
    meta = {
        "repository": REPOSITORY,
        "commit": COMMIT,
        "license": "MIT",
        "folders": list(FOLDERS),
        "fileCount": len(paths),
        "listedExclusions": LISTED_EXCLUSIONS,
    }
    with open(os.path.join(dest_base, bm.SOURCE_META), "wb") as fh:
        fh.write(bm.dumps(meta).encode("utf-8"))
    excluded.sort(key=lambda e: e["path"])
    with open(os.path.join(root, "excluded.json"), "wb") as fh:
        fh.write(bm.dumps({"schemaVersion": 1, "files": excluded}).encode("utf-8"))
    print("source files: %d, stored: %d, excluded: %d" % (len(paths), stored, len(excluded)))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
