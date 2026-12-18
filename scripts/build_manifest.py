#!/usr/bin/env python3
# Copyright 2026 OM Innovation AI Inc. ("UseJunior")
# SPDX-License-Identifier: MIT
"""Build or check manifest.json from the files under sources/.

Usage:
    python3 -I scripts/build_manifest.py           # write manifest.json
    python3 -I scripts/build_manifest.py --check   # verify, exit 1 on any difference

Each source lives in sources/<name>/ with a source.json describing it and a
LICENSE file. Every other file under sources/<name>/ is a stored document. The
script reads bytes only: it never extracts archives to disk and never runs
anything from the documents. Standard library only.
"""

import base64
import hashlib
import io
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

SCHEMA_VERSION = 1
STORED_FORMATS = ("docx", "dotx", "odt")
MAX_FILE_BYTES = 25 * 1024 * 1024
MAX_UNCOMPRESSED_TOTAL = 200 * 1024 * 1024
RATIO_FLOOR_BYTES = 50 * 1024 * 1024
MAX_RATIO = 200
MEMBER_READ_CAP = 64 * 1024 * 1024
XML_READ_CAP = 8 * 1024 * 1024
EICAR = b"X5O!P%@AP[4\\PZX54(P^)7CC)7}$EICAR-STANDARD-ANTIVIRUS-TEST-FILE!$H+H*"
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ENCRYPTED_PACKAGE_UTF16 = "EncryptedPackage".encode("utf-16-le")
OFFICE_DOC_REL_SUFFIX = "/officeDocument"
SOURCE_META = "source.json"
SOURCE_LICENSE = "LICENSE"


def repo_root():
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def sha256_bytes(data):
    return hashlib.sha256(data).hexdigest()


def container_kind(data):
    if data.startswith(OLE_MAGIC):
        return "ole"
    if data.startswith(b"PK"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                zf.infolist()
            return "zip"
        except Exception:
            return "other"
    return "other"


def _read_member(zf, info, cap):
    if info.file_size > cap:
        return None
    try:
        with zf.open(info) as fh:
            return fh.read(cap + 1)[:cap]
    except Exception:
        return None


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def main_part(zf):
    """Return {name, contentType} for the main document part, or None."""
    names = {i.filename: i for i in zf.infolist()}
    rels_info = names.get("_rels/.rels")
    ct_info = names.get("[Content_Types].xml")
    if rels_info is None or ct_info is None:
        return None
    try:
        rels = ET.fromstring(_read_member(zf, rels_info, XML_READ_CAP) or b"")
        types = ET.fromstring(_read_member(zf, ct_info, XML_READ_CAP) or b"")
    except Exception:
        return None
    target = None
    for rel in rels:
        if _local(rel.tag) == "Relationship" and (rel.get("Type") or "").endswith(OFFICE_DOC_REL_SUFFIX):
            target = rel.get("Target")
            break
    if not target:
        return None
    name = "/" + target.lstrip("/")
    overrides, defaults = {}, {}
    for el in types:
        if _local(el.tag) == "Override" and el.get("PartName"):
            overrides[el.get("PartName").lower()] = el.get("ContentType")
        elif _local(el.tag) == "Default" and el.get("Extension"):
            defaults[el.get("Extension").lower()] = el.get("ContentType")
    ctype = overrides.get(name.lower())
    if ctype is None and "." in name.rsplit("/", 1)[-1]:
        ctype = defaults.get(name.rsplit(".", 1)[-1].lower())
    return {"name": name, "contentType": ctype}


THIRD_PARTY_FOLDER = "Customers"
FLAT_OPC_EXTS = ("xml", "fopc")
FLAT_OPC_NS = "http://schemas.microsoft.com/office/2006/xmlPackage"
FLAT_OPC_MAX_PARSE = 64 * 1024 * 1024
WORD_MAIN_TYPES = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
)


def flat_opc_parts(data):
    """Return (parts, main_part) for a flat-OPC Word package, or None when the
    bytes are not one. parts is a list of (name, contentType, decoded bytes or
    None). Files that declare a DTD or entities are never parsed."""
    if len(data) > FLAT_OPC_MAX_PARSE or b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        return None
    try:
        root = ET.fromstring(data)
    except Exception:
        return None
    if root.tag != "{%s}package" % FLAT_OPC_NS:
        return None
    q = lambda n: "{%s}%s" % (FLAT_OPC_NS, n)
    parts, types, target = [], {}, None
    for part in root.iter(q("part")):
        name = part.get(q("name")) or ""
        ctype = part.get(q("contentType"))
        types[name.lower()] = ctype
        body = None
        bin_el = part.find(q("binaryData"))
        if bin_el is not None:
            try:
                body = base64.b64decode("".join((bin_el.text or "").split()))
            except Exception:
                body = None
        parts.append((name, ctype, body))
        if name == "/_rels/.rels" and target is None:
            xml_el = part.find(q("xmlData"))
            if xml_el is not None:
                for rel in xml_el.iter():
                    if _local(rel.tag) == "Relationship" and (rel.get("Type") or "").endswith(OFFICE_DOC_REL_SUFFIX):
                        target = rel.get("Target")
                        break
    main = None
    if target:
        name = "/" + target.lstrip("/")
        main = {"name": name, "contentType": types.get(name.lower())}
    return parts, main


def path_problems(rel_path, listed):
    """Reason codes that follow from the source path alone. listed maps a
    source path to {"reason", "note"} (from the source's source.json)."""
    problems = set()
    if THIRD_PARTY_FOLDER in rel_path.split("/")[:-1]:
        problems.add("third-party-content")
    if rel_path in listed:
        problems.add(listed[rel_path]["reason"])
    return problems


def inspect_bytes(rel_path, data, listed=None):
    """Return (facts, problems). facts go in the manifest; problems are
    screening violations (reason codes) that forbid storing the file."""
    problems = path_problems(rel_path, listed or {})
    ext = rel_path.rsplit(".", 1)[-1].lower() if "." in os.path.basename(rel_path) else ""
    base = os.path.basename(rel_path).lower()
    if ext in ("docm", "dotm"):
        problems.add("macro-enabled")
    elif ext in FLAT_OPC_EXTS:
        return _inspect_flat_opc(data, base, problems)
    elif ext not in STORED_FORMATS:
        problems.add("format-not-read")
    if "virus" in base or "eicar" in base or EICAR in data:
        problems.add("virus-sample")
    if len(data) > MAX_FILE_BYTES:
        problems.add("too-large")
    kind = container_kind(data)
    facts = {
        "format": ext,
        "container": kind,
        "encrypted": kind == "ole" and ENCRYPTED_PACKAGE_UTF16 in data,
        "mainPart": None,
    }
    if kind == "zip":
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            infos = zf.infolist()
            total = sum(i.file_size for i in infos)
            if total > MAX_UNCOMPRESSED_TOTAL or (
                total > RATIO_FLOOR_BYTES and total > MAX_RATIO * max(len(data), 1)
            ):
                problems.add("expansion-ratio")
            for i in infos:
                low = i.filename.lower()
                if low.rsplit("/", 1)[-1] == "vbaproject.bin":
                    problems.add("macro-enabled")
                if low.startswith("word/fonts/") or low.endswith(".odttf") or (
                    ext == "odt" and low.startswith("fonts/")
                ):
                    problems.add("embedded-fonts")
            if "expansion-ratio" not in problems:
                for i in infos:
                    body = _read_member(zf, i, MEMBER_READ_CAP)
                    if body and EICAR in body:
                        problems.add("virus-sample")
            facts["mainPart"] = main_part(zf)
            ctype = (facts["mainPart"] or {}).get("contentType") or ""
            if "macroenabled" in ctype.lower():
                problems.add("macro-enabled")
    return facts, sorted(problems)


def _inspect_flat_opc(data, base, problems):
    facts = {"format": "flat-opc", "container": "xml", "encrypted": False, "mainPart": None}
    if "virus" in base or "eicar" in base or EICAR in data:
        problems.add("virus-sample")
    if len(data) > MAX_FILE_BYTES:
        problems.add("too-large")
    found = flat_opc_parts(data)
    if found is None:
        problems.add("format-not-read")
        return facts, sorted(problems)
    parts, main = found
    facts["mainPart"] = main
    ctype = (main or {}).get("contentType") or ""
    if "macroenabled" in ctype.lower():
        problems.add("macro-enabled")
    has_word_parts = any(n.lower().startswith("/word/") for n, _, _ in parts)
    if ctype not in WORD_MAIN_TYPES:
        # A missing or damaged main part is kept when Word parts are present;
        # any other main content type is not a Word document.
        if main is not None and main.get("contentType") is not None or not has_word_parts:
            problems.add("format-not-read")
    for name, _, body in parts:
        low = name.lower()
        if low.rsplit("/", 1)[-1] == "vbaproject.bin":
            problems.add("macro-enabled")
        if low.startswith("/word/fonts/") or low.endswith(".odttf"):
            problems.add("embedded-fonts")
        if body and EICAR in body:
            problems.add("virus-sample")
    return facts, sorted(problems)


def load_sources(root):
    src_dir = os.path.join(root, "sources")
    sources = []
    for name in sorted(os.listdir(src_dir)):
        meta_path = os.path.join(src_dir, name, SOURCE_META)
        if not os.path.isfile(meta_path):
            continue
        with open(meta_path, "rb") as fh:
            meta = json.load(fh)
        meta["name"] = name
        sources.append(meta)
    return sources


def walk_source(root, name):
    base = os.path.join(root, "sources", name)
    out = []
    for dirpath, dirnames, filenames in os.walk(base):
        dirnames.sort()
        for fn in filenames:
            full = os.path.join(dirpath, fn)
            rel = os.path.relpath(full, base).replace(os.sep, "/")
            if rel in (SOURCE_META, SOURCE_LICENSE):
                continue
            out.append(rel)
    return sorted(out)


def build(root):
    """Return (manifest dict, list of screening errors)."""
    sources = load_sources(root)
    files, errors = [], []
    for src in sources:
        for rel in walk_source(root, src["name"]):
            repo_path = "sources/%s/%s" % (src["name"], rel)
            with open(os.path.join(root, repo_path), "rb") as fh:
                data = fh.read()
            facts, problems = inspect_bytes(rel, data, src.get("listedExclusions", {}))
            if problems:
                errors.append("%s: stored file fails screening: %s" % (repo_path, ", ".join(problems)))
            entry = {
                "path": repo_path,
                "sha256": sha256_bytes(data),
                "size": len(data),
                "source": {"repository": src["repository"], "commit": src["commit"], "path": rel},
            }
            entry.update(facts)
            files.append(entry)
    files.sort(key=lambda e: e["path"])
    manifest = {
        "schemaVersion": SCHEMA_VERSION,
        "sources": [
            {
                "name": s["name"],
                "repository": s["repository"],
                "commit": s["commit"],
                "license": s["license"],
                "licenseFile": "sources/%s/%s" % (s["name"], SOURCE_LICENSE),
            }
            for s in sources
        ],
        "files": files,
    }
    return manifest, errors


def dumps(obj):
    return json.dumps(obj, indent=2, ensure_ascii=False, sort_keys=False) + "\n"


def check_counts(root, manifest, errors):
    """Stored + excluded must equal each source's declared file count."""
    excluded_path = os.path.join(root, "excluded.json")
    with open(excluded_path, "rb") as fh:
        excluded = json.load(fh)
    stored = {e["path"] for e in manifest["files"]}
    by_source_ex = {}
    for e in excluded.get("files", []):
        if e["path"] in stored:
            errors.append("%s: listed in excluded.json but present on disk" % e["path"])
        by_source_ex[e["sourceName"]] = by_source_ex.get(e["sourceName"], 0) + 1
    for s in load_sources(root):
        n_stored = sum(1 for e in manifest["files"] if e["path"].startswith("sources/%s/" % s["name"]))
        n_ex = by_source_ex.get(s["name"], 0)
        if n_stored + n_ex != s["fileCount"]:
            errors.append(
                "source %s: %d stored + %d excluded != %d files at source commit"
                % (s["name"], n_stored, n_ex, s["fileCount"])
            )


def compare(old, new, errors):
    old_by = {e["path"]: e for e in old.get("files", [])}
    new_by = {e["path"]: e for e in new["files"]}
    for p in sorted(set(new_by) - set(old_by)):
        errors.append("%s: file on disk has no manifest entry" % p)
    for p in sorted(set(old_by) - set(new_by)):
        errors.append("%s: manifest entry has no file" % p)
    for p in sorted(set(old_by) & set(new_by)):
        for key in sorted(set(old_by[p]) | set(new_by[p])):
            if old_by[p].get(key) != new_by[p].get(key):
                errors.append(
                    "%s: %s differs (manifest %r, recomputed %r)"
                    % (p, key, old_by[p].get(key), new_by[p].get(key))
                )
    for key in ("schemaVersion", "sources"):
        if old.get(key) != new[key]:
            errors.append("manifest %s differs from recomputed value" % key)


def main(argv):
    check = "--check" in argv[1:]
    root = repo_root()
    manifest, errors = build(root)
    check_counts(root, manifest, errors)
    out_path = os.path.join(root, "manifest.json")
    text = dumps(manifest)
    if check:
        try:
            with open(out_path, "rb") as fh:
                raw = fh.read()
            old = json.loads(raw)
        except Exception as exc:
            errors.append("manifest.json unreadable: %s" % exc)
            raw, old = b"", {"files": []}
        compare(old, manifest, errors)
        if not errors and raw != text.encode("utf-8"):
            errors.append("manifest.json is not in canonical form; rebuild it")
        if errors:
            for e in errors:
                print("ERROR: " + e, file=sys.stderr)
            print("manifest check FAILED (%d problems)" % len(errors), file=sys.stderr)
            return 1
        print("manifest check passed: %d files" % len(manifest["files"]))
        return 0
    if errors:
        for e in errors:
            print("ERROR: " + e, file=sys.stderr)
        return 1
    with open(out_path, "wb") as fh:
        fh.write(text.encode("utf-8"))
    print("wrote manifest.json: %d files" % len(manifest["files"]))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
