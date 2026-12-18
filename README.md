# safe-docx-test-documents

SafeDocx tests its Word handling mostly against small documents built inside
its own tests. Those cannot show how the library behaves across everything real
documents contain: nested tables, fields, content controls, footnotes, tracked
changes of every kind, and unusual or damaged packaging. A large set of real
documents is needed for that, and binary files of that size do not belong in
the SafeDocx repository itself.

This repository holds those documents and a manifest that describes each one.
[SafeDocx](https://github.com/UseJunior/safe-docx) pins this repository by
commit and verifies every file it uses by SHA-256 against `manifest.json`.

## Sources

### Aspose.Words FOSS for .NET

The files under `sources/aspose-words-foss-dotnet/` come from the `TestData/`
and `TestGold/` folders of
[Aspose.Words FOSS for .NET](https://github.com/aspose-words-foss/Aspose.Words-FOSS-for-.NET)
at commit `5376f43fc14c9fa0a9786513e2379f318261b941`. They are published by
Aspose Pty Ltd under the MIT License; the licence text is kept unchanged in
[`sources/aspose-words-foss-dotnet/LICENSE`](sources/aspose-words-foss-dotnet/LICENSE).
Each file keeps its path from the source repository and is unmodified.

Thank you to Aspose Pty Ltd for publishing these documents. A test set of this
breadth is hard to build, and it lets SafeDocx test against real documents.

## Layout

```
manifest.json                 one entry per stored file
excluded.json                 one entry per source file that was not stored, with a reason
scripts/build_manifest.py     rebuilds or checks manifest.json
scripts/import_aspose_words_foss.py   the import that produced the source folder and excluded.json
sources/<name>/source.json    where a source came from and how many files it had
sources/<name>/LICENSE        the source's licence, unchanged
sources/<name>/...            the documents, at their source paths
```

A new source is added as another `sources/<name>/` folder with its own
`source.json` and `LICENSE`; the manifest format does not change.

## Manifest

`manifest.json` has `schemaVersion` (currently 1), a `sources` array (`name`,
`repository`, `commit`, `license` as an SPDX identifier, `licenseFile`), and a
`files` array sorted by path. Each file entry has:

| Field | Meaning |
|---|---|
| `path` | Path in this repository. |
| `sha256`, `size` | SHA-256 and byte length of the file. |
| `source` | `repository`, `commit` and `path` of the file in its source. |
| `format` | `docx`, `dotx` or `odt` from the file extension, or `flat-opc` for a flat-OPC Word package (`.xml` or `.fopc`). |
| `container` | `zip` for a readable ZIP package, `ole` for an OLE compound file, `xml` for a flat-OPC package, `other` for anything else (empty, truncated or deliberately corrupt files). |
| `encrypted` | `true` when an OLE compound file carries an `EncryptedPackage` stream (an encrypted Office document). |
| `mainPart` | The main document part's `name` and `contentType`: for a ZIP package read from `_rels/.rels` and `[Content_Types].xml`, for a flat-OPC package from its `/_rels/.rels` part and that part's `pkg:contentType`; `null` when there is none. |

A flat-OPC file is a whole Word package written out as a single XML file:
each part that a `.docx` would hold as a ZIP member appears as one
`pkg:part` element, with XML parts inline and binary parts in base64.

Some files are damaged or encrypted on purpose, because the source uses them to
test how a reader refuses them. They are kept and marked by `container`,
`encrypted` and `mainPart`. Identical files can appear under more than one path;
deduplicate by `sha256` if needed.

Packages may contain embedded objects (spreadsheets, OLE objects, ActiveX data)
as inert binary parts; no stored package contains a VBA project.

## Screening

Every file in the source folders is either stored and listed in
`manifest.json`, or not stored and listed in `excluded.json` with one reason
code. The two counts add up to the source's `fileCount` in `source.json`.

| Reason code | Rule |
|---|---|
| `format-not-read` | The file is not a `.docx`, `.dotx` or `.odt`, nor a `.xml` or `.fopc` flat-OPC package whose main part is a Word document or template. Files that declare a DTD or entities are not parsed and stay here. |
| `macro-enabled` | `.docm` or `.dotm`, or a package with a `vbaProject.bin` member or a macro-enabled main content type. |
| `virus-sample` | The name contains `virus` or `eicar`, or the bytes contain the EICAR test string. |
| `embedded-fonts` | The package has members under `word/fonts/` (or `Fonts/` in an ODT) or any `.odttf` member. A font carries its own licence. |
| `expansion-ratio` | A ZIP package whose declared uncompressed size is over 200 MB, or over 50 MB at more than 200 times the stored size. |
| `personal-data` | The file's content is personal data and nothing else. |
| `third-party-content` | The file sits in a source folder named Customers, or is on the short list of documents written by a third party. |
| `too-large` | Over 25 MB. |
| `bytes-unavailable` | A Word file whose real bytes could not be obtained. |

When several reasons apply, the first in the order virus-sample, macro-enabled,
format-not-read, bytes-unavailable, personal-data, third-party-content,
too-large, expansion-ratio, embedded-fonts is recorded. Files excluded by name
are listed with a short note in `listedExclusions` in the source's
`source.json`. For files not stored, `sha256` and `size` come from the Git LFS
pointer when the source keeps the file in LFS.

## Checking

```
python3 -I scripts/build_manifest.py --check
```

This needs only Python 3 and its standard library. It rehashes every stored
file, recomputes the manifest fields and the screening rules, and fails with a
message for each file on disk with no entry, each entry with no file, each
`sha256` or `size` that differs, each recorded fact that differs, and each
stored file that breaks a screening rule. It also checks that stored and
excluded counts add up. CI runs it on every push and pull request.

Run without `--check` to rewrite `manifest.json`. The output is deterministic,
so a rebuild of unchanged files gives byte-identical JSON.

The scripts read bytes only. They do not extract packages to disk or run
anything from the documents.

## Licence

Everything in this repository is under the MIT License, with two copyright
holders. The imported documents keep their source's licence and copyright
notice (see each `sources/<name>/LICENSE`). The scripts, manifest and
documentation are Copyright (c) 2026 OM Innovation AI Inc. ("UseJunior"); see
[LICENSE](LICENSE) and [NOTICE](NOTICE).
