"""Read-only structural checks for a Visio drawing package.

These checks do not establish desktop compatibility or visual editability.
"""

import posixpath
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
VIS = "{http://schemas.microsoft.com/office/visio/2012/main}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
VREL = "http://schemas.microsoft.com/visio/2010/relationships/"


def page_relationship_id(page):
    """Require one unambiguous link from the page index to the drawing."""
    refs = page.findall(VIS + "Rel")
    if len(refs) > 1:
        raise ValueError("Page has multiple relationship references.")
    if not refs or not refs[0].get(RID, "").strip():
        raise ValueError("Page has no relationship ID.")
    return refs[0].get(RID)


def _target(source, target):
    """Resolve an internal OPC relationship relative to its source part."""
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or uri.query:
        raise ValueError("invalid internal target")
    name = unquote(uri.path)
    if not name and uri.fragment and source:
        return source
    if not name or "\\" in name:
        raise ValueError("invalid internal target")
    name = posixpath.normpath(name.lstrip("/") if name.startswith("/") else
                              posixpath.join(posixpath.dirname(source), name))
    if name == ".." or name.startswith("../") or name == ".":
        raise ValueError("target escapes package")
    return name


def inspect_vsdx(path) -> tuple[list[str], list[str], str]:
    """Return failures, unverified checks and a structural summary."""
    failures = []
    unverified = ["Desktop Microsoft Visio opening, rendering and editing remain unverified."]
    pages = 0
    try:
        with ZipFile(path) as package:
            names = [i.filename for i in package.infolist() if not i.is_dir()]
            parts = set(names)
            if len(names) != len(parts):
                failures.append("Duplicate package parts.")
            for name in sorted(parts):
                if name.startswith("/") or "\\" in name or posixpath.normpath(name) != name or name.startswith("../"):
                    failures.append(f"Invalid package part name: {name}")
            if not parts:
                failures.append("Empty Visio package.")
            bad = package.testzip()
            if bad:
                failures.append(f"Damaged ZIP member: {bad}")
            xml = {}
            for name in sorted(parts):
                if name.endswith((".xml", ".rels")):
                    try:
                        xml[name] = ET.fromstring(package.read(name))
                    except ET.ParseError as exc:
                        failures.append(f"Invalid XML: {name}: {exc}")

            types = xml.get("[Content_Types].xml")
            overrides = {}
            if types is None or types.tag != CT + "Types":
                failures.append("Missing or invalid content types part.")
            else:
                for item in types.findall(CT + "Override"):
                    name = unquote(item.get("PartName", ""))
                    if name in overrides or not item.get("ContentType"):
                        failures.append(f"Invalid or duplicate content type: {name}")
                    overrides[name] = item.get("ContentType")
                    if not name.startswith("/") or name[1:] not in parts:
                        failures.append(f"Missing content type part: {name}")

            # Validate relationships independently of their physical filenames.
            rels = {}
            for name in sorted(p for p in parts if p.endswith(".rels")):
                root = xml.get(name)
                if root is None:
                    continue
                if root.tag != REL + "Relationships":
                    failures.append(f"Invalid relationships root: {name}")
                    continue
                if name == "_rels/.rels":
                    source = ""
                else:
                    directory, filename = posixpath.split(name)
                    if posixpath.basename(directory) != "_rels":
                        failures.append(f"Invalid relationships location: {name}")
                        continue
                    source = posixpath.join(posixpath.dirname(directory), filename[:-5])
                    if source not in parts:
                        failures.append(f"Missing relationship source: {source}")
                mapping = {}
                for rel in root.findall(REL + "Relationship"):
                    rid, kind, target = (rel.get(k, "") for k in ("Id", "Type", "Target"))
                    if not rid or not kind or not target or rid in mapping:
                        failures.append(f"Invalid or duplicate relationship in {name}: {rid}")
                        continue
                    if rel.get("TargetMode") == "External":
                        mapping[rid] = (kind, None)
                        continue
                    try:
                        resolved = _target(source, target)
                    except ValueError:
                        failures.append(f"Invalid relationship target in {name}: {target}")
                        continue
                    mapping[rid] = (kind, resolved)
                    if resolved not in parts:
                        failures.append(f"Missing relationship target in {name}: {resolved}")
                rels[source] = mapping

            def follow(source, kind, rid=None):
                matches = [target for key, (typ, target) in rels.get(source, {}).items()
                           if typ == VREL + kind and (rid is None or key == rid)]
                if len(matches) != 1 or matches[0] is None:
                    failures.append(f"Missing or ambiguous {kind} relationship: {source or '/'}")
                    return None
                return matches[0]

            def root_is(part, tag):
                root = xml.get(part)
                if root is None or root.tag != VIS + tag:
                    failures.append(f"Missing or invalid {tag} part: {part}")
                    return None
                expected = {"VisioDocument": "drawing.main", "Pages": "pages", "PageContents": "page"}[tag]
                if overrides.get("/" + part) != f"application/vnd.ms-visio.{expected}+xml":
                    failures.append(f"Invalid content type for {tag}: {part}")
                return root

            document = follow("", "document")
            if document and root_is(document, "VisioDocument") is not None:
                index = follow(document, "pages")
                index_root = root_is(index, "Pages") if index else None
                if index_root is not None:
                    entries = index_root.findall(VIS + "Page")
                    if not entries:
                        failures.append("No pages listed in Visio page index.")
                    seen = set()
                    for entry in entries:
                        try:
                            rid = page_relationship_id(entry)
                        except ValueError as exc:
                            failures.append(str(exc))
                            continue
                        page = follow(index, "page", rid)
                        if not page:
                            continue
                        if page in seen:
                            failures.append(f"Repeated page target: {page}")
                            continue
                        seen.add(page)
                        root = root_is(page, "PageContents")
                        if root is not None:
                            pages += 1
                            if not any(True for _ in root.iter(VIS + "Shape")):
                                failures.append(f"Empty drawing page: {page}")
    except (OSError, BadZipFile, RuntimeError, ValueError, LookupError) as exc:
        failures.append(f"Cannot inspect Visio package: {exc}")
    return failures, unverified, f"VSDX structure: {pages} linked page(s)"


if __name__ == "__main__":
    import argparse
    from pathlib import Path

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("drawings", type=Path, nargs="+")
    failed = False
    for drawing in parser.parse_args().drawings:
        errors, notes, summary = inspect_vsdx(drawing)
        print(f"{drawing.name}: {summary}")
        for message in errors:
            print(f"  ERROR: {message}")
        for message in notes:
            print(f"  NOTE: {message}")
        failed |= bool(errors)
    raise SystemExit(int(failed))
