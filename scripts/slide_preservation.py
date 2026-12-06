"""Check protected PowerPoint slides and their presentation dependencies."""
import hashlib
import json
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn


def page_set(value):
    pages = [int(p) for p in value.split(",")]
    if any(p < 1 for p in pages) or len(set(pages)) != len(pages):
        raise ValueError("Pages must be positive and unique")
    return set(pages)


def page_map(value):
    pairs = [tuple(map(int, pair.split(":"))) for pair in value.split(",")] if value else []
    if any(len(pair) != 2 or min(pair) < 1 for pair in pairs):
        raise ValueError("Page mapping must use positive OLD:NEW pairs")
    mapping = dict(pairs)
    if len(mapping) != len(pairs) or len(set(mapping.values())) != len(pairs):
        raise ValueError("Page mapping must be one-to-one")
    return mapping


def part_snapshot(part, package, seen, *, skip_siblings=False):
    """Read original package bytes, following internal relationships once per root."""
    name = str(part.partname).lstrip("/")
    if name in seen:
        return
    seen[name] = hashlib.sha256(package.read(name)).hexdigest(), part.content_type
    rels = []
    for rel in part.rels.values():
        kind = rel.reltype.rsplit("/", 1)[-1]
        rels.append((rel.rId, rel.reltype, rel.is_external, rel.target_ref))
        # Preserve slide links and notes back-references as links. Their target pages have their own scope.
        if not rel.is_external and kind != 'slide' and not (skip_siblings and kind == 'slideLayout'):
            part_snapshot(rel.target_part, package, seen,
                          skip_siblings=kind in ("slideMaster", "notesMaster"))
    seen[name + "#relationships"] = tuple(sorted(rels))


def presentation_snapshot(prs, package):
    # Page and master lists can grow when an authorized page is inserted. The
    # protected-page closures below check the masters actually used by those
    # pages. All remaining presentation settings (including root attributes and
    # extensions) are shared and must not silently change.
    settings_xml = deepcopy(prs._element)
    for tag in ("sldIdLst", "sldMasterIdLst", "notesMasterIdLst"):
        for node in settings_xml.findall(qn("p:" + tag)):
            settings_xml.remove(node)
    settings = {"presentation settings": etree.tostring(settings_xml, method="c14n", exclusive=True)}
    rels = []
    for rel in prs.part.rels.values():
        if rel.reltype.rsplit("/", 1)[-1] in {"slide", "slideMaster", "notesMaster"}:
            continue
        rels.append((rel.rId, rel.reltype, rel.is_external, rel.target_ref))
        if not rel.is_external:
            part_snapshot(rel.target_part, package, settings)
    settings['presentation relationships'] = tuple(sorted(rels))
    # Ordinary save metadata and a thumbnail can legitimately change with an
    # allowed edit. Other package-level dependencies, e.g. custom properties,
    # can feed document fields and are part of the shared content contract.
    root_rels = []
    for rel in prs.part.package._rels.values():
        if rel.reltype.rsplit("/", 1)[-1] in {
                "officeDocument", "core-properties", "extended-properties", "thumbnail"}:
            continue
        root_rels.append((rel.rId, rel.reltype, rel.is_external, rel.target_ref))
        if not rel.is_external:
            part_snapshot(rel.target_part, package, settings)
    settings['package relationships'] = tuple(sorted(root_rels))
    return settings


def load_render_manifest(folder, deck, count):
    data = json.loads((folder / "render_manifest.json").read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError(f"Invalid render manifest: {folder}")
    if data.get("sha256") != hashlib.sha256(deck.read_bytes()).hexdigest():
        raise ValueError(f"Stale render manifest: {folder}")
    images = [f"slide-{i:03d}.png" for i in range(1, count + 1)]
    if (data.get("images") != images or data.get("rendered_slides") != count
            or data.get("expected_slides") != count or not isinstance(data.get("renderer"), str)
            or not data["renderer"].strip()):
        raise ValueError(f"Incomplete render manifest: {folder}")
    for name in images:
        try:
            with Image.open(folder / name) as rendered:
                rendered.verify()
        except (OSError, ValueError) as exc:
            raise ValueError(f"Missing or unreadable rendered page: {folder / name}") from exc
    return data["renderer"]


def diff_keys(before, after):
    return sorted(key for key in before.keys() | after.keys() if before.get(key) != after.get(key))


def check_preservation(old, new, allowed, *, mapping=None, added=None, renders=None):
    old, new = Path(old), Path(new)
    if not isinstance(allowed, (set, frozenset)) or any(type(page) is not int or page < 1 for page in allowed):
        raise ValueError("Allowed baseline pages must be a set of positive integers")
    if added is None:
        added = set()
    if not isinstance(added, (set, frozenset)) or any(type(page) is not int or page < 1 for page in added):
        raise ValueError("Allowed new pages must be a set of positive integers")
    if mapping is not None and (not isinstance(mapping, dict) or any(
            type(a) is not int or type(b) is not int or min(a, b) < 1 for a, b in mapping.items())):
        raise ValueError("Page mapping must use positive integer OLD:NEW pairs")
    if renders is not None:
        if not isinstance(renders, (tuple, list)) or len(renders) != 2:
            raise ValueError("Provide both baseline and revised render directories")
        renders = tuple(Path(folder) for folder in renders)
    baseline, revised = Presentation(old), Presentation(new)
    # Access the relationship list directly. Presentation.slides renames slide parts in memory.
    before_ids = list(baseline._element.get_or_add_sldIdLst())
    after_ids = list(revised._element.get_or_add_sldIdLst())
    before_count, after_count = len(before_ids), len(after_ids)
    before_pages, after_pages = set(range(1, before_count + 1)), set(range(1, after_count + 1))
    if not allowed <= before_pages or not added <= after_pages:
        raise ValueError("Allowed pages exceed the corresponding deck's slide count")
    protected = before_pages - allowed
    default_mapping = mapping is None
    if default_mapping:
        if before_count != after_count or added:
            raise ValueError("Slide insertion or deletion requires an explicit protected-page mapping")
        mapping = {page: page for page in protected}
    if (set(mapping) != protected or not set(mapping.values()) <= after_pages
            or len(set(mapping.values())) != len(mapping) or added.intersection(mapping.values())):
        raise ValueError("Map every protected baseline page to a distinct revised page outside the added pages")
    if len(after_pages - set(mapping.values()) - added) > len(allowed):
        raise ValueError("Declare inserted revised pages with --allowed-new-pages")
    issues = []
    if renders:
        render_old, render_new = renders
        if load_render_manifest(render_old, old, before_count) != load_render_manifest(render_new, new, after_count):
            raise ValueError("Protected-page pixel comparison requires the same renderer")
    with ZipFile(old) as old_zip, ZipFile(new) as new_zip:
        if protected:
            changed = diff_keys(presentation_snapshot(baseline, old_zip), presentation_snapshot(revised, new_zip))
            if changed:
                issues.append({"scope": "presentation", "changed_parts": changed})
        for a, b in sorted(mapping.items()):
            old_ref, new_ref = before_ids[a - 1], after_ids[b - 1]
            old_parts, new_parts = {}, {}
            part_snapshot(baseline.part.related_part(old_ref.rId), old_zip, old_parts)
            part_snapshot(revised.part.related_part(new_ref.rId), new_zip, new_parts)
            changes = diff_keys(old_parts, new_parts)
            if old_ref.id != new_ref.id and default_mapping:
                changes.append("slide ID")
            if renders:
                with Image.open(render_old / f"slide-{a:03d}.png") as im1, Image.open(render_new / f"slide-{b:03d}.png") as im2:
                    if im1.size != im2.size:
                        raise ValueError("Protected-page pixel comparison requires the same image dimensions")
                    if im1.convert("RGBA").tobytes() != im2.convert("RGBA").tobytes():
                        changes.append("rendered pixels")
            if changes:
                issues.append({"baseline_page": a, "revised_page": b, "changed_parts": changes})
    return {"protected_pages": mapping, "allowed_baseline_pages": sorted(allowed),
            "allowed_new_pages": sorted(added), "renders_compared": bool(renders),
            "issues": issues, "passed": not issues}
