"""Check protected PowerPoint slides and their presentation dependencies."""
import hashlib
import json
from zipfile import ZipFile

from lxml import etree
from PIL import Image, ImageChops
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
    settings = {}
    for tag in ("sldSz", "notesSz", "defaultTextStyle", "embeddedFontLst", "showPr"):
        node = prs._element.find(qn("p:" + tag))
        if node is not None:
            settings[tag] = etree.tostring(node, method="c14n", exclusive=True)
    rels = []
    for rel in prs.part.rels.values():
        if not rel.is_external and rel.reltype.rsplit("/", 1)[-1] in {
            "tableStyles", "presProps", "theme", "font"
        }:
            rels.append((rel.rId, rel.reltype, rel.target_ref))
            part_snapshot(rel.target_part, package, settings)
    settings['presentation relationships'] = tuple(sorted(rels))
    return settings


def load_render_manifest(folder, deck, count):
    data = json.loads((folder / "render_manifest.json").read_text(encoding="utf-8"))
    if data.get("sha256") != hashlib.sha256(deck.read_bytes()).hexdigest():
        raise ValueError(f"Stale render manifest: {folder}")
    images = [f"slide-{i:03d}.png" for i in range(1, count + 1)]
    if (data.get("images") != images or data.get("rendered_slides") != count
            or data.get("expected_slides") != count or not data.get("renderer")):
        raise ValueError(f"Incomplete render manifest: {folder}")
    return data["renderer"]


def diff_keys(before, after):
    return sorted(key for key in before.keys() | after.keys() if before.get(key) != after.get(key))


def check_preservation(old, new, allowed, *, mapping=None, added=None, renders=None):
    baseline, revised = Presentation(old), Presentation(new)
    # Access the relationship list directly. Presentation.slides renames slide parts in memory.
    before_ids = list(baseline._element.get_or_add_sldIdLst())
    after_ids = list(revised._element.get_or_add_sldIdLst())
    before_count, after_count = len(before_ids), len(after_ids)
    before_pages, after_pages = set(range(1, before_count + 1)), set(range(1, after_count + 1))
    added = added or set()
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
                    if ImageChops.difference(im1.convert("RGB"), im2.convert("RGB")).getbbox():
                        changes.append("rendered pixels")
            if changes:
                issues.append({"baseline_page": a, "revised_page": b, "changed_parts": changes})
    return {"protected_pages": mapping, "allowed_baseline_pages": sorted(allowed),
            "allowed_new_pages": sorted(added), "renders_compared": bool(renders),
            "issues": issues, "passed": not issues}
