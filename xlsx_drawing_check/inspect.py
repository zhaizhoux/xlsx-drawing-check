"""Follow worksheet drawing relationships in Transitional Office Open XML packages."""

import hashlib
import posixpath
from collections import Counter
from dataclasses import dataclass
from zipfile import ZipFile

from defusedxml import ElementTree as ET

SCHEMA = "http://schemas.openxmlformats.org/"
REL = SCHEMA + "officeDocument/2006/relationships/"
RID = "{" + REL[:-1] + "}"
PKG = "{" + SCHEMA + "package/2006/relationships}"
S = "{" + SCHEMA + "spreadsheetml/2006/main}"
X = "{" + SCHEMA + "drawingml/2006/spreadsheetDrawing}"
A = "{" + SCHEMA + "drawingml/2006/main}"
C = "{" + SCHEMA + "drawingml/2006/chart}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
SHAPES = {
    X + "sp": ("shape", "nvSpPr"),
    X + "cxnSp": ("connector", "nvCxnSpPr"),
    X + "grpSp": ("group", "nvGrpSpPr"),
}
GRAPHICS = {*SHAPES, X + "pic", X + "graphicFrame"}
ANCHORS = {X + tag for tag in ("oneCellAnchor", "twoCellAnchor", "absoluteAnchor")}


@dataclass(frozen=True, order=True)
class Item:
    sheet: str
    kind: str
    identity: str


class Package:
    def __init__(self, archive):
        self.archive = archive
        names = archive.namelist()
        if len(names) > 50_000 or len(names) != len(set(names)):
            raise ValueError("too many or duplicate ZIP members")
        self.remaining = 512 * 1024**2
        self.image_ids = {}

    def stream(self, part, limit):
        try:
            info = self.archive.getinfo(part)
        except KeyError:
            raise ValueError(f"missing package part {part!r}") from None
        if info.file_size > min(limit * 1024**2, self.remaining):
            raise ValueError(f"inspection size limit exceeded at {part!r}")
        self.remaining -= info.file_size
        return self.archive.open(info)

    def xml(self, part, expected):
        with self.stream(part, 16) as file:
            root = ET.parse(file, forbid_dtd=True).getroot()
        if root.tag != expected:
            raise ValueError(f"unexpected XML root in {part!r}")
        return root

    def relations(self, owner):
        directory, name = posixpath.split(owner)
        path = posixpath.join(directory, "_rels", name + ".rels")
        rels = {}
        for node in self.xml(path, PKG + "Relationships").findall(PKG + "Relationship"):
            ident = node.get("Id")
            if not ident or ident in rels:
                raise ValueError(f"missing or duplicate relationship id in {path!r}")
            rels[ident] = (node.get("Type"), node.get("Target"), node.get("TargetMode", "Internal"))
        return rels

    def picture_id(self, path):
        if path not in self.image_ids:
            with self.stream(path, 64) as file:
                self.image_ids[path] = hashlib.file_digest(file, "sha256").hexdigest()
        return self.image_ids[path]


def _target(owner, relation, kind):
    if not relation or relation[0] != REL + kind or relation[2] != "Internal":
        raise ValueError(f"missing or unsupported {kind} relationship in {owner!r}")
    target = relation[1]
    if (
        not target
        or any(char in target for char in ("\\", "?", "#", ":"))
        or target.startswith("//")
    ):
        raise ValueError(f"unsupported {kind} target in {owner!r}")
    base = "" if target.startswith("/") else posixpath.dirname(owner)
    part = posixpath.normpath(posixpath.join(base, target.lstrip("/")))
    if part in (".", "..") or part.startswith("../"):
        raise ValueError("package relationship outside archive")
    return part


def _drawing_ids(package, sheet):
    ids = []
    depth = 0
    with package.stream(sheet, 128) as file:
        for event, node in ET.iterparse(file, events=("start", "end"), forbid_dtd=True):
            if event == "start":
                depth += 1
                if depth == 1 and node.tag != S + "worksheet":
                    raise ValueError(f"unsupported worksheet in {sheet!r}")
                if node.tag == S + "drawing":
                    if depth != 2:
                        raise ValueError("unsupported nested worksheet drawing")
                    ids.append(node.get(RID + "id"))
            else:
                node.clear()
                depth -= 1
    return ids


def _inventory_drawing(package, path, sheet, items):
    tree = package.xml(path, X + "wsDr")
    if tree.find(".//" + MC + "AlternateContent") is not None:
        raise ValueError("drawing contains unsupported AlternateContent")
    rels = None
    for anchor in tree:
        if anchor.tag not in ANCHORS:
            if anchor.tag == X + "extLst":
                continue
            raise ValueError("unsupported drawing anchor")
        objects = [obj for obj in anchor if obj.tag in GRAPHICS]
        if len(objects) != 1:
            raise ValueError("unrecognized or ambiguous anchored drawing")
        while objects:
            obj = objects.pop()
            if obj.tag in SHAPES:
                kind, nv = SHAPES[obj.tag]
                props = obj.find(X + nv + "/" + X + "cNvPr")
                if props is None or props.get("name") is None:
                    raise ValueError("shape is missing its DrawingML name")
                identity = props.get("name")
                if kind == "group":
                    for child in obj:
                        if child.tag in GRAPHICS:
                            objects.append(child)
                        elif child.tag not in {X + "nvGrpSpPr", X + "grpSpPr", X + "extLst"}:
                            raise ValueError("unsupported group drawing")
            else:
                if rels is None:
                    rels = package.relations(path)
                if obj.tag == X + "pic":
                    ref = obj.find(X + "blipFill/" + A + "blip")
                    if ref is None or ref.get(RID + "link"):
                        raise ValueError("only embedded worksheet pictures are supported")
                    media = _target(path, rels.get(ref.get(RID + "embed")), "image")
                    kind, identity = "picture", package.picture_id(media)
                else:
                    chart = obj.find(A + "graphic/" + A + "graphicData/" + C + "chart")
                    if chart is None:
                        raise ValueError("unsupported graphic frame (expected a standard chart)")
                    chart_path = _target(path, rels.get(chart.get(RID + "id")), "chart")
                    package.xml(chart_path, C + "chartSpace")
                    kind, identity = "chart", ""
            items[Item(sheet, kind, identity)] += 1


def inventory(path):
    """Return a multiset of drawing items, keyed by sheet and documented identity."""
    with ZipFile(path) as archive:
        pkg = Package(archive)
        main = [r for r in pkg.relations("").values() if r[0] == REL + "officeDocument"]
        if len(main) != 1:
            raise ValueError("expected one Transitional Office document relationship")
        workbook = _target("", main[0], "officeDocument")
        sheets = pkg.xml(workbook, S + "workbook").find(S + "sheets")
        if sheets is None or not len(sheets):
            raise ValueError("workbook has no sheets")
        rels = pkg.relations(workbook)
        names = set()
        items = Counter()
        for sheet in sheets.findall(S + "sheet"):
            name = sheet.get("name")
            if not name or name.casefold() in names:
                raise ValueError("missing or duplicate sheet name")
            names.add(name.casefold())
            relation = rels.get(sheet.get(RID + "id"))
            if relation and relation[0] in {REL + t for t in ("chartsheet", "dialogsheet")}:
                continue
            part = _target(workbook, relation, "worksheet")
            ids = _drawing_ids(pkg, part)
            if ids:
                drawing_rels = pkg.relations(part)
                for ident in ids:
                    drawing = _target(part, drawing_rels.get(ident), "drawing")
                    _inventory_drawing(pkg, drawing, name, items)
        return items


def compare(before, after, control=None):
    """Find missing items and optionally split their counts against a no-edit control."""
    rows = []
    for key, missing in sorted((before - after).items()):
        row = {
            "sheet": key.sheet,
            "kind": key.kind,
            "identity": key.identity,
            "before": before[key],
            "after": after[key],
        }
        if control is not None:
            overlap = min(missing, max(0, before[key] - control[key]))
            row.update(also_missing_in_control=overlap, only_missing_in_edit=missing - overlap)
        rows.append(row)
    return {
        "before": before.total(),
        "after": after.total(),
        "matched": (before & after).total(),
        "missing": rows,
    }
