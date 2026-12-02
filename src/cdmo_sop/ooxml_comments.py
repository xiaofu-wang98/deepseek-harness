"""Append classic Word comments while retaining existing comments and relationships."""
from datetime import datetime, timezone

from lxml import etree as ET

from .source_parser import CT, PR, R, W, w


class Comments:
    def __init__(self, existing, relationships, types, target="comments.xml"):
        self.root = existing if existing is not None else ET.Element(w("comments"), nsmap={"w": W})
        self.relationships = relationships
        self.types = types
        self.target = target
        self.count = 0
        self.next_id = 1 + max((int(c.get(w("id"))) for c in self.root.findall(w("comment"))), default=-1)

    def add(self, paragraph, first, last, text):
        if first.getparent() is not paragraph or last.getparent() is not paragraph:
            raise ValueError("A Word comment must anchor to runs in its target paragraph")
        ident = str(self.next_id)
        self.next_id += 1
        self.count += 1
        date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        comment = ET.SubElement(self.root, w("comment"), {w("id"): ident, w("author"): "CDMO-SOP-AI",
                                                         w("initials"): "AI", w("date"): date})
        entry = ET.SubElement(comment, w("p"))
        run = ET.SubElement(entry, w("r"))
        ET.SubElement(run, w("t")).text = text
        first.addprevious(ET.Element(w("commentRangeStart"), {w("id"): ident}))
        end = ET.Element(w("commentRangeEnd"), {w("id"): ident})
        last.addnext(end)
        reference = ET.Element(w("r"))
        ET.SubElement(reference, w("commentReference"), {w("id"): ident})
        end.addnext(reference)

    def register(self, part):
        if not self.count:
            return
        if not any(rel.get("Type") == R + "/comments" for rel in self.relationships):
            ids = {rel.get("Id") for rel in self.relationships}
            number = 1
            while f"rId{number}" in ids:
                number += 1
            ET.SubElement(self.relationships, f"{{{PR}}}Relationship", Id=f"rId{number}",
                          Type=R + "/comments", Target=self.target)
        if not any(t.get("PartName") == "/" + part for t in self.types):
            ET.SubElement(self.types, f"{{{CT}}}Override", PartName="/" + part,
                          ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")
