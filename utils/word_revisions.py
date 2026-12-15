"""Native Word text revisions and the proposed reading view for checks and PDF."""

from copy import deepcopy
from datetime import datetime, timezone
from itertools import count
from os.path import commonprefix

from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def proposed_view(root):
    """Expand inline revisions in a disposable copy. Leave structural revisions alone."""
    changed = False
    for node in root.xpath(".//w:p/w:del | .//w:p/w:ins | .//w:hyperlink/w:del | .//w:hyperlink/w:ins"):
        if node.tag == qn("w:ins"):
            for child in list(node):
                node.addprevious(child)
        node.getparent().remove(node)
        changed = True
    return changed


class Revisions:
    def __init__(self, doc, author):
        self.author = author
        self.date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        ids = doc.element.xpath(".//@w:id")
        self.ids = count(1 + max((int(i) for i in ids if i.isdecimal()), default=0))
        self.originals = {}
        self.insertions = []

    def _mark(self, tag):
        return OxmlElement("w:" + tag, attrs={qn("w:id"): str(next(self.ids)),
                                             qn("w:author"): self.author, qn("w:date"): self.date})

    def capture(self, paragraph):
        p = paragraph._p
        if p.xpath("./w:hyperlink | .//w:ins | .//w:del"):
            raise ValueError("Choose plain text without existing revisions or links for tracking.")
        if p not in self.originals:
            self.originals[p] = {run: run.text for run in p.r_lst}

    def _rewrite(self, run, old):
        new = run.text
        if old == new:
            return
        if any(child.tag not in (qn("w:t"), qn("w:rPr")) for child in run):
            raise ValueError("A changed run contains an object or field. Choose a plain text run.")
        prefix = len(commonprefix([old, new]))
        suffix = len(commonprefix([old[prefix:][::-1], new[prefix:][::-1]]))
        pieces = [(None, old[:prefix]), ("del", old[prefix:len(old)-suffix]),
                  ("ins", new[prefix:len(new)-suffix]), (None, new[len(new)-suffix:])]
        for kind, text in pieces:
            if not text:
                continue
            piece = deepcopy(run)
            piece.text = text
            if kind is None:
                run.addprevious(piece)
            else:
                if kind == "del":
                    for node in piece.findall(qn("w:t")):
                        node.tag = qn("w:delText")
                mark = self._mark(kind)
                mark.append(piece)
                run.addprevious(mark)
        run.getparent().remove(run)

    def finish(self, doc):
        for p, original in self.originals.items():
            for run in p.r_lst:
                self._rewrite(run, original.get(run, ""))
        for paragraph in self.insertions:
            p = paragraph._p
            props = p.get_or_add_pPr()
            rpr = props.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                props.insert_element_before(rpr, "w:sectPr", "w:pPrChange")
            rpr.append(self._mark("ins"))
            for run in p.r_lst:
                mark = self._mark("ins")
                run.addprevious(mark)
                mark.append(run)
        settings = doc.settings.element
        enabled = settings.find(qn("w:trackRevisions"))
        if enabled is None:
            enabled = OxmlElement("w:trackRevisions")
            settings.insert_element_before(enabled, "w:doNotTrackMoves", "w:doNotTrackFormatting",
                                           "w:defaultTabStop", "w:compat", "w:rsids")
        enabled.set(qn("w:val"), "true")
