"""LibreOffice side: accepts edit requests from Claude Code over a private unix socket.

Every request runs on LibreOffice's main thread, and every edit is a single undo step.
"""
import difflib
import hashlib
import json
import os
import re
import shutil
import signal
import socket
import subprocess
import tempfile
import threading
import traceback
import urllib.request

import uno
import unohelper
from com.sun.star.awt import (
    XActionListener, XCallback, XKeyListener, XTopWindowListener, XWindowListener)
from com.sun.star.lang import IllegalArgumentException
from com.sun.star.task import XInteractionHandler, XJob, XJobExecutor
from com.sun.star.document import XUndoAction
from com.sun.star.ucb import XCommandEnvironment

SOCKET = os.environ.get("LIBRE_CODE_SOCKET") or os.path.expanduser(
    "~/.local/share/libre-code/office.sock")
DATA = os.path.dirname(SOCKET)
EXTENSION = "org.librecode.extension"
REPO = "https://github.com/BooperFlow/libre-code"
TIMEOUT = 60
PARAGRAPH_BREAK = 0


class ToolError(Exception):
    """A problem Claude can act on; only its message is returned."""


# ---------- documents and addressing ----------

def items(container):
    e = container.createEnumeration()
    while e.hasMoreElements():
        yield e.nextElement()


KINDS = {
    "text document": "com.sun.star.text.TextDocument",
    "spreadsheet": "com.sun.star.sheet.SpreadsheetDocument",
    "presentation": "com.sun.star.presentation.PresentationDocument",
}


def kind(comp):
    if hasattr(comp, "supportsService"):
        for name, service in KINDS.items():
            if comp.supportsService(service):
                return name
    return None


def open_docs(desktop):
    return [c for c in items(desktop.Components) if kind(c)]


def get_doc(desktop, args, edit=False, only=None):
    docs = open_docs(desktop)
    if not docs:
        raise ToolError("No document is open in LibreOffice.")
    wanted = args.get("document")
    if wanted:
        found = [d for d in docs if wanted in (d.Title, d.URL, d.RuntimeUID)]
        if len(found) != 1:
            raise ToolError("%d open documents match %r. Open: %s" % (
                len(found), wanted, ", ".join(d.URL or d.Title for d in docs)))
        doc = found[0]
    else:
        doc = desktop.getCurrentComponent()
        if not kind(doc):
            if len(docs) > 1:
                raise ToolError("Several documents are open; pass `document`: "
                                + ", ".join(d.URL or d.Title for d in docs))
            doc = docs[0]
    if only and kind(doc) not in only:
        raise ToolError("%s is a %s; this tool needs a %s." % (
            doc.Title, kind(doc), " or ".join(only)))
    if edit and doc.isReadonly():
        raise ToolError("%s is open read-only." % doc.Title)
    return doc


def is_table(block):
    return block.supportsService("com.sun.star.text.TextTable")


class Entry:
    """A paragraph or table cell. `text` leaves out tracked deletions; `raw` maps its
    characters to positions in the full text, which still contains them."""

    def __init__(self, name, rng, runs, block, table=None):
        self.name, self.rng, self.block, self.table = name, rng, block, table
        self.text, self.raw, pos = "", [], 0
        for text, deleted in runs:
            if not deleted:
                self.text += text
                self.raw.extend(range(pos, pos + len(text)))
            pos += len(text)
        self.gone = pos > 0 and not self.text  # entirely a tracked deletion
        self.id = "%s:%s" % (name, hashlib.sha1(
            self.text.encode("utf-8", "replace")).hexdigest()[:4])

    def cursor(self, a, b):
        """Cursor over characters a..b of `text`."""
        if b > a:
            first, last = self.raw[a], self.raw[b - 1] + 1
        else:
            first = last = self.raw[a - 1] + 1 if a else 0
        return span(self.rng, first, last)


def runs(par, deleted):
    """Pieces of a paragraph as (text, is a tracked deletion), and the state at its end."""
    out = []
    for portion in items(par):
        if portion.TextPortionType != "Redline":
            out.append((portion.String, deleted))
        elif portion.RedlineType == "Delete":
            deleted = portion.IsStart
    return out, deleted


def shape_entries(shape, name, slide):
    if hasattr(shape, "getCount"):  # a group
        for i in range(shape.getCount()):
            yield from shape_entries(shape.getByIndex(i), "%s.%d" % (name, i + 1), slide)
    elif shape.supportsService("com.sun.star.drawing.TableShape"):
        grid = shape.Model
        for r in range(grid.RowCount):
            for c in range(grid.ColumnCount):
                cell = grid.getCellByPosition(c, r)
                yield Entry("%s!r%dc%d" % (name, r + 1, c + 1), cell,
                            [(cell.String, False)], slide)
    elif hasattr(shape, "getString"):
        yield Entry(name, shape, [(shape.String, False)], slide)


def slide_entries(page, n):
    out = []
    for i in range(page.getCount()):
        out += shape_entries(page.getByIndex(i), "s%d.%d" % (n, i + 1), n)
    notes = page.getNotesPage()
    for i in range(notes.getCount()):
        shape = notes.getByIndex(i)
        if shape.ShapeType == "com.sun.star.presentation.NotesShape":
            out.append(Entry("notes%d" % n, shape, [(shape.String, False)], n))
    return out


def slides(doc):
    """(page, entry standing for the whole slide, entries of its texts)"""
    out = []
    for i in range(doc.DrawPages.getCount()):
        page = doc.DrawPages.getByIndex(i)
        entries = slide_entries(page, i + 1)
        whole = Entry("slide%d" % (i + 1), page, [("\n".join(e.text for e in entries), False)], i + 1)
        out.append((page, whole, entries))
    return out


def snapshot(doc):
    """Every paragraph and table cell of a text document, or every text of a presentation."""
    if kind(doc) == "presentation":
        return [e for _, _, entries in slides(doc) for e in entries]
    tracked = doc.getRedlines().createEnumeration().hasMoreElements()
    out, deleted = [], False
    for n, block in enumerate(items(doc.Text), 1):
        if is_table(block):
            for cell_name in block.getCellNames():
                cell = block.getCellByName(cell_name)
                pieces = [(cell.String, False)]
                if tracked:
                    pieces, cell_deleted = [], False
                    for par in items(cell):
                        if is_table(par):  # nested table: leave this cell as plain text
                            pieces = [(cell.String, False)]
                            break
                        if pieces:
                            pieces.append(("\n", cell_deleted))
                        more, cell_deleted = runs(par, cell_deleted)
                        pieces += more
                out.append(Entry("%s!%s" % (block.Name, cell_name), cell, pieces, n, block.Name))
        else:
            pieces = [(block.String, False)]
            if tracked:
                pieces, deleted = runs(block, deleted)
            out.append(Entry(str(n), block, pieces, n))
    return out


def resolve(doc, ids):
    """Turn ids from read_document into live entries, refusing stale ones."""
    known = {e.id: e for e in snapshot(doc)}
    for ident in ids:
        if ident not in known:
            raise ToolError("Id %r is stale or unknown: the document has changed. "
                            "Nothing was edited; read it again." % ident)
    return [known[i] for i in ids]


# ---------- text editing that keeps formatting ----------

def prefix(text, start, length):
    """Cursor covering exactly `length` characters from `start`.

    Fields and footnotes take one cursor step but any number of characters.
    """
    cur = text.createTextCursorByRange(start)
    left = length
    while left > 0:
        step = min(left, 30000)
        if not cur.goRight(step, True):
            break
        left -= step
    while len(cur.String) > length and cur.goLeft(1, True):
        pass
    while len(cur.String) < length and cur.goRight(1, True):
        pass
    if len(cur.String) != length:
        raise ToolError("The edit would cut through a field. Nothing was edited; "
                        "leave that field's text as it is.")
    return cur


def span(rng, a, b):
    """Cursor over characters a..b of a range's full text."""
    text, start = rng.getText(), rng.getStart()
    cur = text.createTextCursorByRange(prefix(text, start, a).getEnd())
    if b > a:
        cur.gotoRange(prefix(text, start, b).getEnd(), True)
    return cur


def changes(old, new):
    """Word-level changes as (start, end, replacement)."""
    a, b = (re.findall(r"\w+|\s+|[^\w\s]", s) for s in (old, new))
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    if sm.ratio() < 0.5:  # a rewrite: one clean replacement, not confetti
        return [(0, len(old), new)] if old != new else []
    pos = [0]
    for token in a:
        pos.append(pos[-1] + len(token))
    return [(pos[i1], pos[i2], "".join(b[j1:j2]))
            for op, i1, i2, j1, j2 in sm.get_opcodes() if op != "equal"]


def plan(old, new, cursor):
    """List of (cursor, replacement). Touches nothing, so a refusal leaves no half-edit."""
    out = []
    for a, b, repl in changes(old, new):
        cur = cursor(a, b)
        if b > a:
            in_slide = not hasattr(cur, "createEnumeration")
            for par in items(cur.getText() if in_slide else cur):
                for portion in items(par):
                    if in_slide and portion.String not in cur.String:
                        continue
                    what = portion.TextPortionType
                    if what in ("TextField", "Footnote", "Frame", "ContentControl"):
                        raise ToolError(
                            "The text being replaced (%r) contains a %s that would be lost. "
                            "Nothing was edited; change the text around it."
                            % (cur.String[:80], what))
        out.append((cur, repl))
    return out


def apply(planned):
    for cur, repl in reversed(planned):  # cursors in slides do not follow earlier edits
        if cur.isCollapsed():
            cur.getText().insertString(cur, repl, False)
        else:
            cur.setString(repl)


CHAR_PROPS = ("CharWeight", "CharPosture", "CharUnderline", "CharHeight", "CharFontName", "CharColor")


def capture(rng):
    """Text and formatting of a slide text, for undo."""
    pieces, pos = [], 0
    for par in items(rng):
        begin = pos
        for portion in items(par):
            end = pos + len(portion.String)
            pieces.append((pos, end, {n: portion.getPropertyValue(n) for n in CHAR_PROPS}))
            pos = end
        pieces.append((begin, pos, {"ParaAdjust": par.ParaAdjust}))
        pos += 1  # paragraph break
    return rng.getString(), pieces


def restore(rng, state):
    if capture(rng) == state:
        return
    text, pieces = state
    apply(plan(rng.getString(), text, lambda a, b: span(rng, a, b)))
    for a, b, props in pieces:
        cur = span(rng, a, b)
        for name, value in props.items():
            cur.setPropertyValue(name, value)


class SlideUndo(unohelper.Base, XUndoAction):
    """Impress does not record API edits, so they bring their own undo."""
    Title = "Claude Code"

    def __init__(self, undo, redo):
        self._undo, self._redo = undo, redo

    def undo(self):
        self._undo()

    def redo(self):
        self._redo()


class undo_step:
    """Makes everything inside it one Ctrl+Z. `entries`: the slide texts about to change."""

    def __init__(self, doc, entries=()):
        self.doc, self.manager = doc, doc.getUndoManager()
        self.entries = entries if kind(doc) == "presentation" else ()

    def __enter__(self):
        if self.entries:
            self.before = {e.name: capture(e.rng) for e in self.entries}
            self.manager.lock()
        else:
            self.manager.enterUndoContext("Claude Code")

    def __exit__(self, *exc):
        if not self.entries:
            self.manager.leaveUndoContext()
            return
        self.manager.unlock()
        doc, before = self.doc, self.before
        after = {e.name: capture(e.rng) for e in self.entries}

        def put(states):  # by name: redoing "add slides" creates new shape objects
            for e in snapshot(doc):
                if e.name in states:
                    restore(e.rng, states[e.name])
        self.manager.addUndoAction(SlideUndo(lambda: put(before), lambda: put(after)))


# ---------- tools ----------

def list_documents(desktop, args):
    current = desktop.getCurrentComponent()
    return "\n".join("%s (%s)%s%s%s" % (
        d.Title, kind(d), " <%s>" % d.URL if d.URL else " (never saved)",
        " [active]" if d == current else "", " [unsaved changes]" if d.isModified() else "")
        for d in open_docs(desktop)) or "No document is open."


def read_slides(doc, first, count):
    lines = ["%s: %d slides" % (doc.Title, doc.DrawPages.getCount())]
    for page, whole, entries in slides(doc)[first - 1:first - 1 + count]:
        lines.append("-- [%s] --" % whole.id)
        for e in entries:
            role = getattr(e.rng, "ShapeType", "cell").rpartition(".")[2]
            lines.append("[%s] {%s} %s" % (e.id, role, e.text))
    return "\n".join(lines)


def get_sheet(doc, args):
    name = args.get("sheet")
    if not name:
        return doc.CurrentController.ActiveSheet
    if not doc.Sheets.hasByName(name):
        raise ToolError("No sheet %r. Sheets: %s" % (name, ", ".join(doc.Sheets.ElementNames)))
    return doc.Sheets.getByName(name)


def get_range(sheet, name):
    try:
        return sheet.getCellRangeByName(name)
    except uno.getClass("com.sun.star.uno.RuntimeException"):
        raise ToolError("%r is not a cell range like A1:C5." % name)


def column(n):
    out = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def read_cells(sheet, rng, limit=5000):
    a = rng.RangeAddress
    width = a.EndColumn - a.StartColumn + 1
    height = a.EndRow - a.StartRow + 1
    shown = min(height, max(1, limit // width))
    lines = []
    for r in range(shown):
        row = []
        for c in range(min(width, limit)):
            cell = rng.getCellByPosition(c, r)
            formula = cell.Formula
            if formula:
                name = column(a.StartColumn + c) + str(a.StartRow + r + 1)
                row.append("%s: %s%s" % (name, cell.String, " {%s}" % formula
                                         if cell.Type.value == "FORMULA" else ""))
        if row:
            lines.append(" | ".join(row))
    if shown < height or width > limit:
        lines.append("(cut short: ask for a smaller `range`)")
    return "\n".join(lines) or "(empty)"


def read_spreadsheet(doc, args):
    sheet = get_sheet(doc, args)
    used = sheet.createCursor()
    used.gotoStartOfUsedArea(False)
    used.gotoEndOfUsedArea(True)
    rng = get_range(sheet, args["range"]) if args.get("range") else used
    return "%s: sheets %s. Sheet %s, used area %s\n%s" % (
        doc.Title, ", ".join(doc.Sheets.ElementNames), sheet.Name,
        used.AbsoluteName.rpartition(".")[2].replace("$", ""), read_cells(sheet, rng))


def read_document(desktop, args):
    doc = get_doc(desktop, args)
    if kind(doc) == "spreadsheet":
        return read_spreadsheet(doc, args)
    if kind(doc) == "presentation":
        return read_slides(doc, max(1, int(args.get("start", 1))), int(args.get("count", 200)))
    first, count = max(1, int(args.get("start", 1))), int(args.get("count", 200))
    entries = snapshot(doc)
    total = entries[-1].block
    lines, table = [], None
    for e in entries:
        if e.gone or not first <= e.block < first + count:
            continue
        if e.table != table:
            table = e.table
            lines.append("-- table %s --" % table if table else "-- end of table --")
        style = "Standard" if table else e.rng.ParaStyleName
        lines.append("[%s]%s %s" % (
            e.id, "" if style in ("Standard", "Text body") else " {%s}" % style, e.text))
    head = "%s: blocks %d-%d of %d%s" % (
        doc.Title, first, min(first + count - 1, total), total,
        ", track changes is ON" if doc.RecordChanges else "")
    return head + "\n" + "\n".join(lines)


def get_selection(desktop, args):
    doc = get_doc(desktop, args)
    sel = doc.getCurrentSelection()
    if kind(doc) == "spreadsheet":
        if hasattr(sel, "RangeAddress"):
            return "Selected %s\n%s" % (
                sel.AbsoluteName, read_cells(sel.Spreadsheet, sel, 500))
        return "Selected %s" % getattr(sel, "RangeAddressesAsString", "an object, not cells")
    if kind(doc) == "presentation":
        out = ["Current slide: %d" % doc.CurrentController.CurrentPage.Number]
        if hasattr(sel, "getCount"):
            chosen = [sel.getByIndex(i) for i in range(sel.getCount())]
            out += ["Selected [%s] %s" % (e.id, e.text) for e in snapshot(doc) if e.rng in chosen]
        elif hasattr(sel, "getString"):
            out.append("Selected text: " + sel.getString())
        return "\n".join(out)
    if sel is None or not sel.supportsService("com.sun.star.text.TextRanges"):
        return "No text is selected (a table, image or other object may be)."
    out = []
    for i in range(sel.getCount()):
        rng = sel.getByIndex(i)
        if not rng.String:
            continue
        ids, text, entries = [], rng.getText(), snapshot(doc)
        cell = getattr(rng, "Cell", None)
        if cell is not None:
            name = "%s!%s" % (rng.TextTable.Name, cell.CellName)
            ids = [e.id for e in entries if e.name == name]
        else:
            for e in entries:
                if e.table or e.gone:
                    continue
                try:  # compareRegionStarts(a, b) is 1 when a starts before b
                    if (text.compareRegionStarts(e.rng.getStart(), rng.getEnd()) >= 0
                            and text.compareRegionStarts(rng.getStart(), e.rng.getEnd()) >= 0):
                        ids.append(e.id)
                except IllegalArgumentException:
                    break  # selection is in a header, footnote or frame
        out.append("Selected in %s:\n%s" % (
            ", ".join("[%s]" % x for x in ids) or "a header, footnote or frame", rng.String))
    return "\n\n".join(out) or "Nothing is selected."


def is_deleted(doc, rng):
    """Whether a range lies inside a tracked deletion."""
    text = rng.getText()
    for red in items(doc.getRedlines()):
        if red.RedlineType == "Delete":
            try:
                if (text.compareRegionStarts(red.RedlineStart, rng.getStart()) >= 0
                        and text.compareRegionStarts(rng.getEnd(), red.RedlineEnd) >= 0):
                    return True
            except IllegalArgumentException:
                pass  # in another part of the document
    return False


def replace_in_slides(doc, args):
    old, new = args["old"], args["new"]
    entries = [e for e in snapshot(doc) if old in e.text]
    count = sum(e.text.count(old) for e in entries)
    if not count:
        raise ToolError("Text not found.")
    if count > 1 and not args.get("all"):
        raise ToolError("Found %d times. Give more context or set all=true." % count)
    planned = [p for e in entries for p in plan(e.text, e.text.replace(old, new), e.cursor)]
    with undo_step(doc, entries):
        apply(planned)
    return "Replaced %d occurrence(s) in %s." % (count, doc.Title)


def replace_text(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document", "presentation"))
    if not args["old"]:
        raise ToolError("`old` is empty.")
    if kind(doc) == "presentation":
        return replace_in_slides(doc, args)
    search = doc.createSearchDescriptor()
    search.SearchString = args["old"]
    search.SearchCaseSensitive = True
    found = doc.findAll(search)
    hits = [found.getByIndex(i) for i in range(found.getCount())]
    hits = [h for h in hits if not is_deleted(doc, h)]
    if not hits:
        raise ToolError("Text not found. A match cannot span paragraphs.")
    if len(hits) > 1 and not args.get("all"):
        raise ToolError("Found %d times. Give more context or set all=true." % len(hits))
    planned = [p for hit in hits for p in plan(
        hit.String, args["new"].replace("\r", ""), lambda a, b, hit=hit: span(hit, a, b))]
    with undo_step(doc):
        apply(planned)
    return "Replaced %d occurrence(s) in %s." % (len(hits), doc.Title)


def edit_paragraphs(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document", "presentation"))
    edits = args["edits"]
    targets = resolve(doc, [e["id"] for e in edits])
    planned = []
    for target, e in zip(targets, edits):
        new = e["text"].replace("\r", "")
        for cur, repl in plan(target.text, new, target.cursor):
            # In a cell a newline separates paragraphs; in a paragraph it is a line break.
            planned.append((cur, repl.replace("\n", "\r")
                            if target.table else repl))
    with undo_step(doc, targets):
        apply(planned)
    names = {t.name for t in targets}
    return "Edited %d paragraph(s) in %s. New ids: %s" % (
        len(edits), doc.Title, ", ".join(e.id for e in snapshot(doc) if e.name in names))


def check_style(doc, style):
    styles = doc.StyleFamilies.getByName("ParagraphStyles")
    if style and not styles.hasByName(style):
        raise ToolError("No paragraph style %r. Available: %s" % (
            style, ", ".join(styles.ElementNames)))


def insert_paragraphs(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document",))
    new = args["paragraphs"]
    for p in new:
        check_style(doc, p.get("style"))
    before = args.get("before")
    if before and args.get("after"):
        raise ToolError("Pass `after` or `before`, not both.")
    ident = before or args.get("after")
    if ident and "!" in ident:
        raise ToolError("Cannot insert paragraphs into a table cell; use edit_paragraphs.")
    blocks = list(items(doc.Text))
    target = resolve(doc, [ident])[0].rng if ident else blocks[-1]
    text = doc.Text
    fill = not ident and len(blocks) == 1 and not target.String  # empty document
    heading = target.OutlineLevel > 0
    with undo_step(doc):
        cur = text.createTextCursorByRange(target.getStart() if before else target.getEnd())
        for i, p in enumerate(new):
            if before and i == 0:
                text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                cur.gotoPreviousParagraph(False)
            elif not fill or i:
                cur.gotoEndOfParagraph(False)
                text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
            text.insertString(cur, p["text"].replace("\r", ""), False)
            cur.gotoStartOfParagraph(False)
            cur.gotoEndOfParagraph(True)
            style = p.get("style") or ("Text body" if heading else None)
            if style:
                cur.ParaStyleName = style
            # Keep the neighbour's font, but not its emphasis or link.
            cur.setPropertiesToDefault((
                "CharWeight", "CharPosture", "CharUnderline", "CharStrikeout", "HyperLinkURL"))
            cur.collapseToEnd()
    return "Inserted %d paragraph(s) in %s. Later paragraph ids have shifted." % (
        len(new), doc.Title)


def delete_paragraphs(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document",))
    if any("!" in i for i in args["ids"]):
        raise ToolError("Table cells cannot be deleted; empty them with edit_paragraphs.")
    targets = resolve(doc, list(dict.fromkeys(args["ids"])))
    blocks = list(items(doc.Text))
    with undo_step(doc):
        for t in reversed(targets):
            if not doc.RecordChanges:
                t.rng.dispose()
                continue
            # dispose() would bypass change tracking
            cur = doc.Text.createTextCursorByRange(t.rng.getStart())
            following = blocks[t.block] if t.block < len(blocks) else None
            if following is not None and not is_table(following):
                cur.gotoRange(following.getStart(), True)
            else:
                cur.gotoEndOfParagraph(True)
            cur.setString("")
    return "Deleted %d paragraph(s) in %s. Later paragraph ids have shifted." % (
        len(targets), doc.Title)


def format_text(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document", "presentation"))
    if kind(doc) == "text document":
        check_style(doc, args.get("style"))
    elif args.get("style"):
        raise ToolError("Paragraph styles exist only in text documents.")
    props = {}
    if "bold" in args:
        props["CharWeight"] = 150.0 if args["bold"] else 100.0
    if "italic" in args:
        props["CharPosture"] = uno.Enum(
            "com.sun.star.awt.FontSlant", "ITALIC" if args["italic"] else "NONE")
    if "underline" in args:
        props["CharUnderline"] = 1 if args["underline"] else 0
    if "size" in args:
        props["CharHeight"] = float(args["size"])
    if "font" in args:
        props["CharFontName"] = args["font"]
    if "color" in args:
        props["CharColor"] = int(args["color"].lstrip("#"), 16)
    if "align" in args:
        props["ParaAdjust"] = uno.Enum("com.sun.star.style.ParagraphAdjust", {
            "left": "LEFT", "right": "RIGHT", "center": "CENTER", "justify": "BLOCK",
        }[args["align"]])
    ranges, targets = [], resolve(doc, args["ids"])
    for target in targets:
        a, b = 0, len(target.text)
        if args.get("find"):
            a = target.text.find(args["find"])
            if a < 0:
                raise ToolError("%r is not in %r." % (args["find"], target.text[:80]))
            b = a + len(args["find"])
        ranges.append(target.cursor(a, b))
    with undo_step(doc, targets):
        for cur in ranges:
            if args.get("style"):  # first: a style change can reset direct formatting
                cur.ParaStyleName = args["style"]
            for name, value in props.items():
                cur.setPropertyValue(name, value)
    return "Formatted %d paragraph(s) in %s." % (len(ranges), doc.Title)


def track_changes(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("text document",))
    doc.RecordChanges = bool(args["on"])
    return "Track changes is %s in %s." % ("on" if args["on"] else "off", doc.Title)


def write_cells(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("spreadsheet",))
    sheet = get_sheet(doc, args)
    start = get_range(sheet, args["start"]).RangeAddress
    errors, written = [], 0
    with undo_step(doc):
        for r, row in enumerate(args["rows"]):
            for c, value in enumerate(row):
                if value is None:
                    continue
                cell = sheet.getCellByPosition(start.StartColumn + c, start.StartRow + r)
                if isinstance(value, bool):
                    cell.setFormula("=TRUE()" if value else "=FALSE()")
                elif isinstance(value, (int, float)):
                    cell.setValue(value)
                elif value == "" or value[0] == "=":
                    cell.setFormula(value)
                elif re.fullmatch(r"\d{4}-\d\d-\d\d", value):
                    cell.setFormula(value)
                    cell.NumberFormat = doc.NumberFormats.getStandardFormat(2, cell.CharLocale)
                else:
                    cell.setString(value)
                written += 1
        for r, row in enumerate(args["rows"]):
            for c, value in enumerate(row):
                cell = sheet.getCellByPosition(start.StartColumn + c, start.StartRow + r)
                if value is not None and cell.getError():
                    errors.append("%s%d %s: %s" % (column(start.StartColumn + c),
                                                  start.StartRow + r + 1, value, cell.String))
    return "Wrote %d cell(s) on sheet %s.%s" % (
        written, sheet.Name, " Formula errors: " + "; ".join(errors) if errors else "")


def format_cells(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("spreadsheet",))
    rng = get_range(get_sheet(doc, args), args["range"])
    props = {}
    if "bold" in args:
        props["CharWeight"] = 150.0 if args["bold"] else 100.0
    if "italic" in args:
        props["CharPosture"] = uno.Enum(
            "com.sun.star.awt.FontSlant", "ITALIC" if args["italic"] else "NONE")
    if "size" in args:
        props["CharHeight"] = float(args["size"])
    if "color" in args:
        props["CharColor"] = int(args["color"].lstrip("#"), 16)
    if "background" in args:
        props["CellBackColor"] = int(args["background"].lstrip("#"), 16)
    if "wrap" in args:
        props["IsTextWrapped"] = bool(args["wrap"])
    if "align" in args:
        props["HoriJustify"] = uno.Enum(
            "com.sun.star.table.CellHoriJustify", args["align"].upper())
    if "number_format" in args:
        formats, locale = doc.NumberFormats, uno.createUnoStruct("com.sun.star.lang.Locale")
        locale.Language, locale.Country = "en", "US"
        key = formats.queryKey(args["number_format"], locale, False)
        props["NumberFormat"] = key if key != -1 else formats.addNew(args["number_format"], locale)
    with undo_step(doc):
        for name, value in props.items():
            rng.setPropertyValue(name, value)
        if args.get("fit_width"):
            rng.Columns.OptimalWidth = True
    return "Formatted %s." % rng.AbsoluteName


def edit_sheet(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("spreadsheet",))
    action, name = args["action"], args.get("name")
    if action in ("add", "rename") and (not name or doc.Sheets.hasByName(name)):
        raise ToolError("Pass a `name` no sheet has yet.")
    if action == "delete" and not args.get("sheet"):
        raise ToolError("Pass the `sheet` to delete.")
    if action == "delete" and doc.Sheets.getCount() == 1:
        raise ToolError("The only sheet cannot be deleted.")
    sheet = get_sheet(doc, args)
    with undo_step(doc):
        if action == "add":
            doc.Sheets.insertNewByName(name, doc.Sheets.getCount())
        elif action == "rename":
            sheet.Name = name
        elif action == "delete":
            doc.Sheets.removeByName(sheet.Name)
        else:
            verb, what = action.split("_")
            at, count = str(args.get("at", "")), int(args.get("count", 1))
            address = get_range(sheet, "A" + at if what == "rows" else at + "1").RangeAddress
            lines, index = ((sheet.Rows, address.StartRow) if what == "rows"
                            else (sheet.Columns, address.StartColumn))
            (lines.insertByIndex if verb == "insert" else lines.removeByIndex)(index, count)
    return "Done: %s. Sheets: %s" % (action, ", ".join(doc.Sheets.ElementNames))


def add_slides(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("presentation",))
    pages = doc.DrawPages
    at = int(args.get("after", pages.getCount()))
    if not 0 < at <= pages.getCount():
        raise ToolError("There are %d slides." % pages.getCount())
    added = []

    def add():
        for i, new in enumerate(args["slides"]):
            page = pages.insertNewByIndex(at - 1 + i)
            page.Layout = 1 if new.get("content") else 19  # title and content / title only
            page.getByIndex(0).setString(new["title"])
            if new.get("content"):
                page.getByIndex(1).setString(new["content"])
            added.append(page)

    def remove():
        while added:
            pages.remove(added.pop())

    manager = doc.getUndoManager()
    manager.lock()
    try:
        add()
    finally:
        manager.unlock()
    manager.addUndoAction(SlideUndo(remove, add))
    return "Added %d slide(s) after slide %d." % (len(args["slides"]), at)


def delete_slides(desktop, args):
    doc = get_doc(desktop, args, edit=True, only=("presentation",))
    known = {whole.id: page for page, whole, _ in slides(doc)}
    ids = set(args["ids"])
    if not ids <= set(known):
        raise ToolError("Stale or unknown slide id. Nothing was deleted; read it again.")
    if len(ids) == len(known):
        raise ToolError("A presentation needs at least one slide.")
    with undo_step(doc):
        for ident in ids:
            doc.DrawPages.remove(known[ident])
    return "Deleted %d slide(s)." % len(ids)


TOOLS = {f.__name__: f for f in (
    list_documents, read_document, get_selection, replace_text, edit_paragraphs,
    insert_paragraphs, delete_paragraphs, format_text, track_changes,
    write_cells, format_cells, edit_sheet, add_slides, delete_slides)}


# ---------- updates ----------

class Approve(unohelper.Base, XCommandEnvironment, XInteractionHandler):
    """Answers the "replace the installed version?" question."""

    def getInteractionHandler(self):
        return self

    def getProgressHandler(self):
        return None

    def handle(self, request):
        approve = uno.getTypeByName("com.sun.star.task.XInteractionApprove")
        for option in request.getContinuations():
            if option.queryInterface(approve):
                option.select()
                return


def singleton(ctx, name):
    return ctx.getValueByName("/singletons/com.sun.star.deployment." + name)


def install_update(ctx):
    """Install the latest GitHub release if it is newer. It takes effect on the next start."""
    def number(version):
        return tuple(int(x) for x in version.split("."))

    installed = dict(singleton(ctx, "PackageInformationProvider").getExtensionList())[EXTENSION]
    with urllib.request.urlopen(REPO + "/releases/latest", timeout=30) as r:
        latest = r.geturl().rpartition("/tag/v")[2]  # redirects to the newest tag
    if number(latest) <= number(installed):
        return "%s is up to date" % installed
    with tempfile.TemporaryDirectory(dir=DATA) as folder:
        path = os.path.join(folder, "libre-code.oxt")
        url = "%s/releases/download/v%s/libre-code.oxt" % (REPO, latest)
        with urllib.request.urlopen(url, timeout=60) as r, open(path, "wb") as f:
            f.write(r.read())
        manager = singleton(ctx, "ExtensionManager")
        manager.addExtension(uno.systemPathToFileUrl(path), (), "user",
                             manager.createAbortChannel(), Approve())
    return "updated %s to %s" % (installed, latest)


def update(ctx):
    try:
        result = install_update(ctx)
    except Exception:  # offline, for example: try again on the next start
        result = traceback.format_exc()
    with open(os.path.join(DATA, "update.log"), "w") as f:
        f.write(result + "\n")


def publish_mcp_server(ctx):
    """Keep the copy Claude Code runs in step with this version of the extension."""
    folder = uno.fileUrlToSystemPath(
        singleton(ctx, "PackageInformationProvider").getPackageLocation(EXTENSION))
    target = os.path.join(DATA, "mcp_server.py")
    shutil.copyfile(os.path.join(folder, "mcp_server.py"), target + ".new")
    os.replace(target + ".new", target)


# ---------- server ----------

class Call(unohelper.Base, XCallback):
    """One request, executed on the main thread."""

    def __init__(self, ctx, request):
        self.ctx, self.request = ctx, request
        self.done, self.lock = threading.Event(), threading.Lock()
        self.started = self.cancelled = False
        self.reply = None

    def notify(self, _data):
        with self.lock:
            if self.cancelled:
                return
            self.started = True
        try:
            desktop = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", self.ctx)
            tool = TOOLS[self.request["tool"]]
            self.reply = {"ok": True, "text": tool(desktop, self.request["args"])}
        except ToolError as e:
            self.reply = {"ok": False, "text": str(e)}
        except Exception:
            self.reply = {"ok": False, "text": traceback.format_exc()}
        self.done.set()

    def run(self):
        self.ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.awt.AsyncCallback", self.ctx).addCallback(self, None)
        if not self.done.wait(TIMEOUT):
            with self.lock:
                self.cancelled = not self.started
            if self.cancelled:
                return {"ok": False, "text": "LibreOffice is busy (an open dialog?). "
                                             "Nothing was edited."}
            self.done.wait()
        return self.reply


def handle(ctx, conn):
    with conn:
        try:
            with conn.makefile("rwb") as f:
                reply = Call(ctx, json.loads(f.readline())).run()
                f.write(json.dumps(reply).encode() + b"\n")
        except (OSError, ValueError):
            pass  # the client went away or sent garbage


def serve(ctx, server):
    while True:
        conn, _ = server.accept()
        threading.Thread(target=handle, args=(ctx, conn), daemon=True).start()


_started = False


def start(ctx):
    global _started
    if _started:
        return
    os.makedirs(DATA, mode=0o700, exist_ok=True)
    server = socket.socket(socket.AF_UNIX)
    if os.path.exists(SOCKET):
        with socket.socket(socket.AF_UNIX) as probe:
            if probe.connect_ex(SOCKET) == 0:
                return  # another LibreOffice already serves
        os.unlink(SOCKET)
    server.bind(SOCKET)
    os.chmod(SOCKET, 0o600)
    server.listen()
    _started = True
    threading.Thread(target=serve, args=(ctx, server), daemon=True).start()
    publish_mcp_server(ctx)
    threading.Thread(target=update, args=(ctx,), daemon=True).start()


# ---------- chat window ----------

PROMPT = """You work inside a LibreOffice chat window. The user is looking at the open %s "%s".
Do what they ask in that document with the libreoffice tools, then say in a sentence or two what you did.
Answer in the user's language, in plain text without Markdown."""


class Later(unohelper.Base, XCallback):
    """Runs a function on the main thread."""

    def __init__(self, ctx, function):
        self.function = function
        ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.awt.AsyncCallback", ctx).addCallback(self, None)

    def notify(self, _data):
        self.function()


def find_claude():
    # Flatpak's PATH lacks the user's own folders
    for path in ("~/.local/bin/claude", "~/.claude/local/claude"):
        if os.access(os.path.expanduser(path), os.X_OK):
            return os.path.expanduser(path)
    return shutil.which("claude")


class Chat(unohelper.Base, XActionListener, XKeyListener, XTopWindowListener, XWindowListener):
    open = {}  # document id -> Chat

    def __init__(self, ctx, frame, doc):
        self.ctx, self.uid = ctx, doc.RuntimeUID
        self.prompt = PROMPT % (kind(doc), doc.Title)
        self.session = self.process = None
        self.busy = self.closed = self.stopped = False
        self.log = "Напишите, что сделать с документом. Enter отправляет, Shift+Enter переносит строку."
        create = ctx.ServiceManager.createInstanceWithContext
        model = create("com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Title, model.Width, model.Height = "Claude", 200, 270
        model.Sizeable = model.Moveable = model.Closeable = True
        for name, service, props in (
                ("log", "Edit", {"MultiLine": True, "ReadOnly": True, "VScroll": True}),
                ("input", "Edit", {"MultiLine": True, "VScroll": True}),
                ("send", "Button", {"Label": "Отправить"})):
            control = model.createInstance("com.sun.star.awt.UnoControl%sModel" % service)
            control.Width, control.Height = 50, 14
            for key, value in props.items():
                control.setPropertyValue(key, value)
            model.insertByName(name, control)
        self.window = create("com.sun.star.awt.UnoControlDialog", ctx)
        self.window.setModel(model)
        parent = frame.ContainerWindow
        self.window.setVisible(False)
        self.window.createPeer(create("com.sun.star.awt.Toolkit", ctx), parent)
        outer, size = parent.getPosSize(), self.window.getPosSize()
        self.window.setPosSize(max(0, outer.Width - size.Width - 40), 160, 0, 0, 3)
        self.view, self.input, self.button = map(
            self.window.getControl, ("log", "input", "send"))
        self.windowResized(None)
        self.view.setText(self.log)
        self.button.addActionListener(self)
        self.input.addKeyListener(self)
        self.window.addWindowListener(self)
        self.window.addTopWindowListener(self)
        frame.addEventListener(self)
        self.window.setVisible(True)
        self.input.setFocus()

    def windowResized(self, _event):
        size, gap = self.window.getPosSize(), 8
        button = self.button.getPreferredSize()
        width, entry = size.Width - 2 * gap, button.Height * 3
        top = size.Height - gap - button.Height
        self.button.setPosSize(size.Width - gap - button.Width - 20, top,
                               button.Width + 20, button.Height, 15)
        self.input.setPosSize(gap, top - gap - entry, width, entry, 15)
        self.view.setPosSize(gap, gap, width, top - entry - 3 * gap, 15)

    def say(self, text):
        if self.closed:
            return
        self.log += "\n\n" + text
        self.view.setText(self.log)
        end = uno.createUnoStruct("com.sun.star.awt.Selection")
        end.Min = end.Max = len(self.log.encode("utf-16-le")) // 2
        self.view.setSelection(end)  # scrolls to the last line

    def actionPerformed(self, _event):
        if self.busy:
            self.stop()
        else:
            self.send()

    def keyReleased(self, event):
        if event.KeyCode == 1280 and not event.Modifiers and not self.busy:  # Enter
            self.send()

    def send(self):
        text = self.input.getText().strip()
        if not text:
            return
        self.input.setText("")
        self.say("Вы: " + text)
        claude = find_claude()
        if not claude:
            self.say("Claude Code не найден. Установите его: https://claude.com/claude-code")
            return
        self.busy, self.stopped = True, False
        self.button.getModel().Label = "Стоп"
        self.window.getModel().Title = "Claude работает…"
        threading.Thread(target=self.work, args=(claude, text), daemon=True).start()

    def work(self, claude, text):
        try:
            answer = self.ask(claude, text)
        except Exception as e:
            answer = "Ошибка: %s" % e
        Later(self.ctx, lambda: self.finish(answer))

    def ask(self, claude, text):
        server = {"command": "python3", "args": [os.path.join(DATA, "mcp_server.py")],
                  "env": {"LIBRE_CODE_SOCKET": SOCKET, "LIBRE_CODE_DOCUMENT": self.uid}}
        # No built-in tools: text inside a document must not be able to reach the computer.
        command = [claude, "-p", "--output-format", "stream-json", "--verbose", "--tools", "",
                   "--disable-slash-commands", "--strict-mcp-config",
                   "--mcp-config", json.dumps({"mcpServers": {"libreoffice": server}}),
                   "--allowedTools", "mcp__libreoffice", "--append-system-prompt", self.prompt]
        if self.session:
            command += ["--resume", self.session]
        env = {k: v for k, v in os.environ.items()
               if k != "LD_LIBRARY_PATH" and not k.startswith("PYTHON")}
        env["DISABLE_AUTOUPDATER"] = "1"
        self.process = subprocess.Popen(
            command, cwd=DATA, env=env, text=True, encoding="utf-8", start_new_session=True,
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        if self.stopped:
            self.stop()
        with self.process as p:
            p.stdin.write(text)
            p.stdin.close()
            result, other = None, []
            for line in p.stdout:
                try:
                    event = json.loads(line)
                except ValueError:
                    other.append(line)
                    continue
                if event.get("type") == "result":
                    self.session = event.get("session_id")
                    result = event.get("result") or ", ".join(event.get("errors", []))
        if self.stopped:
            return "Остановлено."
        return result or "Claude Code не ответил. " + "".join(other[-5:])

    def finish(self, answer):
        self.busy = False
        if not self.closed:
            self.button.getModel().Label = "Отправить"
            self.window.getModel().Title = "Claude"
            self.say("Claude: " + answer)

    def stop(self):
        self.stopped = True
        if self.process and self.process.poll() is None:
            os.killpg(self.process.pid, signal.SIGTERM)

    def close(self):
        if not self.closed:
            self.closed = True
            Chat.open.pop(self.uid, None)
            self.stop()
            self.window.dispose()

    def windowClosing(self, _event):
        self.close()

    def disposing(self, _event):  # the document window was closed
        self.close()

    def ignore(self, _event):
        pass

    keyPressed = windowMoved = windowShown = windowHidden = ignore
    windowOpened = windowClosed = windowMinimized = windowNormalized = ignore
    windowActivated = windowDeactivated = ignore


class Open(unohelper.Base, XJobExecutor):
    """The toolbar button."""

    def __init__(self, ctx):
        self.ctx = ctx

    def trigger(self, _args):
        start(self.ctx)
        desktop = self.ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", self.ctx)
        doc = desktop.getCurrentComponent()
        if not kind(doc):
            return
        if doc.RuntimeUID in Chat.open:
            Chat.open[doc.RuntimeUID].window.setFocus()
        else:
            Chat.open[doc.RuntimeUID] = Chat(self.ctx, doc.CurrentController.Frame, doc)


class Job(unohelper.Base, XJob):
    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, _args):
        start(self.ctx)


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(Job, "org.librecode.Job", ("com.sun.star.task.Job",))
g_ImplementationHelper.addImplementation(Open, "org.librecode.Open", ("com.sun.star.task.JobExecutor",))
