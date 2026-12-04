"""LibreOffice side: accepts edit requests from Claude Code over a private unix socket.

Every request runs on LibreOffice's main thread, and every edit is a single undo step.
"""
import difflib
import hashlib
import json
import os
import re
import shutil
import socket
import tempfile
import threading
import traceback
import urllib.request

import uno
import unohelper
from com.sun.star.awt import XCallback
from com.sun.star.lang import IllegalArgumentException
from com.sun.star.task import XInteractionHandler, XJob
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


def is_writer(comp):
    return hasattr(comp, "supportsService") and comp.supportsService(
        "com.sun.star.text.TextDocument")


def writer_docs(desktop):
    return [c for c in items(desktop.Components) if is_writer(c)]


def get_doc(desktop, args, edit=False):
    docs = writer_docs(desktop)
    if not docs:
        raise ToolError("No Writer document is open in LibreOffice.")
    wanted = args.get("document")
    if wanted:
        found = [d for d in docs if wanted in (d.Title, d.URL)]
        if len(found) != 1:
            raise ToolError("%d open documents match %r. Open: %s" % (
                len(found), wanted, ", ".join(d.URL or d.Title for d in docs)))
        doc = found[0]
    else:
        doc = desktop.getCurrentComponent()
        if not is_writer(doc):
            if len(docs) > 1:
                raise ToolError("Several documents are open; pass `document`: "
                                + ", ".join(d.URL or d.Title for d in docs))
            doc = docs[0]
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


def snapshot(doc):
    """Every body paragraph and table cell, in order."""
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
            for par in items(cur):
                for portion in items(par):
                    kind = portion.TextPortionType
                    if kind in ("TextField", "Footnote", "Frame", "ContentControl"):
                        raise ToolError(
                            "The text being replaced (%r) contains a %s that would be lost. "
                            "Nothing was edited; change the text around it."
                            % (cur.String[:80], kind))
        out.append((cur, repl))
    return out


def apply(planned):
    for cur, repl in planned:
        if cur.isCollapsed():
            cur.getText().insertString(cur, repl, False)
        else:
            cur.setString(repl)


class undo_step:
    def __init__(self, doc):
        self.manager = doc.getUndoManager()

    def __enter__(self):
        self.manager.enterUndoContext("Claude Code")

    def __exit__(self, *exc):
        self.manager.leaveUndoContext()


# ---------- tools ----------

def list_documents(desktop, args):
    current = desktop.getCurrentComponent()
    return "\n".join("%s%s%s%s" % (
        d.Title, " <%s>" % d.URL if d.URL else " (never saved)",
        " [active]" if d == current else "", " [unsaved changes]" if d.isModified() else "")
        for d in writer_docs(desktop)) or "No Writer document is open."


def read_document(desktop, args):
    doc = get_doc(desktop, args)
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


def replace_text(desktop, args):
    doc = get_doc(desktop, args, edit=True)
    if not args["old"]:
        raise ToolError("`old` is empty.")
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
    doc = get_doc(desktop, args, edit=True)
    edits = args["edits"]
    targets = resolve(doc, [e["id"] for e in edits])
    planned = []
    for target, e in zip(targets, edits):
        new = e["text"].replace("\r", "")
        for cur, repl in plan(target.text, new, target.cursor):
            # In a cell a newline separates paragraphs; in a paragraph it is a line break.
            planned.append((cur, repl.replace("\n", "\r") if "!" in e["id"] else repl))
    with undo_step(doc):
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
    doc = get_doc(desktop, args, edit=True)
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
    doc = get_doc(desktop, args, edit=True)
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
    doc = get_doc(desktop, args, edit=True)
    check_style(doc, args.get("style"))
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
    ranges = []
    for target in resolve(doc, args["ids"]):
        a, b = 0, len(target.text)
        if args.get("find"):
            a = target.text.find(args["find"])
            if a < 0:
                raise ToolError("%r is not in %r." % (args["find"], target.text[:80]))
            b = a + len(args["find"])
        ranges.append(target.cursor(a, b))
    with undo_step(doc):
        for cur in ranges:
            if args.get("style"):  # first: a style change can reset direct formatting
                cur.ParaStyleName = args["style"]
            for name, value in props.items():
                cur.setPropertyValue(name, value)
    return "Formatted %d paragraph(s) in %s." % (len(ranges), doc.Title)


def track_changes(desktop, args):
    doc = get_doc(desktop, args, edit=True)
    doc.RecordChanges = bool(args["on"])
    return "Track changes is %s in %s." % ("on" if args["on"] else "off", doc.Title)


TOOLS = {f.__name__: f for f in (
    list_documents, read_document, get_selection, replace_text, edit_paragraphs,
    insert_paragraphs, delete_paragraphs, format_text, track_changes)}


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


class Job(unohelper.Base, XJob):
    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, _args):
        start(self.ctx)


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(Job, "org.librecode.Job", ("com.sun.star.task.Job",))
