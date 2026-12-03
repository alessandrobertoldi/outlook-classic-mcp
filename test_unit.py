# test_unit.py - unit tests that need NO Windows, NO Outlook and NO network: they run anywhere (CI included).
#
# HOW:  python -m unittest -v test_unit            (from the repository folder; needs only the "mcp" package)
#
# WHAT: the Windows COM modules (pythoncom, pywintypes, win32com) are replaced by stubs and server.py is imported with a
# temporary config.json, so the pure parts of the server are tested for real: path allow-list (traversal, UNC, device
# paths, alternate data streams, reserved names), file-name cleaning (direction marks, trailing dots, device names),
# atomic file-name reservation, HTML reference filter for drafts, draft recipients (bare addresses only, comparison with
# what was asked), the reply draft against a fake profile (where it is written, how often, to whom, what is left behind
# on failure), draft font (configuration checks, author's styles kept), dangerous-attachment neutralisation, date parsing and
# DASL formatting, the COM worker (timeouts, cancellation, busy guard), the alert rate limit, the mailbox allow-list
# and the tool inventory (count, annotations, phases). test_accents.py remains the end-to-end test on a real Outlook.

import asyncio
import datetime as dt
import importlib
import json
import os
import sys
import tempfile
import threading
import time
import types
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent


def _stub_windows_modules() -> None:
    """Minimal stand-ins for the pywin32 modules, enough to import server.py outside Windows."""
    if sys.platform == "win32":
        return
    pythoncom = types.ModuleType("pythoncom")

    class com_error(Exception):
        pass

    pythoncom.com_error = com_error
    pythoncom.CoInitialize = lambda: None
    pywintypes = types.ModuleType("pywintypes")
    pywintypes.com_error = com_error
    pywintypes.Time = lambda d: d
    win32com = types.ModuleType("win32com")
    client = types.ModuleType("win32com.client")

    def _no_outlook(_name):
        raise com_error("no Outlook in the unit tests")

    client.GetActiveObject = _no_outlook
    win32com.client = client
    sys.modules.update({"pythoncom": pythoncom, "pywintypes": pywintypes, "win32com": win32com, "win32com.client": client})


_TMP = Path(tempfile.mkdtemp(prefix="outlook_classic_mcp_unit_"))
SAVE_ROOT = _TMP / "allowed" / "Claude outputs"
ATTACH_ROOT = _TMP / "allowed" / "to-send"
for _p in (SAVE_ROOT, ATTACH_ROOT):
    _p.mkdir(parents=True)
CONFIG = {
    "phase": 4, "timeout_seconds": 1,
    "mailboxes": {"work": "Work Mailbox", "archive": "Outlook Data File"}, "default_mailbox": "work",
    "save_folders": [str(SAVE_ROOT)], "attach_folders": [str(ATTACH_ROOT)],
    "deletion_enabled": True,
    "alert": {"sender": "me@example.com", "recipient": "alerts@example.com", "max_per_hour": 3},
}
_cfg = _TMP / "config.json"
_cfg.write_text(json.dumps(CONFIG), "utf-8")
os.environ["OUTLOOK_CLASSIC_MCP_CONFIG"] = str(_cfg)
os.environ["LOCALAPPDATA"] = str(_TMP / "localappdata")   # logs of the test go to the temp folder
_stub_windows_modules()
sys.path.insert(0, str(HERE))
server = importlib.import_module("server")

WIN = sys.platform == "win32"


def wpath(s: str) -> str:
    """Windows-style test paths are rewritten under the temp folder on POSIX, keeping the shape of the attack."""
    return s


class PathAllowList(unittest.TestCase):
    roots = [Path(r"F:\Claude-Cowork"), Path(r"C:\Users\x\Claude outputs")]

    def test_inside(self):
        for p in (r"F:\Claude-Cowork\A\b", r"f:/claude-cowork/a", r"F:\Claude-Cowork", r"C:\Users\x\Claude outputs\p"):
            self.assertTrue(server.lexically_inside(p, self.roots), p)

    def test_refused(self):
        for p in (r"F:\Claude-Cowork-evil\x", r"F:\Claude-Cowork\..\Windows", r"F:\Claude-Cowork\a\..\..\x",
                  r"\\192.0.2.1\share\x", r"//192.0.2.1/share", r"\\?\F:\Claude-Cowork\x", r"\\?\UNC\h\s",
                  r"\\.\F:\Claude-Cowork\x", r"F:\Claude-Cowork\x.txt:stream", r"F:\Claude-Cowork\CON\x",
                  r"F:\Claude-Cowork\nul.txt", r"Claude-Cowork\x", r"C:\Users\x\Desktop", "", "F:\\Claude-Cowork\\a\x00b",
                  r"C:Claude-Cowork\x", r"F:\Claude-Cowork \x"):
            self.assertFalse(server.lexically_inside(p, self.roots), p)

    def test_unc_root_only_when_configured(self):
        unc_root = [Path(r"\\nas\share\claude")]
        self.assertTrue(server.lexically_inside(r"\\nas\share\claude\x", unc_root))
        self.assertFalse(server.lexically_inside(r"\\evil\share\claude", unc_root))

    def test_empty_roots_allow_nothing(self):
        self.assertFalse(server.path_allowed(SAVE_ROOT / "x", []))

    def test_path_allowed_real_roots(self):
        self.assertTrue(server.path_allowed(SAVE_ROOT / "sub"))
        self.assertFalse(server.path_allowed(_TMP / "elsewhere"))
        self.assertTrue(server.path_allowed(ATTACH_ROOT / "a.pdf", server.ATTACH_FOLDERS))
        self.assertFalse(server.path_allowed(SAVE_ROOT / "a.pdf", server.ATTACH_FOLDERS))


class FileNames(unittest.TestCase):
    def test_safe_file_name(self):
        cases = {"report.pdf:x": "report.pdf_x", "invoice\u202efdp.exe": "invoicefdp.exe", "a/../../b.txt": "b.txt",
                 "..\\..\\evil.dll": "evil.dll", "trail. . ": "trail", "CON.txt": "_CON.txt", "": "attachment",
                 "..": "attachment", "normal \u00e8.pdf": "normal \u00e8.pdf"}
        for raw, expected in cases.items():
            self.assertEqual(server.safe_file_name(raw), expected, repr(raw))
        long = server.safe_file_name("x" * 300 + ".pdf")
        self.assertTrue(long.endswith(".pdf") and len(long) <= 150)

    def test_neutralise_name(self):
        for n in ("fattura.scf", "Fattura.URL", "a.lnk", "desktop.ini", "Desktop.INI", "x.pdf.sha256", "run.exe", "x.library-ms"):
            self.assertTrue(server.neutralise_name(n).endswith(".txt"), n)
        for n in ("doc.pdf", "img.png", "a.docm", "report.xlsx"):
            self.assertEqual(server.neutralise_name(n), n)

    def test_name_from_subject(self):
        self.assertEqual(server.name_from_subject('R: Pratica 1 / gi\u00e0 "pi\u00f9" <x>: ok?  ...'), "R Pratica 1 gi\u00e0 pi\u00f9 x ok")
        self.assertEqual(server.name_from_subject(""), "no subject")

    def test_free_name_is_atomic_and_never_reuses(self):
        d = _TMP / "free"
        d.mkdir()
        a = server.free_name(d, "x.txt")
        self.assertTrue(a.exists() and a.stat().st_size == 0, "the name must be reserved on disk")
        b = server.free_name(d, "x.txt")
        (d / "x (2).txt.sha256").touch()
        c = server.free_name(d, "x.txt")
        self.assertEqual([a.name, b.name, c.name], ["x.txt", "x (1).txt", "x (3).txt"])

    def test_fingerprint_file(self):
        d = _TMP / "fp"
        d.mkdir()
        f = d / "a.bin"
        f.write_bytes(b"ciao")
        fp = server.sha256_fingerprint(f, mail_subject="line1\nline2")
        self.assertEqual(fp["sha256"], "b133a0c0e9bee3be20163d2ad31d6248db292aa6dcb1ee087a2aa50e0fc75ae2")
        lines = Path(fp["sha256_file"]).read_text("utf-8").splitlines()
        self.assertEqual(lines[-1], f"{fp['sha256']}  a.bin")
        self.assertTrue(all(l.startswith("#") for l in lines[:-1]), "context lines are comments on one line each")
        with self.assertRaises(FileExistsError):
            server.sha256_fingerprint(f)


class HtmlDrafts(unittest.TestCase):
    def test_hidden_references_refused(self):
        # forms a renderer decodes or tolerates before following them
        for bad in ('<img src="&#92;&#92;host\\share\\x.png">', '<img src="fi&#108;e://host/x">',
                    "<p style=\"background:url(' \\\\host\\x')\">", "<img src=`\\\\host\\x`>",
                    '<a href="&#106;avascript:alert(1)">x</a>'):
            with self.assertRaises(ValueError, msg=bad):
                server.check_html_refs(bad)
        server.check_html_refs('<a href="https://example.org/a?b=1&amp;c=2">x</a><img src="cid:img1">')

    def test_bad_references_refused(self):
        for h in ('<img src="\\\\evil\\x.png">', "<img src='//evil/x'>", '<a href="file:///C:/x">',
                  '<div style="background:url(\\\\evil\\a)">', '<img src="  \\\\evil\\x">', '<IMG SRC = "C:\\x\\y.png">',
                  '<img src="fi\x00le:///x">', '<a href="javascript:alert(1)">', '<img src="\\\\?\\UNC\\evil\\x">'):
            with self.assertRaises(ValueError, msg=h):
                server.check_html_refs(h)

    def test_good_html_accepted(self):
        for h in ('<p>ciao &agrave;</p><a href="https://example.com/x">x</a><img src="https://cdn/x.png">',
                  '<img src="cid:logo">', '<a href="mailto:a@b.it">', '<p>path in text: \\\\server\\share</p>'):
            server.check_html_refs(h)

    def test_text_to_html_escapes(self):
        self.assertIn("&lt;b&gt;", server.text_to_html("<b>\n"))
        self.assertIn("<br>", server.text_to_html("a\nb"))


class _FakeAccount:
    def __init__(self, smtp):
        self.SmtpAddress = smtp


class _FakeEntry:
    Type = "SMTP"


class _FakeRecipient:
    """A recipient as the Outlook object model shows it. Like the real ResolveAll, a bare SMTP address always
    resolves; a display name resolves only when the address book knows it (KNOWN), to whatever address the address
    book holds, which is the confused-deputy case the server must not rely on; GROUPS resolve without any address."""
    KNOWN = {"mario rossi": "mario.rossi@example.org"}
    GROUPS = {"all staff"}

    def __init__(self, name, resolved=False, address="", kind=1):
        self.Name, self.Type, self.Resolved, self.Address = name, kind, resolved, address
        self.AddressEntry = _FakeEntry()

    def Resolve(self):
        if self.Resolved:
            return True          # like Outlook: an entry that is already resolved is left as it is
        if server.looks_like_smtp(self.Name):
            self.Resolved, self.Address = True, self.Name
        elif self.Name.lower() in self.KNOWN:
            self.Resolved, self.Address = True, self.KNOWN[self.Name.lower()]
        elif self.Name.lower() in self.GROUPS:
            self.Resolved, self.Address = True, ""
        return self.Resolved

    def clone(self):
        return _FakeRecipient(self.Name, self.Resolved, self.Address, self.Type)


class _FakeRecipients:
    def __init__(self, items=()):
        self._items = list(items)

    @property
    def Count(self):
        return len(self._items)

    def Item(self, i):
        return self._items[i - 1]

    def Add(self, name):
        r = _FakeRecipient(name)
        self._items.append(r)
        return r

    def Remove(self, i):
        del self._items[i - 1]

    def ResolveAll(self):
        return all([r.Resolve() for r in self._items])


class _FakeStore:
    def __init__(self, sid):
        self.StoreID = sid


class _FakeItems:
    def __init__(self, folder):
        self._folder = folder

    @property
    def Count(self):
        return len(self._folder.items)


class _FakeFolder:
    def __init__(self, store):
        self.StoreID, self.items, self.FolderPath = store.StoreID, [], "\\\\" + store.StoreID + "\\Drafts"
        self.Items = _FakeItems(self)


class _FakeMail:
    """A draft. 'world' holds the default Drafts folder (where Outlook saves a new reply) and the knobs of the
    scenario: what the move of an unsaved item does, and what the moved copy looks like."""
    def __init__(self, recipients=(), world=None):
        self.Recipients = _FakeRecipients(recipients)
        self.SendUsingAccount = None
        self.HTMLBody, self.InternetCodepage, self.Subject, self.To, self.CC = "<html><body>quoted</body></html>", 0, "RE: x", "", ""
        self.EntryID, self.Parent, self.world = "", None, world
        self.saves, self.deleted, self.closed = 0, False, False

    def Save(self):
        self.saves += 1
        if not self.EntryID:
            self.EntryID = "id-%d" % id(self)
            self.Parent = self.world.default_drafts
            self.Parent.items.append(self)

    def Delete(self):
        self.deleted = True
        if self.Parent is not None and self in self.Parent.items:
            self.Parent.items.remove(self)

    def Close(self, _mode):
        self.closed = True

    def Move(self, folder):
        w = self.world
        unsaved = not self.EntryID
        if unsaved and w.unsaved_move == "raise_clean":
            raise RuntimeError("move of an unsaved item refused")
        if unsaved and w.unsaved_move == "raise_after_write":
            folder.items.append(_FakeMail(world=w))
            raise RuntimeError("failed half-way")
        if not unsaved and w.saved_move == "none":
            return None
        copy = _FakeMail([r.clone() for r in self.Recipients._items], world=w)
        copy.EntryID, copy.Parent, copy.SendUsingAccount = "moved-%d" % id(copy), folder, None if w.lose_account else self.SendUsingAccount
        w.mutate(copy)
        folder.items.append(copy)
        if self.Parent is not None and self in self.Parent.items:
            self.Parent.items.remove(self)
        w.moved = copy
        return copy


class _FakeWorld:
    """One profile: a default store (where Reply() saves) and the store of the mail being answered."""
    def __init__(self, same_store=False):
        self.default_store = _FakeStore("DEFAULT")
        self.mail_store = self.default_store if same_store else _FakeStore("MAILBOX")
        self.default_drafts = _FakeFolder(self.default_store)
        self.target_drafts = self.default_drafts if same_store else _FakeFolder(self.mail_store)
        self.unsaved_move, self.saved_move, self.lose_account, self.moved = "ok", "ok", False, None
        self.mutate = lambda copy: None
        self.account = _FakeAccount("me@example.com")
        self.audit = []

    def reply_to(self, recipients):
        world = self

        class Original:
            def Reply(self_inner):
                world.reply = _FakeMail(recipients, world=world)
                return world.reply
            ReplyAll = Reply
        return Original()

    def GetDefaultFolder(self, _n):
        return self.default_drafts


class DraftRecipients(unittest.TestCase):
    def test_only_bare_addresses(self):
        self.assertEqual(server.split_recipients(" A@Example.org ; b@example.org;;a@example.org; "), ["a@example.org", "b@example.org"])
        self.assertEqual(server.split_recipients(None), [])
        for bad in ("Mario Rossi", "Mario Rossi <attacker@example.net>", "ceo@example.org <attacker@example.net>",
                    "'a@example.org'", "a@example", "a@b@example.org", "a@example.org,b@example.org",
                    "a@example.org\r\nBcc: x@example.net", "a@example.org\x00", "a\tb@example.org",
                    "a\u202eb@example.org", "a\u200bb@example.org", "a@example.org\u2028", "a\u00a0b@example.org",
                    "a@exam\u0085ple.org"):
            with self.assertRaises(ValueError, msg=repr(bad)):
                server.split_recipients(bad)

    def test_refusal_says_what_to_do(self):
        # a name gets the message that tells the agent how to proceed; a hidden character is named as such and the
        # text it was hidden in is not echoed back
        for name in ("Mario Rossi", "Mario Rossi <a@example.org>", "a b@example.org"):
            with self.assertRaises(ValueError) as cm:
                server.split_recipients(name)
            self.assertIn("search_contacts", str(cm.exception), name)
        for hidden in ("a\u202eb@example.org", "a@example.org\r\nBcc: x@example.net", "Mario\u00a0Rossi"):
            with self.assertRaises(ValueError) as cm:
                server.split_recipients(hidden)
            self.assertIn("hidden character", str(cm.exception), repr(hidden))
            self.assertNotIn("example", str(cm.exception))

    def test_looks_like_smtp(self):
        for good in ("a@example.org", "first.last+tag@sub.example.co.uk"):
            self.assertTrue(server.looks_like_smtp(good), good)
        for bad in ("", " a@example.org", "a@example", "'a@example.org'", "a b@example.org", "a@b@example.org",
                    "Mario <a@example.org>", "a@example.org;b@example.org", "a@example.org,b@example.org"):
            self.assertFalse(server.looks_like_smtp(bad), bad)

    def test_set_resolve_and_compare(self):
        m = _FakeMail([_FakeRecipient("stale@example.org", True, "stale@example.org")])
        wanted = [("to", "a@example.org"), ("cc", "c@example.org")]
        server.set_recipients(m, wanted)
        rows = server.resolve_recipients(m)
        self.assertEqual(server.recipient_key(rows), [("cc", "c@example.org"), ("to", "a@example.org")])
        self.assertEqual(server.recipients_problem(rows, wanted), "")
        # one more, one less, one different, or the wrong kind: all refused
        for other in ([("to", "a@example.org")], wanted + [("to", "x@example.org")],
                      [("to", "a@example.org"), ("cc", "other@example.org")], [("cc", "a@example.org"), ("to", "c@example.org")]):
            self.assertTrue(server.recipients_problem(rows, other), other)

    def test_problem_cases(self):
        unresolved = [{"name": "Nobody", "type": "to", "resolved": False, "address": ""}]
        group = [{"name": "All Staff", "type": "to", "resolved": True, "address": ""}]
        self.assertIn("could not resolve", server.recipients_problem(unresolved))
        self.assertIn("distribution list", server.recipients_problem(group))
        self.assertEqual(server.recipients_problem([]), "")                      # a draft without recipients is allowed
        self.assertTrue(server.recipients_problem([], [("to", "a@example.org")]))  # but not when one was asked for

    def test_too_many(self):
        m = _FakeMail([_FakeRecipient("keep@example.org", True, "keep@example.org")])
        with self.assertRaises(ValueError):
            server.set_recipients(m, [("to", f"u{i}@example.org") for i in range(server.MAX_RECIPIENTS + 1)])
        self.assertEqual(m.Recipients.Count, 1)   # refused before touching the item

    def test_same_account(self):
        m = _FakeMail()
        acc = _FakeAccount("Me@Example.com")
        self.assertFalse(server.same_account(m, acc))
        m.SendUsingAccount = _FakeAccount("me@example.com")
        self.assertTrue(server.same_account(m, acc))
        m.SendUsingAccount = _FakeAccount("other@example.com")
        self.assertFalse(server.same_account(m, acc))

    def test_discard(self):
        w = _FakeWorld()
        unsaved, saved = _FakeMail(world=w), _FakeMail(world=w)
        saved.Save()
        self.assertTrue(server._discard(unsaved) and unsaved.closed and not unsaved.deleted)
        self.assertTrue(server._discard(saved) and saved.deleted and saved not in w.default_drafts.items)
        self.assertFalse(server._discard(None))
        stuck = _FakeMail(world=w)
        stuck.Save()
        stuck.Delete = lambda: (_ for _ in ()).throw(RuntimeError("locked"))
        self.assertFalse(server._discard(stuck))   # the caller must say that it is still there


class ReplyDraft(unittest.TestCase):
    """_build_reply against a fake profile: where the draft is written, how often, to whom, and what is left behind
    when something goes wrong."""
    SENDER = "sender@example.net"

    def setUp(self):
        self._saved = {n: getattr(server, n) for n in ("drafts", "ns", "account_for_store", "audit")}

    def tearDown(self):
        for n, v in self._saved.items():
            setattr(server, n, v)

    def build(self, w, recipients=None, reply_all=False):
        server.drafts = lambda store: w.target_drafts if store is w.mail_store else w.default_drafts
        server.ns = lambda: w
        server.account_for_store = lambda store: w.account
        server.audit = lambda tool, **f: w.audit.append((tool, f))
        if recipients is None:
            recipients = [_FakeRecipient("Sender Name", True, self.SENDER)]
        return server._build_reply(w.reply_to(recipients), w.mail_store, "text", reply_all, "work", "orig-id")

    def everywhere(self, w):
        return w.default_drafts.items + (w.target_drafts.items if w.target_drafts is not w.default_drafts else [])

    def test_written_once_in_the_mailbox_of_the_original(self):
        w = _FakeWorld()
        r, rows, placement = self.build(w)
        self.assertEqual((placement, r.Parent, r.saves, w.reply.saves), ("direct", w.target_drafts, 0, 0))
        self.assertEqual(server.recipient_key(rows), [("to", self.SENDER)])
        self.assertEqual((w.default_drafts.items, w.target_drafts.items), ([], [r]))
        self.assertTrue(server.same_account(r, w.account))

    def test_utf8_marker_right_after_the_new_text(self):
        # the marker sits in the visible new text, before the quoted original (inside a comment Outlook ignores it)
        w = _FakeWorld(same_store=True)  # plain Save: the item returned is the one that was written
        r, _, _ = self.build(w)
        html = r.HTMLBody
        self.assertEqual(html.count(server.UTF8_MARKER), 1)
        self.assertLess(html.index("text"), html.index(server.UTF8_MARKER))
        self.assertLess(html.index(server.UTF8_MARKER), html.index("quoted"))

    def test_default_mailbox_is_just_saved(self):
        w = _FakeWorld(same_store=True)
        r, rows, placement = self.build(w)
        self.assertEqual((placement, r.saves, self.everywhere(w)), ("direct", 1, [r]))

    def test_recipient_lost_by_the_move_is_restored_from_the_recorded_address(self):
        # The sender chose a display name that looks like someone else's address. The move loses the resolution and
        # the address: the recipient must come back as the REAL sender, never as the name.
        w = _FakeWorld()

        def lose(copy):
            copy.Recipients._items[0] = _FakeRecipient("'ceo@victim.example'")
        w.mutate = lose
        r, rows, _ = self.build(w, [_FakeRecipient("'ceo@victim.example'", True, self.SENDER)])
        self.assertEqual(server.recipient_key(rows), [("to", self.SENDER)])
        self.assertNotIn("ceo@victim.example", [x["address"] for x in rows])
        self.assertEqual(r.saves, 1)   # written a second time only because it had to be put right

    def test_display_name_known_to_the_address_book_is_not_followed(self):
        # After the move the recipient is unresolved and only its name is left; the address book knows that name as a
        # different person. The reply must still go to the sender.
        w = _FakeWorld()

        def lose(copy):
            copy.Recipients._items[0] = _FakeRecipient("Mario Rossi")
        w.mutate = lose
        r, rows, _ = self.build(w, [_FakeRecipient("Mario Rossi", True, self.SENDER)])
        self.assertEqual([x["address"] for x in rows], [self.SENDER])

    def test_recipient_dropped_or_added_by_the_move(self):
        for change in (lambda c: c.Recipients._items.clear(),
                       lambda c: c.Recipients._items.append(_FakeRecipient("x@example.org", True, "x@example.org"))):
            w = _FakeWorld()
            w.mutate = change
            r, rows, _ = self.build(w)
            self.assertEqual(server.recipient_key(rows), [("to", self.SENDER)])

    def test_reply_all_keeps_kinds(self):
        w = _FakeWorld()
        r, rows, _ = self.build(w, [_FakeRecipient("S", True, self.SENDER),
                                    _FakeRecipient("C", True, "copy@example.net", kind=2)], reply_all=True)
        self.assertEqual(server.recipient_key(rows), [("cc", "copy@example.net"), ("to", self.SENDER)])

    def test_sender_account_restored_after_the_move(self):
        w = _FakeWorld()
        w.lose_account = True
        r, _, _ = self.build(w)
        self.assertTrue(server.same_account(r, w.account))
        self.assertEqual(r.saves, 1)

    def test_unresolved_reply_recipient_is_taken_from_its_address_never_resolved_by_name(self):
        # Outlook hands over the reply with an unresolved entry: name known to the address book as someone else,
        # address of the real sender. A ResolveAll by name would send the reply to the wrong person.
        w = _FakeWorld()
        r, rows, _ = self.build(w, [_FakeRecipient("Mario Rossi", False, self.SENDER)])
        self.assertEqual([x["address"] for x in rows], [self.SENDER])

    def test_refused_before_saving(self):
        group = _FakeRecipient("All Staff", True, "")
        for recipients, word in (([], "no recipient"), ([_FakeRecipient("Mario Rossi")], "without a single e-mail address"),
                                 ([group], "without a single e-mail address")):
            w = _FakeWorld()
            with self.assertRaises(ValueError) as cm:
                self.build(w, recipients)
            self.assertIn(word, str(cm.exception))
            self.assertEqual((self.everywhere(w), w.reply.saves, w.reply.closed), ([], 0, True))
            self.assertEqual(w.audit[-1][1]["status"], "discarded")

    def test_fallback_when_an_unsaved_item_cannot_be_moved(self):
        w = _FakeWorld()
        w.unsaved_move = "raise_clean"
        r, rows, placement = self.build(w)
        self.assertEqual((placement, w.default_drafts.items, w.target_drafts.items), ("saved_then_moved", [], [r]))
        self.assertEqual(server.recipient_key(rows), [("to", self.SENDER)])

    def test_no_second_copy_when_the_move_failed_half_way(self):
        w = _FakeWorld()
        w.unsaved_move = "raise_after_write"
        with self.assertRaises(ValueError) as cm:
            self.build(w)
        self.assertIn("copy may have been left", str(cm.exception))
        self.assertEqual((len(w.target_drafts.items), w.default_drafts.items, w.reply.saves), (1, [], 0))

    def test_fallback_move_gives_nothing_back(self):
        w = _FakeWorld()
        w.unsaved_move, w.saved_move = "raise_clean", "none"
        with self.assertRaises(ValueError) as cm:
            self.build(w)
        self.assertIn("was discarded", str(cm.exception))
        self.assertEqual((self.everywhere(w), w.reply.deleted), ([], True))   # the copy in the default Drafts is gone

    def test_discarded_when_the_recipients_cannot_be_put_right(self):
        w = _FakeWorld()

        def broken(copy):
            copy.Recipients._items.clear()
            copy.Recipients.ResolveAll = lambda: False
            copy.Recipients.Add = lambda name: _FakeRecipient(name)   # accepted, never stored
        w.mutate = broken
        with self.assertRaises(ValueError) as cm:
            self.build(w)
        self.assertIn("do not match", str(cm.exception))
        self.assertEqual((self.everywhere(w), w.moved.deleted), ([], True))

    def test_error_says_when_the_draft_could_not_be_removed(self):
        w = _FakeWorld()

        def stuck(copy):
            copy.Recipients._items.clear()
            copy.Recipients.Add = lambda name: _FakeRecipient(name)
            copy.Delete = lambda: (_ for _ in ()).throw(RuntimeError("locked"))
        w.mutate = stuck
        with self.assertRaises(ValueError) as cm:
            self.build(w)
        self.assertIn("could NOT be removed", str(cm.exception))
        self.assertFalse(w.audit[-1][1]["removed"])


class DraftFont(unittest.TestCase):
    def test_config(self):
        self.assertEqual(server.parse_draft_font(None), ("Aptos,Arial,Helvetica,sans-serif", 12.0, True))
        self.assertEqual(server.parse_draft_font({"_note": "x", "family": "Aptos, Times New Roman, sans-serif", "size_pt": 11, "apply_to_html": False}),
                         ("Aptos,Times New Roman,sans-serif", 11.0, False))
        for bad in ("Aptos", {"family": ""}, {"family": None}, {"family": True}, {"family": ["Aptos"]},
                    {"family": "Aptos;color:red"}, {"family": 'x" onmouseover="y'}, {"family": "a,b,c,d,e,f,g,h,i"},
                    {"family": "url(//host/x)"}, {"size_pt": 200}, {"size_pt": "12"}, {"size_pt": "1e1"},
                    {"size_pt": True}, {"size_pt": float("nan")}, {"size_pt": float("inf")},
                    {"apply_to_html": "false"}, {"apply_to_html": 0}, {"famly": "Aptos"}):
            with self.assertRaises(ValueError, msg=repr(bad)):
                server.parse_draft_font(bad)

    def test_utf8_marker(self):
        # one invisible character no legacy code page has, in the visible body, once: Outlook then stores UTF-8
        self.assertTrue(server.UTF8_MARKER_ON)
        self.assertEqual(server.with_utf8_marker("<div>a</div>"), "<div>a</div>&#8203;")
        self.assertEqual(server.with_utf8_marker("<html><body><p>a</p></body></html>"),
                         "<html><body><p>a</p>&#8203;</body></html>")
        self.assertEqual(server.with_utf8_marker("<body>a</BODY ><!-- </body> -->x</body>"),
                         "<body>a</BODY ><!-- </body> -->x&#8203;</body>")  # the last one
        for already in ("<p>a&#8203;</p>", "<p>a\u200b</p>"):
            self.assertEqual(server.with_utf8_marker(already), already)
        old = server.UTF8_MARKER_ON
        try:
            server.UTF8_MARKER_ON = False
            self.assertEqual(server.with_utf8_marker("<div>a</div>"), "<div>a</div>")
        finally:
            server.UTF8_MARKER_ON = old

    def test_stored_encoding_warns_when_not_utf8(self):
        class Item:
            InternetCodepage = 65001
        self.assertEqual(server.stored_encoding(Item()), {"code_page": 65001, "utf8": True})
        Item.InternetCodepage = 28591
        got = server.stored_encoding(Item())
        self.assertEqual((got["code_page"], got["utf8"]), (28591, False))
        self.assertIn("28591", got["warning"])
        self.assertEqual(server.stored_encoding(object()), {"code_page": None, "utf8": None})

    def test_force_utf8_really_sets_the_code_page(self):
        # force_utf8 swallows errors on purpose (some items refuse the property): so a missing constant would pass
        # unnoticed and accented letters would silently come out corrupted. Checked here on a plain object.
        item = types.SimpleNamespace(InternetCodepage=1252)
        server.force_utf8(item)
        self.assertEqual((item.InternetCodepage, server.UTF8_CPID), (65001, 65001))

    def test_text_draft_carries_the_font(self):
        self.assertIn(f'style="{server.draft_font_css()}"', server.text_to_html("a\nb"))

    def test_apply_keeps_the_author_choices(self):
        css = server.draft_font_css()
        family = css.split(";")[0]
        out = server.apply_draft_font('<html><body><p>a</p><p style="color:red">b</p><h2>t</h2>'
                                      "<p style='font-size:9pt;quotes:\"x\"'>s</p><p style=\"FONT:10pt Arial\">k</p>"
                                      "<pre>code</pre><p style=color:red>u</p></body></html>")
        self.assertIn(f'<body style="{css}">', out)
        self.assertIn(f'<p style="{css}">a</p>', out)
        self.assertIn(f'<p style="{css};color:red">b</p>', out)
        self.assertIn(f'<h2 style="{family}">t</h2>', out)                    # headings keep their size
        self.assertIn(f"<p style='{family};font-size:9pt;quotes:\"x\"'>s</p>", out)   # author's size and quoting kept
        self.assertIn('<p style="FONT:10pt Arial">k</p>', out)                # author's font shorthand untouched
        self.assertIn("<pre>code</pre>", out)                                 # monospace blocks left alone
        self.assertIn(f'<p style="{css};color:red">u</p>', out)               # unquoted style merged, not duplicated
        self.assertEqual(server.apply_draft_font("plain <b>text</b>"), f'<div style="{css}">plain <b>text</b></div>')

    def test_apply_does_not_break_legal_html(self):
        css = server.draft_font_css()
        for src, expected in (
            ('<body><p title="a>b">x</p></body>', f'<p title="a>b" style="{css}">x</p>'),            # ">" in a value
            ('<body><p data-style="k">x</p></body>', f'<p data-style="k" style="{css}">x</p>'),      # not a style attribute
            ("<body><p title=\"style='x'\">x</p></body>", f"<p title=\"style='x'\" style=\"{css}\">x</p>"),
            ("<body><p href=http://x/>y</p></body>", f'<p href=http://x/ style="{css}">y</p>'),        # URL slash kept
            ("<body><p />z</body>", f'<p style="{css}" />z'),                                         # self-closing kept
            ("<body><!-- <p>c</p> --><p>r</p></body>", "<!-- <p>c</p> -->"),                          # comments untouched
            ('<body><p style="background:url(font-family.png)">a</p></body>',
             f'<p style="{css};background:url(font-family.png)">a</p>'),                             # not fooled by a file name
        ):
            self.assertIn(expected, server.apply_draft_font(src), src)
        # a document with its own style sheet is the author's design: left exactly as written
        own = "<html><head><style>p{font-family:Georgia}</style></head><body><p>a</p></body></html>"
        self.assertEqual(server.apply_draft_font(own), own)
        self.assertNotIn("<div", server.apply_draft_font("<html><p>a</p></html>"))   # a document is never wrapped
        self.assertTrue(server.apply_draft_font("<bodyx><p>a</p>").startswith("<div"))  # <bodyx> is not <body>

    def test_apply_is_fast_on_hostile_input(self):
        start = time.monotonic()
        for evil in ("<p " + 'a="' * 50000, "<p" + " x" * 100000, "<p style=" + "'" * 100000, "<!--" * 50000):
            server.apply_draft_font(evil)
        self.assertLess(time.monotonic() - start, 2.0)


class Dates(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(server.parse_dt("2026-07-01 09:30"), dt.datetime(2026, 7, 1, 9, 30))
        self.assertEqual(server.parse_dt("2026-07-01", end_of_day=True), dt.datetime(2026, 7, 1, 23, 59, 59))
        self.assertIsNone(server.parse_dt(""))
        with self.assertRaises(ValueError):
            server.parse_dt("01/07/2026")

    def test_dasl_date_uses_the_rule_of_that_date(self):
        # Whatever the local zone, the conversion must equal the per-date astimezone(), not today's offset.
        d = dt.datetime(2026, 7, 1, 12, 0)
        self.assertEqual(server.dasl_date(d), d.astimezone(dt.timezone.utc).strftime("%Y-%m-%d %H:%M"))

    def test_dasl_lit(self):
        self.assertEqual(server.dasl_lit("O'Brien"), "O''Brien")


class ComWorkerBehaviour(unittest.TestCase):
    def test_timeout_cancels_queued_and_refuses_while_busy(self):
        w = server.ComWorker()
        ran, msgs = [], {}

        def blocker():
            try:
                w.run(lambda: time.sleep(3))
            except TimeoutError as e:
                msgs["blocker"] = str(e)

        t = threading.Thread(target=blocker)
        t.start()
        time.sleep(0.2)
        with self.assertRaises(TimeoutError) as c1:
            w.run(lambda: ran.append("late"))
        self.assertIn("cancelled", str(c1.exception))
        time.sleep(0.9)
        with self.assertRaises(TimeoutError) as c2:
            w.run(lambda: ran.append("busy"))
        self.assertIn("still busy", str(c2.exception))
        t.join()
        time.sleep(1.8)
        self.assertEqual(ran, [], "cancelled requests must never run afterwards")
        self.assertIn("MAY STILL COMPLETE", msgs["blocker"])
        self.assertEqual(w.run(lambda: 42), 42)


class AlertLimit(unittest.TestCase):
    def test_rate_limit_persisted(self):
        server.ALERTS_FILE = _TMP / "alerts.json"
        for _ in range(CONFIG["alert"]["max_per_hour"]):
            server.reserve_alert_slot()
        with self.assertRaises(ValueError):
            server.reserve_alert_slot()
        self.assertEqual(len(json.loads(server.ALERTS_FILE.read_text("utf-8"))), 3)


class Config(unittest.TestCase):
    def test_mailboxes_and_folders(self):
        self.assertEqual(server.DEFAULT_MAILBOX, "work")
        self.assertEqual(set(server.MAILBOXES), {"work", "archive"})
        self.assertEqual(server.ATTACH_FOLDERS, [ATTACH_ROOT])
        self.assertEqual(server.ALERT_MAX_PER_HOUR, 3)

    def test_store_lookup_refuses_unconfigured(self):
        # store_from_alias must refuse BEFORE touching Outlook (no COM in the tests)
        with self.assertRaises(ValueError) as c:
            server.store_from_alias("Shared Mailbox")
        self.assertIn("not configured", str(c.exception))


class _FakeAccessor:
    def __init__(self, item):
        self._item = item

    def GetProperty(self, _name):
        return self._item.change_key


class _FakeDraft:
    """A saved draft as the readiness check sees it. sync() does what a mail server's synchronisation does to it."""
    Class, Sent, InternetCodepage, Subject, Body = 43, False, 65001, "Hello", "Citt\u00e0 gi\u00e0 pi\u00f9"

    def __init__(self, eid="ab12"):
        self.EntryID, self.change_key, self.Size, self.SenderEmailAddress = eid, b"\x01", 1000, ""
        self.LastModificationTime = "2026-12-03 10:00:00"
        self.PropertyAccessor = _FakeAccessor(self)

    def sync(self, n=1):
        self.change_key, self.Size, self.SenderEmailAddress = bytes([1 + n]), 1000 + 100 * n, "me@example.com"


class DraftReadiness(unittest.TestCase):
    """draft_ready: a draft is handed over only when the mail server has synchronised it and it has stopped changing;
    until then the other tools refuse to open it."""
    def setUp(self):
        self.keep = (server.DRAFT_READY_WAIT, server.DRAFT_SETTLE, server._mono, server.item_by_id)
        server.DRAFT_READY_WAIT, server.DRAFT_SETTLE = 120, 20
        self.now = 1000.0
        server._mono = lambda: self.now
        self.item = _FakeDraft()
        self.real_item_by_id = server.item_by_id
        server.item_by_id = lambda id_, mailbox, settling_ok=False: (self.item, object())
        server.SETTLING.clear()

    def tearDown(self):
        server.DRAFT_READY_WAIT, server.DRAFT_SETTLE, server._mono, server.item_by_id = self.keep
        server.SETTLING.clear()

    def check(self):
        return server._settle_check(self.item.EntryID, None)

    def test_off_by_default_nothing_changes(self):
        self.assertEqual(self.keep[0], 0)  # the test config sets nothing: the default is off
        server.DRAFT_READY_WAIT = 0
        self.assertEqual(server.settle_register(self.item), {})
        self.assertEqual(server.SETTLING, {})
        self.assertFalse(server._settling_blocks(self.item.EntryID))

    def test_ready_only_after_sync_and_quiet(self):
        first = server.settle_register(self.item)
        self.assertIs(first["ready"], False)
        self.assertIn("draft_ready", first["next"])
        self.assertTrue(server._settling_blocks("AB12") and server._settling_blocks("ab12"))  # id in any case
        self.assertFalse(self.check()["ready"])
        self.now += 30
        self.assertFalse(self.check()["ready"])          # 30 s of silence, but no synchronisation seen yet
        self.item.sync()
        r = self.check()
        self.assertTrue(r["sync_observed"] and not r["ready"])   # just changed: not quiet yet
        self.assertIn("next", r)
        self.now += 19
        self.assertFalse(self.check()["ready"])
        self.now += 1
        r = self.check()
        self.assertTrue(r["ready"] and r["sync_observed"])
        self.assertEqual((r["seconds_since_created"], r["seconds_unchanged"]), (50, 20))
        self.assertEqual(r["text"], _FakeDraft.Body)
        self.assertTrue(r["encoding"]["utf8"])
        self.assertNotIn("note", r)
        self.assertFalse(server._settling_blocks("ab12"))  # handed over: the other tools may open it again

    def test_a_draft_that_keeps_changing_is_not_ready(self):
        server.settle_register(self.item)
        for n in range(1, 6):
            self.now += 15
            self.item.sync(n)
            self.assertFalse(self.check()["ready"], n)
        self.now += 20
        self.assertTrue(self.check()["ready"])

    def test_without_sync_ready_only_when_the_wait_is_over(self):
        server.settle_register(self.item)
        self.now += 119
        self.assertFalse(self.check()["ready"])
        self.now += 1
        r = self.check()
        self.assertTrue(r["ready"] and not r["sync_observed"])
        self.assertIn("No synchronisation", r["note"])

    def test_gone(self):
        server.settle_register(self.item)

        def missing(id_, mailbox, settling_ok=False):
            raise ValueError("Item not found")
        server.item_by_id = missing
        r = self.check()
        self.assertTrue(r["gone"] and not r["ready"])
        self.assertIn("duplicate", r["message"])
        self.assertEqual(server.SETTLING, {})

    def test_sent_item_is_refused(self):
        self.item.Sent = True
        with self.assertRaises(ValueError):
            self.check()

    def test_unknown_draft_judged_by_sender_and_quiet(self):
        self.assertFalse(self.check()["ready"])           # never registered: observed from now on
        self.assertFalse(server._settling_blocks("ab12"))  # and never locked
        self.item.sync()
        self.now += 5
        self.assertFalse(self.check()["ready"])
        self.now += 20
        self.assertTrue(self.check()["ready"])

    def test_other_tools_refuse_a_settling_draft_then_the_lock_expires(self):
        server.settle_register(self.item)
        with self.assertRaises(ValueError) as cm:
            self.real_item_by_id("ab12", None)            # what read_mail, delete_mail, move_mail... go through
        self.assertIn("draft_ready", str(cm.exception))
        self.now += 120 + 2 * 20
        self.assertFalse(server._settling_blocks("ab12"))  # nobody asked: not locked for ever

    def test_tool_single_look_and_bounded_wait(self):
        server.settle_register(self.item)
        r = asyncio.run(server.draft_ready("ab12", wait_seconds=0))
        self.assertFalse(r["ready"])
        self.item.sync()
        asyncio.run(server.draft_ready("ab12", wait_seconds=0))
        self.now += 20
        r = asyncio.run(server.draft_ready("ab12", wait_seconds=999))   # capped, and returns at once when ready
        self.assertTrue(r["ready"])

    def test_registry_is_pruned(self):
        server.settle_register(self.item)
        self.now += 3601
        server._settle_prune()
        self.assertEqual(server.SETTLING, {})


class SentCopyFolder(unittest.TestCase):
    def setUp(self):
        self.keep = server.SENT_COPY_IN_MAILBOX

    def tearDown(self):
        server.SENT_COPY_IN_MAILBOX = self.keep

    def test_set_to_the_sent_items_of_the_same_store(self):
        class Sent:
            FolderPath = "\\\\Work Mailbox\\Sent Items"

        class Store:
            def GetDefaultFolder(self, code):
                assert code == 5
                return Sent
        m = _FakeMail()
        server.set_sent_folder(m, Store())
        self.assertIs(m.SaveSentMessageFolder, Sent)
        self.assertEqual(server.sent_folder_of(m), Sent.FolderPath)

    def test_switched_off_or_no_sent_items(self):
        m = _FakeMail()
        server.set_sent_folder(m, _FakeStore("X"))        # a store without Sent Items: skipped, no error
        self.assertIsNone(server.sent_folder_of(m))
        server.SENT_COPY_IN_MAILBOX = False

        class Store:
            def GetDefaultFolder(self, code):
                raise AssertionError("must not be asked")
        server.set_sent_folder(m, Store())
        self.assertIsNone(server.sent_folder_of(m))

    def test_reply_is_still_written_once(self):
        self.assertTrue(server.SENT_COPY_IN_MAILBOX)       # default on: the reply tests above ran with it


class ToolInventory(unittest.TestCase):
    def test_tools(self):
        tools = asyncio.run(server.mcp.list_tools())
        names = {t.name for t in tools}
        self.assertEqual(len(tools), 33, sorted(names))
        for n in ("outlook_status", "list_mail", "read_mail", "save_mail", "save_attachments", "create_draft",
                  "create_reply_draft", "draft_ready", "send_alert", "delete_mail", "delete_event", "move_mail", "update_contact"):
            self.assertIn(n, names)
        ann = {t.name: t.annotations for t in tools}
        self.assertTrue(ann["read_mail"].read_only_hint and ann["draft_ready"].read_only_hint)
        self.assertTrue(ann["delete_mail"].destructive_hint and ann["delete_event"].destructive_hint)
        self.assertTrue(ann["update_contact"].destructive_hint and ann["move_mail"].destructive_hint)
        self.assertTrue(ann["send_alert"].open_world_hint and ann["create_draft"].open_world_hint)
        self.assertFalse(ann["list_mail"].open_world_hint)

    def test_phase_gate(self):
        real = server.PHASE
        server.PHASE = 1
        try:
            for n in (2, 3, 4):
                with self.assertRaises(server.ToolError):
                    server.require_phase(n)
            server.require_phase(1)
        finally:
            server.PHASE = real


if __name__ == "__main__":
    unittest.main(verbosity=2)
