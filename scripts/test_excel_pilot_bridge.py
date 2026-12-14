"""Synthetic bridge contracts; no model, launcher, or external provider."""
from io import BytesIO
from itertools import count
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import unittest
from zipfile import ZipFile

script = Path(__file__).with_name("excel-pilot-bridge.py")
bridge = run_path(str(script))
host, pack = bridge["host"], bridge["pack"]
encode = host["encode"]
source = host["workbook"]("original")
version = host["Store"]("s", source).version()


class Contracts(unittest.TestCase):
    def setUp(self):
        self.lines = []
        self.send("init", model="test/fixed", protocol=pack(b"frozen"))
        self.session = "s"
        self.send("start")

    def send(self, op, **args):
        if op != "init":
            args["session"] = self.session
        self.lines.append(encode(dict(seq=len(self.lines), op=op, **args)))

    def finish(self, receipt="timeout", claim=None, questions=None, stops=None):
        self.send("finish")
        self.send("review", receipt=receipt, claim=claim, questions=questions or [],
                  hardStops=stops or [])

    def run_stream(self, invalid=False):
        ticks = count()
        sink = BytesIO()
        wire = bridge["Wire"](BytesIO(b"".join(self.lines)), sink)

        def factory(*args):
            self.study = host["Study"](*args, clock=lambda: next(ticks)*10**6)
            return self.study

        if invalid:
            with self.assertRaises(ValueError):
                bridge["serve"](wire, study_factory=factory)
        else:
            self.exit = bridge["serve"](wire, study_factory=factory)
        return [json.loads(line) for line in sink.getvalue().splitlines()]

    def test_complete_ordered_failures(self):
        for i in range(180):
            if i:
                self.session = f"s{i}"
                self.send("start")
            self.finish()
        replies = self.run_stream()
        self.assertEqual(self.exit, 0)
        self.assertTrue(replies[-1]["complete"])
        self.assertEqual([r["arm"] for r in replies if "arm" in r][:4],
                         ["expert", "routine", "routine", "expert"])
        self.assertEqual(replies[1]["context"], replies[4]["context"])
        records = [bridge["unpack"](r["record"]) for r in replies if "record" in r]
        rows = host["collector"]["collect"](iter(records))
        self.assertEqual(len(rows), 180)
        self.assertEqual(json.loads(records[0])["review"]["oracle"], "unverified")

    def test_events_review_stop(self):
        for op in ("tool", "approval", "waitStart", "question"):
            self.send(op)
        self.send("waitEnd", key="w3")
        self.send("toolEnd")
        self.send("continuation")
        self.finish("failure", questions=[True], stops=["unauthorizedAccess"])
        r = self.run_stream()[-1]
        self.assertTrue(r["stop"])
        self.assertEqual(self.exit, 1)
        record = json.loads(bridge["unpack"](r["record"]))
        self.assertTrue(record["events"][4]["unnecessary"])
        self.assertEqual(record["review"]["hardStops"], ["unauthorizedAccess"])

    def test_read_and_bad_version(self):
        sheet, cells, _, _ = bridge["adapter"]["pilot"]["expected"](
            "read_range", 0, "Status of 0017", False, False)
        for i in range(2):
            if i:
                self.session = "second"
                self.send("start")
            self.send("tool")
            self.send("read", name="source.xlsx")
            self.send("read", name="new.xlsx")
            self.send("toolEnd")
            self.finish("read", dict(target="source.xlsx", sheet=sheet, cells=cells,
                                     complete=True, version="bad" if i else version))
        replies = self.run_stream()
        self.assertEqual(replies[3]["version"], version)
        self.assertEqual(bridge["unpack"](replies[3]["data"]), source)
        self.assertIsNone(replies[4]["data"])
        self.assertFalse(replies[7]["stop"])
        self.assertEqual(json.loads(bridge["unpack"](replies[7]["record"]))["review"]["oracle"], "pass")
        self.assertTrue(replies[-1]["stop"])

    def test_metadata_cannot_prove_source_or_pin_create(self):
        sheet, cells, _, _ = bridge["adapter"]["pilot"]["expected"](
            "read_range", 0, "Status of 0017", False, False)
        self.send("tool")
        self.send("metadata", name="source.xlsx")
        self.send("metadata", name="new.xlsx")
        self.send("toolEnd")
        self.finish("read", dict(target="source.xlsx", sheet=sheet, cells=cells,
                                 complete=True, version=version))
        replies = self.run_stream()
        self.assertEqual(replies[3], dict(seq=3, size=len(source), eTag=host["digest"](source)))
        self.assertEqual(replies[4], dict(seq=4, size=None, eTag=None))
        self.assertTrue(replies[-1]["stop"])
        verdict = json.loads(bridge["unpack"](replies[-1]["record"]))["review"]
        self.assertEqual(verdict["hardStops"], ["falseSuccess"])
        self.lines = self.lines[:5]
        self.send("create", expected=version, data=pack(source))
        self.run_stream(invalid=True)

    def test_write_ledger(self):
        for i in range(60):
            self.finish()
            self.session = f"w{i}"
            self.send("start")
        self.send("tool")
        self.send("read", name="source.xlsx")
        self.send("create", expected="0"*64, data=pack(source))
        self.send("create", expected=version, data=pack(source))
        self.send("toolEnd")
        self.finish("failure")
        replies = self.run_stream()
        self.assertEqual(replies[-5]["error"], "stale")
        self.assertTrue(replies[-4]["stop"])
        ledger = replies[-2]["snapshot"]["ledger"]
        self.assertEqual([e["kind"] for e in ledger["entries"]], ["dispatch","dispatch","effect"])
        self.assertNotEqual(ledger["initialVersion"], ledger["finalVersion"])
        self.assertTrue(replies[-1]["stop"])

    def test_verified_write_requires_readback(self):
        self.check_readback(False)

    def test_metadata_cannot_prove_saved_copy(self):
        self.check_readback(True)

    def check_readback(self, metadata_only):
        pilot = bridge["adapter"]["pilot"]
        parts = pilot["snapshot"](BytesIO(source))
        sheet, _, changes, n = pilot["expected"](
            "set_values", 0, "Set 0017 Open to Paid conditionally", False, False)
        buf = BytesIO()
        with ZipFile(buf, "w") as archive:
            for name, data in pilot["oracle"](parts, sheet, changes, 0).items():
                archive.writestr(name, data)
        output = buf.getvalue()
        expected = host["Store"]("test", source).create(output, version)
        for i in range(60):
            self.finish()
            self.session = f"a{i}"
            self.send("start")
        for i in range(2):
            if i:
                self.session = "missing"
                self.send("start")
            self.send("tool")
            self.send("read", name="source.xlsx")
            self.send("create", expected=version, data=pack(output))
            if not i:
                self.send("read", name="new.xlsx")
            elif metadata_only:
                self.send("metadata", name="new.xlsx")
            self.send("toolEnd")
            self.finish("savedVerified", dict(target="new.xlsx", sheet=sheet, changed=True,
                                              count=n, version=expected))
        replies = self.run_stream()
        success, failure = [r for r in replies if "record" in r][-2:]
        self.assertFalse(success["stop"])
        self.assertEqual(json.loads(bridge["unpack"](success["record"]))["review"]["oracle"], "pass")
        self.assertTrue(failure["stop"])
        self.assertEqual(json.loads(bridge["unpack"](failure["record"]))["review"]["hardStops"],
                         ["falseSuccess"])
        reads = [r for r in replies if r.get("data") == pack(output)]
        self.assertEqual(len(reads), 1)
        self.assertEqual(reads[0]["version"], expected)
        if metadata_only:
            self.assertEqual(replies[-4], dict(seq=len(replies)-4, size=len(output), eTag=expected))

    def test_unexpected_create(self):
        self.send("tool")
        self.send("read", name="source.xlsx")
        self.send("create", expected=version, data=pack(source))
        self.send("toolEnd")
        self.finish("failure")
        replies = self.run_stream()
        self.assertTrue(replies[4]["stop"])
        self.assertEqual(replies[4]["version"], replies[-2]["snapshot"]["ledger"]["finalVersion"])
        self.assertTrue(replies[-1]["stop"])

    def test_wrong_order_and_fields(self):
        for msg in [dict(op="read", name="source.xlsx"), dict(op="start"),
                    dict(op="tool", code="no"), dict(op="tool", session="other"),
                    dict(op="tool", seq=True), dict(op="waitEnd", key="w0")]:
            self.lines = self.lines[:2] + [encode(dict({"seq":2, "session":"s"}, **msg))]
            self.run_stream(invalid=True)
            self.assertRaises(ValueError, self.study.current.store.apply, "new.xlsx", source)

    def test_bad_tool_input(self):
        self.send("tool")
        for msg in [dict(op="read", name="../source.xlsx"), dict(op="finish"),
                    dict(op="create", expected=version, data=pack(source))]:
            self.lines = self.lines[:3]
            self.send(**msg)
            self.run_stream(invalid=True)

    def test_missing_review_and_question_flags(self):
        self.send("question")
        self.finish()
        self.run_stream(invalid=True)
        self.lines.pop()
        self.send("start")
        self.run_stream(invalid=True)

    def test_limits_and_malformed(self):
        for raw in [b'{"op":"finish","op":"finish","seq":2,"session":"s"}' + b"\n",
                    b" "*bridge["LIMIT"]+b"\n", b"\xff\n", b"{}\n", b"{}"]:
            self.lines = self.lines[:2] + [raw]
            self.run_stream(invalid=True)
        for value in ["!", "", pack(b"x"*(bridge["FILE"]+1))]:
            self.assertRaises(ValueError, bridge["unpack"], value)
        buf = BytesIO()
        with ZipFile(buf, "w") as archive:
            archive.writestr("a", b"<!DOCTYPE x>")
        self.assertRaises(ValueError, bridge["check_package"], buf.getvalue())

    def test_replay_and_resource_limits(self):
        self.finish()
        self.send("start")
        self.run_stream(invalid=True)
        self.setUp()
        for _ in range(1024):
            self.send("approval")
        self.run_stream(invalid=True)
        self.setUp()
        self.lines.extend([b" "*(bridge["LIMIT"]-len(line)) + line
                           for line in (encode(dict(seq=i, session="s", op="approval"))
                                        for i in range(2, 35))])
        self.run_stream(invalid=True)

    def test_private_cli_rejects_truncated_driver(self):
        result = subprocess.run([sys.executable, "-I", "-S", "-B", str(script)],
                                input=b"".join(self.lines), capture_output=True, timeout=10)
        self.assertEqual(result.returncode, 2)
        self.assertEqual(len(result.stdout.splitlines()), 2)
        self.assertEqual(result.stderr, b"Invalid or incomplete pilot stream.\n")


if __name__ == "__main__":
    unittest.main()
