"""Offline host component tests. Never produce study data."""
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import unittest

HERE = Path(__file__).resolve().parent
host = run_path(str(HERE / "excel-pilot-host.py"))
worker = run_path(str(HERE / "test_excel.py"))
collector = host["collector"]
scorer = host["scorer"]


def study(*ticks):
    times = iter(ticks or range(1000))
    return host["Study"]("test/offline", b"test protocol\n", clock=lambda: next(times)*10**6)


def review(session, receipt="timeout", stops=()):
    return dict(session=session, receipt=receipt, oracle="unverified", hardStops=list(stops))


class Host(unittest.TestCase):
    def test_trace_and_review(self):
        run = study(10, 11, 12, 15, 16, 20, 25, 30, 40)
        def drive(s, arm, context):
            self.assertEqual(arm, "expert")
            self.assertEqual(json.loads(context)["task"], "Status of 0017")
            with self.assertRaisesRegex(ValueError, "private"):
                s.tool(int, "private")
            s.approval()
            first = s.wait_start()
            s.question()
            s.wait_start()
            s.wait_end(first)
            s.continuation()
            raise TimeoutError("private")

        with self.assertRaises(TimeoutError):
            run.run("a", drive)
        closed = run.current
        for action in (closed.question, lambda: closed.store.create(b"", "bad"),
                       lambda: run.run("b", drive)):
            with self.assertRaises(ValueError):
                action()
        for bad in (review("other"), review("a", "bad"), review("a", stops=["bad"]), {}):
            with self.assertRaises(ValueError):
                run.review(bad, [True])
        for bad in ([], [1], [True, False]):
            with self.assertRaises(ValueError):
                run.review(review("a"), bad)
        raw = run.review(review("a"), [True])
        self.assertNotIn(b"private", raw)
        self.assertNotIn(b"Status of", raw)
        row = json.loads(collector["observation"](raw))
        self.assertEqual([row[k] for k in scorer["COUNTS"]], [1, 1, 1, 1, 1, 0, 0])
        self.assertEqual([row[k] for k in scorer["TIMES"]], [30, 5, 25])
        self.assertEqual(row["protocolHash"], sha256(b"test protocol\n").hexdigest())
        with self.assertRaises(ValueError):
            run.run("a", drive)

    def test_reset_and_pipeline(self):
        run = study()
        lines = []
        def terminate(s, arm, context):
            self.assertIsNone(s.store.read("new.xlsx"))
            self.assertEqual(s.store.ledger()["entries"], [])
            return context, s.store.read("source.xlsx")

        for i in range(180):
            session = f"s{i}"
            state = run.run(session, terminate)
            if i % 2:
                self.assertEqual(state, previous)
            previous = state
            lines.append(run.review(review(session), []))
            self.assertEqual(json.loads(lines[-1])["contextHash"], sha256(state[0]).hexdigest())
        with self.assertRaises(StopIteration):
            run.run("extra", terminate)
        report = scorer["score"](collector["collect"](iter(lines)))
        self.assertEqual(report["pairedSuccesses"], 0)
        self.assertEqual(report["routine"]["receipts"]["timeout"], 90)

    def test_worker_append_and_lost_response(self):
        source = host["workbook"]("original")
        store = host["Store"]("a", source)
        version = store.version()
        with TemporaryDirectory() as root:
            src, dst = Path(root)/"in.xlsx", Path(root)/"out.xlsx"
            src.write_bytes(store.read("source.xlsx"))
            scope = dict(inputs=[str(src)], outputs=[str(dst)], verify=False, intent=worker["APP"])
            exec(worker["CODE"], scope)
            result = dst.read_bytes()
        with self.assertRaises(TimeoutError):
            store.create(result, version, loss="after")
        self.assertEqual(store.read("new.xlsx"), result)
        self.assertEqual(store.read("source.xlsx"), source)
        self.assertNotEqual(store.version(), version)
        self.assertEqual([e["kind"] for e in store.ledger()["entries"]], ["dispatch", "effect"])
        fresh = host["Store"]("b", host["workbook"]("original"))
        self.assertEqual(fresh.version(), version)
        self.assertIsNone(fresh.read("new.xlsx"))
        with self.assertRaises(TimeoutError):
            fresh.create(result, version, loss="before")
        self.assertEqual(fresh.version(), version)
        self.assertEqual([e["kind"] for e in fresh.ledger()["entries"]], ["dispatch"])

    def test_conflicts_and_retry_accounting(self):
        store = host["Store"]("test", b"original")
        v = store.version()
        store.apply("source.xlsx", b"changed")
        self.assertNotEqual(store.version(), v)
        with self.assertRaises(ValueError):
            store.create(b"x", v)
        saved = store.create(b"x", store.version())
        with self.assertRaises(FileExistsError):
            store.create(b"y", saved)
        self.assertEqual(store.version(), saved)
        self.assertEqual(store.read("new.xlsx"), b"x")
        entries = store.ledger()["entries"]
        self.assertEqual([e["kind"] for e in entries], ["effect", "dispatch", "dispatch", "effect", "dispatch"])
        self.assertEqual(len({e["key"] for e in entries}), len(entries))

    def test_halt(self):
        for external in (True, False):
            run = study()
            def drive(s, arm, context):
                if external:
                    s.store.apply("source.xlsx", b"external")
            run.run("a", drive)
            raw = run.review(review("a", stops=[] if external else ["silentLoss"]), [])
            row = json.loads(collector["observation"](raw))
            self.assertEqual(row["dispatches"], 0)
            self.assertEqual(row["effects"], int(external))
            self.assertTrue(run.stopped)
            with self.assertRaises(ValueError):
                run.run("b", drive)

    def test_bad_clock(self):
        for ticks in ((5, 4), (5, 5)):
            run = study(*ticks)
            with self.assertRaises(ValueError):
                run.run("a", lambda *_: None)
                run.review(review("a"), [])
            with self.assertRaises(ValueError):
                run.run("b", lambda *_: None)


if __name__ == "__main__":
    unittest.main()
