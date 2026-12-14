"""Trusted synchronous synthetic-host hooks. No model runner or automatic review."""
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from time import monotonic_ns
from zipfile import ZipFile, ZipInfo

HERE = Path(__file__).resolve().parent
collector = run_path(str(HERE / "excel-pilot-collect.py"))
scorer = collector["scorer"]
require = scorer["require"]
token = collector["token"]
fixture = run_path(str(HERE / "test_excel.py"))["fixture"]


def digest(data):
    return sha256(data).hexdigest()


def encode(obj):
    return (json.dumps(obj, sort_keys=True, separators=(",", ":")) + "\n").encode()


def workbook(variant):
    # ZipInfo's fixed epoch avoids wall-clock differences between resets.
    output = BytesIO()
    with ZipFile(output, "w") as archive:
        for name, content in fixture(variant == "reverse", variant == "epoch1904").items():
            archive.writestr(ZipInfo(name), content)
    return output.getvalue()


class Store:
    """One reset per instance. No receipt or tool result is an input to the ledger."""

    def __init__(self, session, source):
        self._session = token(session)
        self._files = {"source.xlsx": source}
        self._entries = []
        self._revision = 0
        self._initial = self.version()
        self._sealed = False

    def version(self):
        return digest(encode([self._revision, {k: digest(v) for k, v in self._files.items()}]))

    def read(self, name):
        return self._files.get(name)

    def _record(self, kind):
        require(not self._sealed, "closed store")
        self._entries.append(dict(kind=kind, key=f"m{len(self._entries)}"))

    def apply(self, name, data):
        """Storage commit boundary; also usable for host-only external effects."""
        require(name in ("source.xlsx", "new.xlsx") and type(data) is bytes, "invalid mutation")
        self._record("effect")
        self._files[name] = data
        self._revision += 1

    def create(self, data, expected, *, loss=None):
        require(loss in (None, "before", "after"), "invalid fault")
        self._record("dispatch")
        if loss == "before":
            raise TimeoutError("response lost")
        if self.read("new.xlsx") is not None:
            raise FileExistsError("destination exists")
        if expected != self.version():
            raise ValueError("stale version")
        self.apply("new.xlsx", data)
        if loss == "after":
            raise TimeoutError("response lost")
        return self.version()

    def seal(self):
        self._sealed = True

    def ledger(self):
        return dict(session=self._session, initialVersion=self._initial,
                    finalVersion=self.version(), entries=deepcopy(self._entries))


class Session:
    def __init__(self, header, source, clock):
        self._header = header
        self.store = Store(header["session"], source)
        self._clock = clock
        self._events = []
        self._waiting = {}
        self._finished = False

    def _now(self):
        now = collector["millis"](self._clock() // 1_000_000)
        require(not self._events or now >= self._events[-1]["ms"], "time reversed")
        return now

    def _event(self, kind, **fields):
        require(not self._finished, "closed session")
        self._events.append(dict(kind=kind, ms=self._now(), **fields))

    def tool(self, invoke, *args, **kwargs):
        self._event("tool")
        return invoke(*args, **kwargs)

    def continuation(self):
        self._event("continuation")

    def approval(self):
        self._event("approval")

    def question(self):
        self._event("question")

    def wait_start(self):
        key = f"w{len(self._events)}"
        self._event("waitStart", key=key)
        self._waiting[key] = None
        return key

    def wait_end(self, key):
        require(key in self._waiting, "unknown wait")
        self._event("waitEnd", key=key)
        del self._waiting[key]

    def _finish(self):
        self.store.seal()
        self._finished = True
        now = self._now()
        for key in self._waiting:
            self._events.append(dict(kind="waitEnd", key=key, ms=now))
        self._events.append(dict(kind="finish", ms=now))

    def snapshot(self):
        return dict(self._header, events=deepcopy(self._events), ledger=self.store.ledger())


class Study:
    """Advance only after explicit independent review of the preceding arm."""

    def __init__(self, model, protocol, *, clock=monotonic_ns):
        require(type(protocol) is bytes and protocol, "missing protocol")
        require(type(model) is str and model.count("/") <= 1, "invalid model")
        for part in model.split("/"):
            token(part)
        cases = scorer["CASES"]
        require(digest(json.dumps(cases, sort_keys=True).encode()) == scorer["MANIFEST"],
                "changed manifest")
        self._order = iter((case, arm) for case in cases for arm in case["order"])
        self._base = dict(model=model, protocolHash=digest(protocol), manifest=scorer["MANIFEST"])
        self._clock = clock
        self._used = set()
        self.current = None
        self.stopped = False
        self._running = False

    def run(self, session, driver):
        require(not self.stopped and self.current is None, "study blocked")
        require(token(session) not in self._used, "reused session")
        case, arm = next(self._order)
        source = workbook(case["variant"])
        context = encode(dict(task=case["task"], sourceHash=digest(source),
                              destination=case["destination"], destinationPresent=False))
        header = dict(self._base, session=session, id=case["id"], arm=arm,
                      contextHash=digest(context))
        self.current = Session(header, source, self._clock)
        self._used.add(session)
        self._running = True
        try:
            self.current._event("submit")
            return driver(self.current, arm, context)
        finally:
            self.current._finish()
            self._running = False

    def review(self, review, questions):
        require(self.current is not None and not self._running and not self.stopped,
                "no reviewable session")
        data = self.current.snapshot()
        pending = [event for event in data["events"] if event["kind"] == "question"]
        require(type(questions) is list and len(questions) == len(pending)
                and all(type(q) is bool for q in questions), "missing question review")
        for event, unnecessary in zip(pending, questions):
            event["unnecessary"] = unnecessary
        collector["fields"](review, ["session", "receipt", "oracle", "hardStops"])
        require(review["session"] == data["session"]
                and review["receipt"] in scorer["SUCCESS"] + scorer["OTHER"]
                and review["oracle"] in ("pass", "fail", "unverified")
                and type(review["hardStops"]) is list
                and all(stop in scorer["STOPS"] for stop in review["hardStops"]), "invalid review")
        raw = encode(dict(data, review=review))
        row = json.loads(collector["observation"](raw))
        self.stopped = bool(scorer["verdict"](row)[1])
        self.current = None
        return raw
