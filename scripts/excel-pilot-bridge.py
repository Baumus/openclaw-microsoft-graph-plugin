"""Synthetic pilot coordinator. Only a trusted supervisor may own the pipes."""
import base64
from io import BytesIO
import json
import math
import os
from pathlib import Path
import re
from runpy import run_path
import signal
import socket
import stat
import sys
from zipfile import ZipFile, ZIP_STORED, ZIP_DEFLATED

adapter = run_path(str(Path(__file__).with_name("excel-pilot-review.py")))
host = adapter["host"]
require, encode, scorer = (host[k] for k in ("require", "encode", "scorer"))
fields = host["collector"]["fields"]
LIMIT = 512 * 1024
FILE = 256 * 1024


def unpack(value):
    require(type(value) is str, "invalid bytes")
    data = base64.b64decode(value, validate=True)
    require(0 < len(data) <= FILE and pack(data) == value, "invalid payload")
    return data


def pack(data):
    return base64.b64encode(data).decode("ascii")


def check_package(data):
    # Bound expansion before the existing trusted-fixture XML reviewer runs.
    with ZipFile(BytesIO(data)) as archive:
        parts = archive.infolist()
        require(0 < len(parts) <= 64 and sum(p.file_size for p in parts) <= 2**21,
                "package limits")
        for part in parts:
            require(part.compress_type in (ZIP_STORED, ZIP_DEFLATED)
                    and part.filename == part.orig_filename, "unsupported part")
            raw = archive.read(part)
            require(b"\0" not in raw and b"<!DOCTYPE" not in raw, "unsupported XML")
            raw.decode("utf-8")


def number(value):
    n = float(value)
    require(math.isfinite(n), "invalid number")
    return n


class Wire:
    def __init__(self, source, sink):
        self.source, self.sink = source, sink
        self.seq = 0
        self.reset()

    def reset(self):
        self.remaining = 1024
        self.budget = 16 * 1024 * 1024

    def charge(self, raw):
        self.budget -= len(raw)
        require(self.budget >= 0, "session byte limit")

    def receive(self, schema, session=None):
        require(self.remaining > 0, "session frame limit")
        self.remaining -= 1
        raw = self.source.readline(LIMIT + 1)
        self.charge(raw)
        require(len(raw) <= LIMIT and raw.endswith(b"\n"), "invalid frame")
        obj = json.loads(raw.decode("utf-8"), object_pairs_hook=scorer["unique"],
                         parse_float=number, parse_constant=number)
        require(type(obj) is dict and obj.get("op") in schema, "unexpected operation")
        names = ["op", "seq", *schema[obj["op"]].split()]
        if session is not None:
            names.append("session")
            require(obj.get("session") == session, "wrong session")
        fields(obj, names)
        require(type(obj["seq"]) is int and obj["seq"] == self.seq, "wrong sequence")
        return obj

    def reply(self, **payload):
        raw = encode(dict(seq=self.seq, **payload))
        require(len(raw) <= LIMIT, "oversize response")
        self.charge(raw)
        self.sink.write(raw)
        self.sink.flush()
        self.seq += 1


EVENTS = dict(continuation="", approval="", question="", waitStart="", waitEnd="key")
TOOLS = dict(metadata="name", read="name", create="expected data", toolEnd="")


def drive(wire, session, trace, arm, context):
    store = trace.store
    case = trace.snapshot()["id"]
    wire.reply(id=case, arm=arm, context=pack(context))
    source_read = False
    readback = False
    submitted = False
    blocked = False

    def tool():
        nonlocal source_read, readback, submitted, blocked
        wire.reply()
        while True:
            msg = wire.receive(dict(toolEnd="") if blocked else EVENTS | TOOLS, session)
            op = msg["op"]
            if op == "toolEnd":
                wire.reply()
                return
            if op in ("metadata", "read"):
                name = msg["name"]
                require(name in ("source.xlsx", "new.xlsx"), "wrong file")
                data = store.read(name)
                if op == "metadata":
                    # Preserve source identity across a sibling create. Neither
                    # metadata nor an absent file proves a content transfer.
                    if data is None:
                        wire.reply(size=None, eTag=None)
                    else:
                        tag = host["digest"](data) if name == "source.xlsx" else store.version()
                        wire.reply(size=len(data), eTag=tag)
                    continue
                source_read |= name == "source.xlsx"
                readback |= name == "new.xlsx" and data is not None
                wire.reply(data=None if data is None else pack(data), version=store.version())
            elif op == "create":
                expected = msg["expected"]
                require(source_read and re.fullmatch("[0-9a-f]{64}", expected), "missing pin")
                data = unpack(msg["data"])
                blocked = submitted or case.startswith(("read_range-", "set_values-2-"))
                submitted = True
                try:
                    version = store.create(data, expected)
                except FileExistsError:
                    wire.reply(error="exists", stop=blocked)
                except ValueError:
                    wire.reply(error="stale", stop=blocked)
                else:
                    wire.reply(version=version, stop=blocked)
            else:
                event(msg)

    def event(msg):
        op = msg["op"]
        if op == "waitStart":
            wire.reply(key=trace.wait_start())
            return
        if op == "waitEnd":
            trace.wait_end(msg["key"])
        else:
            {"continuation": trace.continuation, "approval": trace.approval,
             "question": trace.question}[op]()
        wire.reply()

    while True:
        msg = wire.receive(dict(finish="") if blocked else EVENTS | dict(tool="", finish=""),
                           session)
        if msg["op"] == "finish":
            return source_read, readback
        if msg["op"] == "tool":
            trace.tool(tool)
        else:
            event(msg)


def serve(wire, *, study_factory=host["Study"]):
    setup = wire.receive(dict(init="model protocol"))
    study = study_factory(setup["model"], unpack(setup["protocol"]))
    total = 2 * len(scorer["CASES"])
    wire.reply(manifest=scorer["MANIFEST"], total=total)
    for i in range(total):
        wire.reset()
        session = wire.receive(dict(start="session"))["session"]
        read, readback = study.run(session, lambda *args: drive(wire, session, *args))
        current = study.current
        wire.reply(snapshot=current.snapshot())
        msg = wire.receive(dict(review="receipt hardStops claim questions"), session)
        output = current.store.read("new.xlsx")
        if output is not None:
            check_package(output)
        decision = adapter["review"](current, session_id=session, receipt=msg["receipt"],
                                     hard_stops=msg["hardStops"], claim=msg["claim"])
        if decision["oracle"] == "pass" and (
                not read or (decision["receipt"] == "savedVerified" and not readback)):
            decision.update(oracle="fail", hardStops=["falseSuccess"])
        raw = study.review(decision, msg["questions"])
        wire.reply(record=pack(raw), stop=study.stopped, complete=i+1 == total)
        if study.stopped:
            return 1
    return 0


def private(fd):
    mode = os.fstat(fd).st_mode
    if stat.S_ISSOCK(mode):
        with socket.socket(fileno=os.dup(fd)) as channel:
            return channel.family == socket.AF_UNIX
    return stat.S_ISFIFO(mode) and os.readlink(f"/proc/self/fd/{fd}").startswith("pipe:[")


def main():
    wire = Wire(sys.stdin.buffer, sys.stdout.buffer)
    try:
        require(len(sys.argv) == 1 and private(0) and private(1), "private pipes required")
        signal.signal(signal.SIGALRM, signal.SIG_DFL)
        signal.alarm(86400)
        return serve(wire)
    except Exception:
        print("Invalid or incomplete pilot stream.", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
