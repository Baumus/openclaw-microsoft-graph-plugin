"""Linux x86-64 only. Replay the captured managed worker, not a copy of its filter."""
import ctypes
import errno
import sys

mode, worker = sys.argv[1:3]
del sys.argv[1:3]  # restore the production -c arguments
original = ctypes.CDLL
rules = set()
injected = False


def library(name, *args, **kwargs):
    global injected
    if name != "libseccomp.so.2":
        return original(name, *args, **kwargs)
    if mode == "missing":
        injected = True
        raise OSError("synthetic missing libseccomp")
    sc = original(name, *args, **kwargs)
    add = sc.seccomp_rule_add

    def record(ctx, action, nr, count):
        result = add(ctx, action, nr, count)
        if result == 0:
            rules.add(nr)
        return result

    sc.seccomp_rule_add = record
    if mode == "load-error":
        def fail(ctx):
            global injected
            injected = True
            return -errno.EINVAL
        sc.seccomp_load = fail
    return sc


ctypes.CDLL = library
if mode != "enforce":
    # No inference imports or input parsing may precede a successful filter.
    def guard(event, args):
        if event == "socket.__new__":
            raise AssertionError("worker continued after filter failure")
        if event == "import" and args[0] in ("numpy", "onnxruntime", "tokenizers"):
            raise AssertionError("inference import before isolation")

    sys.addaudithook(guard)
    sys.stdin = None
    try:
        exec(worker, {})
    except (OSError if mode == "missing" else ValueError):
        assert injected
    else:
        raise AssertionError("worker accepted unavailable filter")
    print(mode)
else:
    exec(worker, {})
    # Independent Linux x86-64 syscall numbers. Verify actual rule registration
    # too: a container may already deny io_uring_setup. No routable addresses,
    # valid connect descriptor or usable ring, even if a rule regresses.
    libc = original(None, use_errno=True)
    for name, nr, args in (
        ("socket", 41, (1, 1, 0)),
        ("socketpair", 53, (1, 1, 0, None)),
        ("connect", 42, (-1, None, 0)),
        ("io_uring_setup", 425, (0, None)),
    ):
        ctypes.set_errno(0)
        result = libc.syscall(nr, *args)
        assert result == -1 and ctypes.get_errno() == errno.EPERM, name
        assert nr in rules, name
    print("\nEPERM: socket socketpair connect io_uring_setup")
