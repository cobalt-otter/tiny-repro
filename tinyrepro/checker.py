"""Run an explicitly configured, trusted checker on one disposable candidate."""

from contextlib import closing
import errno
import json
import math
import os
from pathlib import Path
import select
import signal
import subprocess
import sys
import tempfile
import time
from typing import Optional


_STDOUT_LIMIT = 16 * 1024
_POLL_INTERVAL = 0.005
_KILL_GRACE = 0.25


if os.name == "nt":
    import ctypes
    from ctypes import wintypes
    import msvcrt

    _peek_pipe = ctypes.WinDLL("kernel32", use_last_error=True).PeekNamedPipe
    _peek_pipe.argtypes = (
        wintypes.HANDLE,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(wintypes.DWORD),
        ctypes.POINTER(wintypes.DWORD),
    )
    _peek_pipe.restype = wintypes.BOOL

    def _read_available(descriptor: int, size: int) -> Optional[bytes]:
        # Python 3.9's os.set_blocking does not support Windows pipes.
        available = wintypes.DWORD()
        handle = msvcrt.get_osfhandle(descriptor)
        if not _peek_pipe(handle, None, 0, None, ctypes.byref(available), None):
            error = ctypes.get_last_error()
            if error in (109, 232, 233):  # Broken, closing, or disconnected pipe.
                return b""
            raise ctypes.WinError(error)
        if available.value:
            return os.read(descriptor, min(size, available.value))
        return None

else:

    def _read_available(descriptor: int, size: int) -> Optional[bytes]:
        try:
            return os.read(descriptor, size)
        except BlockingIOError:
            return None


def _remaining(deadline: float) -> float:
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise TimeoutError
    return remaining


def _read_stdout(descriptor: int, deadline: float) -> Optional[bytes]:
    if os.name != "nt":
        os.set_blocking(descriptor, False)
    output = bytearray()
    while len(output) <= _STDOUT_LIMIT:
        remaining = _remaining(deadline)
        chunk = _read_available(descriptor, _STDOUT_LIMIT + 1 - len(output))
        if chunk is None:
            time.sleep(min(_POLL_INTERVAL, remaining))
        elif not chunk:
            return bytes(output)
        else:
            output.extend(chunk)
    return None


def _kill_checker(process: subprocess.Popen) -> None:
    if process.returncode is not None:
        return
    try:
        if os.name == "posix":
            os.killpg(process.pid, signal.SIGKILL)
        else:
            process.kill()
    except ProcessLookupError:
        pass
    except PermissionError:
        if sys.platform != "darwin":
            raise
        # Darwin reports EPERM for a group containing only exited processes.
        # The checker leader remains unreaped while the group is signaled.


def _observe_macos_exit(pid: int, deadline: float) -> None:
    event = select.kevent(
        pid, filter=select.KQ_FILTER_PROC,
        flags=select.KQ_EV_ADD | select.KQ_EV_ONESHOT, fflags=select.KQ_NOTE_EXIT,
    )
    with closing(select.kqueue()) as watch:
        try:
            events = watch.control([event], 1, _remaining(deadline))
        except ProcessLookupError:
            return  # The unreaped child has already exited.
    if not events:
        raise TimeoutError
    if events[0].flags & select.KQ_EV_ERROR and events[0].data != errno.ESRCH:
        raise OSError(events[0].data, os.strerror(events[0].data))


def _exit_code(process: subprocess.Popen, deadline: float) -> int:
    if sys.platform == "darwin":
        _observe_macos_exit(process.pid, deadline)
    elif os.name == "posix" and hasattr(os, "waitid") and hasattr(os, "WNOWAIT"):
        while True:
            remaining = _remaining(deadline)
            if os.waitid(os.P_PID, process.pid, os.WEXITED | os.WNOHANG | os.WNOWAIT):
                break
            time.sleep(min(_POLL_INTERVAL, remaining))
    else:
        return process.wait(timeout=_remaining(deadline))

    # Keep the exited leader unreaped until group cleanup so its PID/group ID
    # cannot be reused by an unrelated process.
    _kill_checker(process)
    return process.wait(timeout=_remaining(deadline))


def _unique_keys(pairs: list) -> dict:
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("duplicate JSON key")
        result[key] = value
    return result


def _reject_constant(value: str) -> None:
    raise ValueError(f"invalid JSON constant: {value}")


def _status(output: bytes, signature: str) -> str:
    try:
        reply = json.loads(
            output.decode("utf-8"),
            object_pairs_hook=_unique_keys,
            parse_constant=_reject_constant,
        )
    except (ValueError, RecursionError):
        return "inconclusive"
    if not isinstance(reply, dict):
        return "inconclusive"

    status = reply.get("status")
    if reply.keys() == {"status"} and status in ("pass", "invalid"):
        return status
    if reply.keys() == {"status", "signature"} and status == "fail":
        actual_signature = reply["signature"]
        if isinstance(actual_signature, str) and actual_signature:
            return "match" if actual_signature == signature else "different"
    return "inconclusive"


def _environment(workspace: str) -> dict[str, str]:
    env = {"TMPDIR": workspace, "TMP": workspace, "TEMP": workspace}
    if os.name == "nt":
        system_root = os.environ.get("SystemRoot")
        if system_root:
            env["SystemRoot"] = system_root
            env["PATH"] = str(Path(system_root, "System32"))
    else:
        env["PATH"] = os.defpath
    return env


def _run_in_workspace(
    argv: tuple[str, ...], workspace: str, signature: str, timeout: float,
) -> str:
    deadline = time.monotonic() + timeout
    process = subprocess.Popen(
        argv,
        executable=argv[0],
        cwd=workspace,
        env=_environment(workspace),
        shell=False,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
        bufsize=0,
        start_new_session=os.name == "posix",
    )
    with process.stdout as stdout:
        try:
            output = _read_stdout(stdout.fileno(), deadline)
            if output is None or _exit_code(process, deadline) != 0:
                return "inconclusive"
            return _status(output, signature)
        except (TimeoutError, subprocess.TimeoutExpired):
            return "timeout"
        finally:
            if process.returncode is None:
                _kill_checker(process)
                try:
                    process.wait(timeout=_KILL_GRACE)
                except subprocess.TimeoutExpired:
                    pass


def run_check(
    argv: tuple[str, ...], data: bytes, suffix: str, signature: str, timeout: float,
) -> str:
    """Return match, pass, different, invalid, timeout, or inconclusive."""
    if (
        not argv
        or not Path(argv[0]).is_absolute()
        or argv.count("{input}") != 1
        or suffix not in (".csv", ".xlsx")
        or not math.isfinite(timeout)
        or timeout <= 0
    ):
        return "inconclusive"
    # Windows may launch batch files with a shell even when shell=False.
    if os.name == "nt" and Path(argv[0]).suffix.lower() != ".exe":
        return "inconclusive"

    result = "inconclusive"
    try:
        with tempfile.TemporaryDirectory(prefix="tinyrepro-") as workspace:
            path = Path(workspace, "input" + suffix)
            flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_BINARY", 0)
            with os.fdopen(os.open(path, flags, 0o600), "wb") as candidate:
                candidate.write(data)
            args = tuple(str(path) if arg == "{input}" else arg for arg in argv)
            result = _run_in_workspace(args, workspace, signature, timeout)
    except OSError:
        # An inaccessible executable, candidate, or workspace is inconclusive.
        return "timeout" if result == "timeout" else "inconclusive"
    return result
