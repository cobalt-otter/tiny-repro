"""Command-line interface and release of verified result bundles."""

import argparse
from collections import Counter
import hashlib
import json
import math
import os
from pathlib import Path
import shutil
import stat
import sys
import time

from . import __version__
from .checker import run_check
from .ddmin import ddmin
from .formats import load_bytes
from .report import render_html


INPUT_LIMIT = 8 * 1024 * 1024
OUTCOMES = ("match", "pass", "different", "invalid", "timeout", "inconclusive")


def read_snapshot(path):
    flags = os.O_RDONLY | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_BINARY", 0)
    try:
        fd = os.open(path, flags)
    except (IsADirectoryError, PermissionError):
        # Windows can deny the open before we can inspect the descriptor.
        if Path(path).is_dir():
            raise ValueError("input must be a regular file") from None
        raise
    try:
        if not stat.S_ISREG(os.fstat(fd).st_mode):
            raise ValueError("input must be a regular file")
        with os.fdopen(fd, "rb", closefd=False) as stream:
            data = stream.read(INPUT_LIMIT + 1)
    finally:
        os.close(fd)
    if len(data) > INPUT_LIMIT:
        raise ValueError("input exceeds 8 MiB")
    return data


def checker_argv(arguments, source):
    if not arguments or arguments[0] == "{input}" or arguments.count("{input}") != 1:
        raise ValueError("supply -- EXEC ARG ... with exactly one separate {input} argument")
    if len(arguments) > 128 or sum(map(len, arguments)) > 32768:
        raise ValueError("checker argv exceeds the configured size limit")
    executable = shutil.which(arguments[0])
    if executable is None:
        raise ValueError("checker executable was not found")
    # Keep venv Python symlinks intact. Their invocation path selects the environment.
    program = Path(executable).absolute()
    if program.samefile(source):
        raise ValueError("the input document cannot be the checker executable")
    if os.name == "nt" and program.suffix.lower() != ".exe":
        raise ValueError("use a native executable or an interpreter with a script")
    # Catch a common configuration mistake: using the document as a script.
    name = program.name.lower().removesuffix(".exe")
    interpreters = {"py", "node", "ruby", "perl", "sh", "bash", "zsh", "pwsh", "powershell"}
    before_input = arguments[1:arguments.index("{input}")]
    if (name.startswith(("python", "pypy")) or name in interpreters) and all(
        option.startswith("-") for option in before_input
    ):
        raise ValueError("specify a trusted checker script or module before {input}")
    resolved = [str(program)]
    for arg in arguments[1:]:
        if arg in ("{input}", "") or arg.startswith("-"):
            resolved.append(arg)
            continue
        candidate = Path(arg)
        try:
            is_file = candidate.is_file()
        except OSError:
            is_file = False
        if is_file:
            if candidate.samefile(source):
                raise ValueError("checker argument refers to the original input; pass the disposable {input} candidate instead")
            arg = str(candidate.absolute())
        resolved.append(arg)
    return tuple(resolved)


class BudgetSpent(Exception):
    """The remaining checks are reserved for final verification."""


def reduce_table(table, original, suffix, argv, args):
    counts = Counter({name: 0 for name in OUTCOMES})
    started = time.monotonic()

    def check(data):
        outcome = run_check(argv, data, suffix, args.signature, args.timeout)
        counts[outcome] += 1
        return outcome

    def confirm(data, stage):
        for attempt in (1, 2):
            outcome = check(data)
            if outcome != "match":
                raise ValueError(f"{stage} check {attempt}/2: {outcome}; target signature required")

    rows = tuple(range(table.row_count))
    normalized = table.render(rows)
    confirm(original, "original")
    if normalized != original:
        confirm(normalized, "rebuilt full table")
    best = rows
    unstable = 0

    def reproduces(indices):
        nonlocal best, unstable
        if sum(counts.values()) >= args.max_checks - 2:
            raise BudgetSpent
        data = table.render(indices)
        if check(data) != "match":
            return False
        if sum(counts.values()) >= args.max_checks - 2:
            raise BudgetSpent
        if check(data) != "match":
            unstable += 1
            return False
        best = indices
        return True

    stop = "exhausted"
    try:
        best = ddmin(rows, reproduces)
    except BudgetSpent:
        stop = "budget"
    final = table.render(best)
    # Validate what will actually be written, independently of subprocess output.
    reopened = load_bytes(final, suffix)
    types = table.column_types(best)
    if (reopened.headers != table.headers or reopened.row_count != len(best)
            or reopened.column_types(range(reopened.row_count)) != types):
        raise ValueError("reduced file failed structural verification")
    confirm(final, "final")
    uncertain = unstable or any(counts[k] for k in ("invalid", "timeout", "inconclusive"))
    search = {
        "algorithm": "ddmin", "unit": "data row", "stop": stop,
        "checks": sum(counts.values()), "max_checks": args.max_checks,
        "timeout_seconds_per_check": args.timeout, "outcomes": dict(counts),
        "unstable_candidates": unstable, "final_confirmations": 2,
        "exhausted_without_uncertainty": stop == "exhausted" and not uncertain,
        "one_row_minimal_verified": stop == "exhausted" and not uncertain,
        "elapsed_seconds": round(time.monotonic() - started, 4),
    }
    return final, best, types, search


def describe(data, rows):
    return {"rows": rows, "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()}


def write_bundle(directory, filename, fixture, report, html_document=None):
    # Exclusive directory creation prevents two concurrent runs sharing an output.
    directory.mkdir(mode=0o700)
    created = []
    members = [(filename, fixture), ("report.json", report)]
    if html_document is not None:
        members.append(("report.html",
                        html_document.encode("utf-8") if isinstance(html_document, str) else html_document))
    try:
        for name, content in members:
            path = directory / name
            with path.open("xb") as stream:
                created.append(path)
                stream.write(content)
    except BaseException:
        for path in created:
            path.unlink(missing_ok=True)
        directory.rmdir()
        raise


def cli(arguments):
    parser = argparse.ArgumentParser(
        prog="tinyrepro",
        description="Reduce a CSV or plain XLSX to ordered rows that retain a stable import-check signature.",
        epilog="Append -- EXEC ARG ... '{input}'. The checker receives a disposable copy.",
        allow_abbrev=False,
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("input", type=Path)
    parser.add_argument("--out", type=Path, help="new result directory inside an existing parent")
    parser.add_argument("--key", action="append", default=[], help="exact header to retain (repeatable)")
    parser.add_argument("--signature", required=True, help="exact logical failure identifier")
    parser.add_argument("--timeout", type=float, default=3.0, help="seconds per check (0.05 to 60)")
    parser.add_argument("--max-checks", type=int, default=128, help="all process invocations, including confirmations (6 to 512)")
    parser.add_argument("--verify-only", action="store_true", help="recheck the given fixture twice without writing")
    before, sep, after = arguments, False, []
    if "--" in arguments:
        boundary = arguments.index("--")
        before, sep, after = arguments[:boundary], True, arguments[boundary + 1:]
    args = parser.parse_args(before)
    if not sep:
        parser.error("a checker argv must follow --")
    if not (1 <= len(args.signature) <= 128) or not args.signature.isprintable():
        parser.error("--signature must contain 1–128 printable characters")
    if not math.isfinite(args.timeout) or not 0.05 <= args.timeout <= 60:
        parser.error("--timeout must be between 0.05 and 60 seconds")
    if not 6 <= args.max_checks <= 512:
        parser.error("--max-checks must be between 6 and 512")
    if args.verify_only:
        if args.out is not None or args.key:
            parser.error("--verify-only takes a fixture, signature, timeout and checker")
    elif args.out is None or not args.key:
        parser.error("reduction requires --out and at least one --key")
    elif os.path.lexists(args.out) or not args.out.parent.is_dir():
        parser.error("--out must be a new directory under an existing parent")
    suffix = args.input.suffix.lower()
    if suffix not in (".csv", ".xlsx"):
        raise ValueError("supported inputs are .csv and plain single-sheet .xlsx")
    original = read_snapshot(args.input)
    table = load_bytes(original, suffix)
    if len(set(args.key)) != len(args.key) or any(key not in table.headers for key in args.key):
        raise ValueError("each --key must be a distinct, exact existing header")
    argv = checker_argv(after, args.input)
    if args.verify_only:
        for _ in range(2):
            result = run_check(argv, original, suffix, args.signature, args.timeout)
            if result != "match":
                raise ValueError(f"verification: {result}; target signature required")
        print("Verified the exact signature twice.")
        return 0

    final, rows, types, search = reduce_table(table, original, suffix, argv, args)
    if read_snapshot(args.input) != original:
        raise ValueError("input changed during the run; output withheld")
    filename = "reduced" + suffix
    archive = getattr(__loader__, "archive", None)
    launch = [str(Path(archive).absolute())] if archive else ["-m", "tinyrepro"]
    rerun = [sys.executable, *launch, str(args.out.absolute() / filename),
             "--verify-only", f"--signature={args.signature}", "--timeout", str(args.timeout),
             "--", *argv]
    report = {
        "version": __version__, "signature": args.signature,
        "before": describe(original, table.row_count), "after": describe(final, len(rows)),
        "schema": {"headers": table.headers, "keys": args.key,
                   "types_before": table.column_types(range(table.row_count)), "types_after": types},
        "search": search, "original_data_rows_retained": len(rows),
        "original_data_row_numbers": [i + 1 for i in rows],
        "sharing": "Review before sharing. All headers and retained cells come from the original. "
                   "Report arguments can include local paths or sensitive values.",
        "rerun_argv": rerun, "rerun_working_directory": str(Path.cwd()),
    }
    encoded = (json.dumps(report, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    write_bundle(args.out, filename, final, encoded, render_html(report))
    print(f"{table.row_count} -> {len(rows)} rows; {len(original)} -> {len(final)} bytes; "
          f"{search['checks']} checks; search {search['stop']}.")
    print(f"Saved {filename} and report.json. Review retained original values before sharing.")
    return 0


def main(arguments=None):
    try:
        return cli(list(sys.argv[1:] if arguments is None else arguments))
    except (OSError, ValueError) as exc:
        print(f"tinyrepro: {exc}", file=sys.stderr)
        return 2
