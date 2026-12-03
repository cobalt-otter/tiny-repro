import os
from pathlib import Path
import sys
import tempfile
import textwrap
import time
import unittest
from unittest.mock import patch

from tinyrepro.checker import run_check


DATA = b"code,value\r\n01,example\r\n"
SIGNATURE = "E-01"


class CheckRunnerTests(unittest.TestCase):
    def run_checker(self, source, *args, timeout=3.0):
        argv = (sys.executable, "-B", "-c", textwrap.dedent(source), "{input}", *args)
        return run_check(argv, DATA, ".csv", SIGNATURE, timeout)

    def run_reply(self, payload, *, exit_code=0):
        return self.run_checker(
            f"import sys; sys.stdout.buffer.write({payload!r}); sys.exit({exit_code})"
        )

    def test_requires_exact_failure_signature(self):
        for payload, expected in (
            (b'{"status":"fail","signature":"E-01"}\r\n', "match"),
            (b'{"status":"fail","signature":"E-1"}', "different"),
            (b'{"status":"fail","signature":"e-01"}', "different"),
            (b'{"status":"fail","signature":"E-01 "}', "different"),
            (b'{"status":"pass"}', "pass"),
            (b'{"status":"invalid"}', "invalid"),
        ):
            with self.subTest(payload=payload):
                self.assertEqual(self.run_reply(payload), expected)

    def test_refuses_ambiguous_or_malformed_reply(self):
        valid = b'{"status":"fail","signature":"E-01"}'
        for payload in (
            b"",
            b"\xff",
            b"\xef\xbb\xbf" + valid,
            b"debug: " + valid,
            valid + valid,
            b'{"status":"pass","status":"fail","signature":"E-01"}',
            b'{"status":"fail","signature":"E-1","signature":"E-01"}',
            b'{"status":"fail","signature":"E-01","detail":42}',
            b'{"status":"fail","signature":1}',
            b'{"status":"fail","signature":""}',
            b'{"status":"pass","signature":"E-01"}',
            b'{"status":"invalid","reason":"parse error"}',
            b'{"status":"unknown"}',
            b'{"status":NaN}',
            b"[" + valid + b"]",
            b"[" * 2000 + b"0" + b"]" * 2000,
        ):
            with self.subTest(payload=payload[:80]):
                self.assertEqual(self.run_reply(payload), "inconclusive")

    def test_nonzero_exit_with_matching_stdout_is_inconclusive(self):
        reply = b'{"status":"fail","signature":"E-01"}'
        self.assertEqual(self.run_reply(reply, exit_code=7), "inconclusive")

    def test_stderr_does_not_supply_or_override_result(self):
        failure = '{"status":"fail","signature":"E-01"}'
        source = f"import sys; print({failure!r}, file=sys.stderr)"
        self.assertEqual(self.run_checker(source), "inconclusive")
        self.assertEqual(self.run_checker(source + """; print('{"status":"pass"}')"""), "pass")

    def test_exact_workspace_copy_and_clean_environment(self):
        source = """
            import os
            from pathlib import Path
            import sys

            candidate = Path(sys.argv[1])
            assert candidate.parent.resolve() == Path.cwd().resolve()
            assert candidate.name == "input.csv"
            assert candidate.read_bytes() == b"code,value\\r\\n01,example\\r\\n"
            assert sys.argv[2] == 'a literal & | $ argument'
            assert sys.stdin.read() == ""
            assert "TINYREPRO_TEST_SENTINEL" not in os.environ
            assert Path(os.environ["TMPDIR"]).resolve() == Path.cwd().resolve()
            assert [item.name for item in Path.cwd().iterdir()] == ["input.csv"]
            candidate.write_bytes(b"mutated copy")
            Path("checker-created").touch()
            print('{"status":"fail","signature":"E-01"}')
        """
        with patch.dict(os.environ, {"TINYREPRO_TEST_SENTINEL": "synthetic"}):
            for _ in range(2):
                self.assertEqual(self.run_checker(source, "a literal & | $ argument"), "match")
        self.assertEqual(DATA, b"code,value\r\n01,example\r\n")

    @unittest.skipUnless(os.name == "posix", "POSIX mode bits")
    def test_private_workspace_and_candidate_mode(self):
        self.assertEqual(self.run_checker("""
            from pathlib import Path
            import stat
            import sys

            for path in (Path.cwd(), Path(sys.argv[1])):
                assert stat.S_IMODE(path.stat().st_mode) & 0o077 == 0
            print('{"status":"pass"}')
        """), "pass")

    def test_unavailable_executable_is_inconclusive(self):
        with tempfile.TemporaryDirectory() as folder:
            argv = (str(Path(folder, "missing.exe")), "{input}")
            self.assertEqual(run_check(argv, DATA, ".csv", SIGNATURE, 1), "inconclusive")

    def test_timeout_with_valid_reply_and_running_checker(self):
        started = time.monotonic()
        outcome = self.run_checker("""
            import time

            print('{"status":"fail","signature":"E-01"}', flush=True)
            time.sleep(5)
        """, timeout=0.25)
        self.assertEqual(outcome, "timeout")
        self.assertLess(time.monotonic() - started, 2)

    def test_stdout_response_limit_includes_trailing_whitespace(self):
        reply = b'{"status":"pass"}'
        at_limit = reply + b" " * (16 * 1024 - len(reply))
        self.assertEqual(self.run_reply(at_limit), "pass")
        self.assertEqual(self.run_reply(at_limit + b" "), "inconclusive")

    def test_endless_stdout_is_inconclusive_before_deadline(self):
        started = time.monotonic()
        outcome = self.run_checker("""
            import os
            import sys

            while True:
                os.write(sys.stdout.fileno(), b"x" * 65536)
        """)
        self.assertEqual(outcome, "inconclusive")
        self.assertLess(time.monotonic() - started, 2.75)

    def test_child_holding_stdout_cannot_keep_runner_waiting(self):
        started = time.monotonic()
        outcome = self.run_checker("""
            import subprocess
            import sys

            subprocess.Popen([sys.executable, "-B", "-c", "import time; time.sleep(3)"],
                             stdout=sys.stdout)
            print('{"status":"fail","signature":"E-01"}', flush=True)
        """, timeout=0.5)
        self.assertEqual(outcome, "timeout")
        self.assertLess(time.monotonic() - started, 2)

    @unittest.skipUnless(os.name == "posix", "POSIX process groups and file locks")
    def test_posix_cleanup_stops_child_after_successful_reply(self):
        import fcntl

        with tempfile.TemporaryDirectory() as folder:
            lock_path = Path(folder, "child.lock")
            child = """
                import fcntl
                from pathlib import Path
                import sys
                import time

                with open(sys.argv[1], "w") as lock:
                    fcntl.flock(lock, fcntl.LOCK_EX)
                    Path(sys.argv[1] + ".ready").touch()
                    time.sleep(5)
            """
            source = f"""
                from pathlib import Path
                import subprocess
                import sys
                import time

                subprocess.Popen([sys.executable, "-B", "-c", {textwrap.dedent(child)!r},
                                  sys.argv[2]], stdout=subprocess.DEVNULL)
                while not Path(sys.argv[2] + ".ready").exists():
                    time.sleep(0.01)
                print('{{"status":"pass"}}', flush=True)
            """
            self.assertEqual(self.run_checker(source, str(lock_path)), "pass")
            with lock_path.open() as lock:
                deadline = time.monotonic() + 1
                while True:
                    try:
                        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
                        break
                    except BlockingIOError:
                        if time.monotonic() >= deadline:
                            self.fail("checker left its background process running")
                        time.sleep(0.01)


if __name__ == "__main__":
    unittest.main()
