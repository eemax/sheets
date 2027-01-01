"""Check job selection and seed reservation without running the Go suite."""

import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import check


class Jobs(unittest.TestCase):
    def test_partition(self):
        for package in ("./internal/cli", "./internal/xlsx", "./cmd/sheets"):
            jobs = [args for args, _ in check.ordinary(check.SWEEPS) if args[-1] == package]
            timed = check.TIMED[package].split()
            names = ["Test" + letter + "New" for letter in "AEFPQZ_"]
            names += ["ExampleOpen", "FuzzEdit", *timed]
            for sweep in check.SWEEPS[package]:
                names.extend(sweep.split())
            for name in names:
                def selected(args):
                    return (("-run" not in args or re.match(args[args.index("-run")+1], name))
                            and ("-skip" not in args or not re.match(args[args.index("-skip")+1], name)))
                count = len([args for args in jobs if selected(args)])
                self.assertEqual(count, 0 if name in timed else 1, (package, name))


class Rotation(unittest.TestCase):
    def setUp(self):
        original = Path.cwd()
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(os.chdir, original)
        self.root = Path(tmp.name).resolve()
        os.chdir(self.root)
        # A check called by a hook can inherit its repository's Git paths.
        env = patch.dict(os.environ, SHEETS_RACE_SEED="")
        env.start()
        self.addCleanup(env.stop)
        for name in list(os.environ):
            if name.startswith("GIT_") or name in ("PORTAL_CHECK_STORE", "PORTAL_CHECK_OWNER"):
                del os.environ[name]

    def attempt(self, expected, result=0):
        with patch.object(check, "run", return_value=result) as run:
            self.assertEqual(check.main("full"), result)
            run.assert_called_once_with("full", str(expected))

    @unittest.skipUnless(shutil.which("git"), "requires linked worktrees")
    def test_worktrees(self):
        subprocess.run(["git", "init", "-q"], check=True)
        other = self.root / "other"
        subprocess.run(["git", "worktree", "add", "-q", "--orphan", "-b", "other", other], check=True)
        self.attempt(0, 1)
        self.attempt(0, 1)
        # Simulate interruption between writing the ticket and advancing next.
        (self.root / ".git" / "sheets-race" / "next").unlink()
        os.chdir(other)
        self.attempt(1)
        os.chdir(self.root)
        self.attempt(0, 1)
        self.attempt(0)
        os.chdir(other)
        self.attempt(2, 1)
        os.chdir(self.root)
        self.attempt(3, 1)
        subprocess.run(["git", "worktree", "remove", other], check=True)
        self.attempt(3)  # Retry our own failure before adopting an orphan.
        self.attempt(2)
        self.attempt(4)

    def archive(self, seed, result=0):
        owner = Path.cwd()
        with tempfile.TemporaryDirectory() as archive, patch.dict(
                os.environ, PORTAL_CHECK_OWNER=str(owner)):
            os.chdir(archive)
            try:
                self.attempt(seed, result)
            finally:
                os.chdir(owner)

    @unittest.skipUnless(shutil.which("git"), "requires Git")
    def test_archive_shares_checkout(self):
        subprocess.run(["git", "init", "-q"], check=True)
        self.attempt(0)
        self.archive(1, 1)
        self.archive(1)
        self.attempt(2)

    def test_archive_without_git(self):
        store = self.root / "store"
        store.mkdir()
        with patch.dict(os.environ, PORTAL_CHECK_STORE=str(store)):
            self.archive(0)
            self.archive(1, 1)
            self.archive(1)
            self.archive(2)

    def test_interruption_and_overlap(self):
        with patch("check.subprocess.check_output", side_effect=FileNotFoundError):
            with check.reserve() as active:
                self.assertEqual(Path(active.name).name, "0")
                self.attempt(1)
            # No completion was recorded for the first runner.
            with patch.object(check, "run", side_effect=KeyboardInterrupt):
                with self.assertRaises(KeyboardInterrupt):
                    check.main("full")
            with patch.dict(os.environ, SHEETS_RACE_SEED="8"):
                self.attempt(8)
            self.attempt(0)
            self.attempt(2)
