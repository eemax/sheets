"""Exercise the real seed reservation with the long Go run replaced."""

import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import check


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
            if name.startswith("GIT_"):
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
        self.attempt(0)
        os.chdir(other)
        self.attempt(1, 1)
        self.attempt(1, 1)
        os.chdir(self.root)
        self.attempt(1)
        os.chdir(other)
        self.attempt(2)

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
