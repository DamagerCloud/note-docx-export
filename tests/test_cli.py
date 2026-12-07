from __future__ import annotations

import io
import json
import os
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from note_docx_export import __version__, cli


class NoteDocxExportCliTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory(prefix="note-docx-export-cli-test-")
        self.root = Path(self.temporary.name)
        self.environment = {
            key: os.environ.get(key)
            for key in (
                "NOTE_DOCX_EXPORT_SKILL_ROOT",
                "NOTE_DOCX_EXPORT_TMP_DIR",
                "NOTE_DOCX_EXPORT_OUTPUT_IN_VAULT",
            )
        }
        self.tempdir = tempfile.tempdir

    def tearDown(self) -> None:
        for key, value in self.environment.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        tempfile.tempdir = self.tempdir
        self.temporary.cleanup()

    def test_version(self) -> None:
        stdout = io.StringIO()
        with redirect_stdout(stdout):
            exit_code = cli.main(["--version"])
        self.assertEqual(exit_code, 0)
        self.assertEqual(stdout.getvalue().strip(), __version__)

    def test_install_skill_copies_required_payload(self) -> None:
        vault = self.root / "vault"
        vault.mkdir()
        stdout = io.StringIO()
        with redirect_stdout(stdout):
            exit_code = cli.main(["install-skill", "--vault", str(vault)])
        self.assertEqual(exit_code, 0)
        target = vault / ".opencode" / "skills" / "note-docx-export"
        self.assertTrue((target / "SKILL.md").is_file())
        self.assertTrue((target / "config" / "format.json").is_file())
        self.assertTrue((target / "config" / "Требования к оформлению документов.md").is_file())
        self.assertTrue((target / "scripts" / "export_docx.py").is_file())

        with redirect_stderr(io.StringIO()):
            self.assertEqual(cli.main(["install-skill", "--vault", str(vault)]), 1)
        with redirect_stdout(io.StringIO()):
            self.assertEqual(
                cli.main(["install-skill", "--vault", str(vault), "--force"]),
                0,
            )

    def test_cli_export_writes_to_vault_not_installed_payload(self) -> None:
        vault = self.root / "vault"
        vault.mkdir()
        note = vault / "note.md"
        note.write_text("Простой текст без заголовков.\n", encoding="utf-8")
        stdout = io.StringIO()
        with redirect_stdout(stdout):
            exit_code = cli.main(
                [
                    str(note),
                    "--vault-root",
                    str(vault),
                    "--no-field-refresh",
                ]
            )
        self.assertEqual(exit_code, 0)
        result = json.loads(stdout.getvalue())
        output = vault / "outputs" / "note-docx-export" / "note.docx"
        self.assertTrue(output.is_file())
        self.assertEqual(Path(result["output"]), output)


if __name__ == "__main__":
    unittest.main()
