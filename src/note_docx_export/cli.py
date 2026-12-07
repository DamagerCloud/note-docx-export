from __future__ import annotations

import importlib.util
import os
import sys
from pathlib import Path
from types import ModuleType
from typing import Iterable

from . import __version__
from .installer import install_skill


def skill_root() -> Path:
    """Locate the skill payload installed beside the Python environment."""
    candidates: list[Path] = []
    configured = os.environ.get("NOTE_DOCX_EXPORT_SKILL_ROOT")
    if configured:
        candidates.append(Path(configured).expanduser())
    candidates.append(Path(sys.prefix) / "share" / "note-docx-export")
    # Source checkout: src/note_docx_export/cli.py -> repository root.
    candidates.append(Path(__file__).resolve().parents[2])

    for candidate in candidates:
        if (candidate / "SKILL.md").is_file() and (
            candidate / "scripts" / "export_docx.py"
        ).is_file():
            return candidate.resolve()
    raise RuntimeError("Не найдены файлы skill note-docx-export")


def cache_directory() -> Path:
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Caches" / "note-docx-export" / "tmp"
    base = Path(os.environ.get("XDG_CACHE_HOME", Path.home() / ".cache"))
    return base / "note-docx-export" / "tmp"


def load_exporter(root: Path) -> ModuleType:
    script = root / "scripts" / "export_docx.py"
    spec = importlib.util.spec_from_file_location("note_docx_export_embedded", script)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Не удалось загрузить экспортёр: {script}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def main(argv: Iterable[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if args in (["--version"], ["-V"]):
        print(__version__)
        return 0

    try:
        root = skill_root()
    except RuntimeError as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1

    if args[:1] == ["install-skill"]:
        return install_skill(args[1:], root)
    if args[:1] == ["export"]:
        args = args[1:]

    try:
        temporary = cache_directory()
        temporary.mkdir(parents=True, exist_ok=True)
        os.environ["NOTE_DOCX_EXPORT_SKILL_ROOT"] = str(root)
        os.environ["NOTE_DOCX_EXPORT_TMP_DIR"] = str(temporary)
        # Keep installed packages read-only: place generated documents in the vault.
        os.environ["NOTE_DOCX_EXPORT_OUTPUT_IN_VAULT"] = "1"
        exporter = load_exporter(root)
        return int(exporter.main(args))
    except (OSError, RuntimeError) as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
