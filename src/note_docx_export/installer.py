from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Iterable


SKILL_NAME = "note-docx-export"


def copy_payload(source: Path, destination: Path) -> None:
    destination.mkdir(parents=True)
    for name in ("SKILL.md", "requirements.txt"):
        shutil.copy2(source / name, destination / name)
    for name in ("config", "scripts"):
        shutil.copytree(
            source / name,
            destination / name,
            ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".DS_Store"),
        )


def remove_existing(path: Path) -> None:
    if path.is_symlink() or path.is_file():
        path.unlink()
    elif path.exists():
        shutil.rmtree(path)


def install_skill(argv: Iterable[str], source: Path) -> int:
    parser = argparse.ArgumentParser(
        prog="note-docx-export install-skill",
        description="Установить skill в .opencode/skills выбранного Obsidian vault",
    )
    parser.add_argument("--vault", type=Path, required=True, help="Путь к Obsidian vault")
    parser.add_argument(
        "--force",
        action="store_true",
        help="Заменить существующий skill, включая локальные изменения конфигурации",
    )
    args = parser.parse_args(list(argv))

    vault = args.vault.expanduser().resolve()
    if not vault.is_dir():
        print(f"Ошибка: vault не найден: {vault}", file=sys.stderr)
        return 1

    skills_directory = vault / ".opencode" / "skills"
    target = skills_directory / SKILL_NAME
    if target.exists() and not args.force:
        print(
            f"Ошибка: skill уже установлен: {target}\n"
            "Для замены повторите команду с --force (локальные изменения будут перезаписаны).",
            file=sys.stderr,
        )
        return 1

    temporary: Path | None = None
    try:
        skills_directory.mkdir(parents=True, exist_ok=True)
        temporary = Path(
            tempfile.mkdtemp(prefix=".note-docx-export-install-", dir=skills_directory)
        )
        staged = temporary / SKILL_NAME
        copy_payload(source, staged)
        if target.exists() or target.is_symlink():
            remove_existing(target)
        os.replace(staged, target)
    except OSError as exc:
        print(f"Ошибка установки skill: {exc}", file=sys.stderr)
        return 1
    finally:
        if temporary is not None:
            shutil.rmtree(temporary, ignore_errors=True)

    print(f"Skill установлен: {target}")
    print("Перезапустите Obsidian/OpenCode, чтобы он обнаружил SKILL.md.")
    return 0
