# note-docx-export

Экспорт заметок Obsidian и обычных Markdown-файлов в DOCX с заданным оформлением: Times New Roman, поля и интервалы, стили заголовков, оглавление, списки, сноски и нумерация страниц со второй страницы.

Проект содержит:

- CLI `note-docx-export` для автономного экспорта;
- skill для OpenCode/Copilot, который добавляет команду экспорта в чат Obsidian;
- человекочитаемые требования в [`config/Требования к оформлению документов.md`](config/Требования%20к%20оформлению%20документов.md);
- машинные параметры в [`config/format.json`](config/format.json).

## Требования

- macOS;
- Python 3.9 или новее при установке из исходников;
- LibreOffice — необязательно, но рекомендуется для расчёта фактических номеров страниц оглавления и PDF-проверок;
- Times New Roman — для соответствия оформлению и корректной пагинации.

## Установка через Homebrew

```bash
brew install DamagerCloud/tap/note-docx-export
```

Установите skill в нужный Obsidian vault:

```bash
VAULT="/полный/путь/к/Obsidian/vault"
note-docx-export install-skill --vault "$VAULT"
```

Перезапустите Obsidian/OpenCode. После этого можно попросить в чате: «Экспортируй эту заметку в DOCX».

Для точного расчёта оглавления дополнительно установите LibreOffice:

```bash
brew install --cask libreoffice
```

## Автономное использование

```bash
note-docx-export "/путь/к/заметке.md" \
  --vault-root "/путь/к/vault"
```

По умолчанию CLI сохраняет результат в:

```text
<VAULT>/outputs/note-docx-export/<имя заметки>.docx
```

Явный путь результата:

```bash
note-docx-export "/путь/к/заметке.md" \
  --vault-root "/путь/к/vault" \
  --output "/путь/к/Документ.docx"
```

Дополнительные параметры:

- `--title "Название"` — задать название документа;
- `--config "/путь/к/format.json"` — использовать другую конфигурацию;
- `--force` — перезаписать существующий DOCX;
- `--no-field-refresh` — не запускать LibreOffice для расчёта оглавления;
- `--version` — показать версию.

## Обновление

```bash
brew upgrade DamagerCloud/tap/note-docx-export
note-docx-export install-skill --vault "$VAULT" --force
```

`--force` заменяет ранее установленный skill, включая локальные изменения `SKILL.md`, конфигурации и скриптов. Сохраните их перед обновлением, если они вам нужны.

## Установка из исходников без Homebrew

Клонируйте репозиторий непосредственно как skill:

```bash
VAULT="/полный/путь/к/Obsidian/vault"
mkdir -p "$VAULT/.opencode/skills"
git clone https://github.com/DamagerCloud/note-docx-export.git \
  "$VAULT/.opencode/skills/note-docx-export"

cd "$VAULT/.opencode/skills/note-docx-export"
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

Для автономного CLI можно установить пакет в отдельное окружение:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install .
.venv/bin/note-docx-export --version
```

## Проверка результата

Скрипт выводит JSON со статистикой, предупреждениями, структурной проверкой и статусом `field_refresh`. Оглавление считается полностью обновлённым только при успешном статусе, стабильной пагинации и отсутствии пропущенных заголовков. Без LibreOffice откройте DOCX в Word и обновите поля (`Ctrl+A`, затем `F9`; на macOS может потребоваться `Fn+F9`).

Структурная проверка не заменяет визуальный просмотр документа в Word или LibreOffice.

## Разработка

```bash
python3 -m venv .venv
.venv/bin/python -m pip install .
.venv/bin/python -m unittest discover -s tests -v
```

Подробные правила для агента находятся в [`SKILL.md`](SKILL.md).

## Лицензия

[MIT](LICENSE)
