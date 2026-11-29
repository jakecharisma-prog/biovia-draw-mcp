# BIOVIA Draw MCP Server (`biovia-draw-mcp`)

> **Правовое уведомление:** Это **неофициальный открытый community-проект** под лицензией MIT. Проект **не аффилирован с Dassault Systèmes / BIOVIA**. Проприетарные DLL и исполняемые файлы BIOVIA Draw в репозитории **не распространяются** — локальный движок компилируется на компьютере пользователя против уже установленной лицензионной копии BIOVIA Draw.

[English documentation (README.md)](./README.md)

**MCP-сервер (Model Context Protocol)**, позволяющий ИИ-ассистентам (**Antigravity**, **OpenAI Codex CLI**, **Claude Desktop**, **Cursor**, **VS Code**) полноценно работать с **BIOVIA Draw** и вставлять **настоящие редактируемые OLE-объекты BIOVIA Draw** (не картинки!) в документы **Microsoft Word (`.docx`)** и **PowerPoint (`.pptx`)**.

---

## Возможности (17 MCP-инструментов)

- **Нативная генерация структур BIOVIA Draw** — создание `.skc`, `.mol` (V2000/V3000), OLE-контейнеров `.bin` (`MDLDrawOLE.MDLDrawObject.1`) и 300-DPI PNG-превью из SMILES, IUPAC, InChI, HELM, Molfile или существующих файлов.
- **Схемы химических реакций** — `biovia_create_reaction` строит реакции из Reaction SMILES (`A.B>reagent>C.D`), `$RXN` или списков реагентов/катализаторов/продуктов с авто-выравниванием `CleanUpReaction()`.
- **Биополимеры (HELM)** — `biovia_create_sequence` строит пептиды, олигонуклеотиды и конъюгаты из нотации HELM.
- **Чтение файлов и буфера обмена GUI** — `biovia_read_structure` (читает `.skc`, `.mol`, `.rxn`, **ChemDraw `.cdx`**, `.xml`) и `biovia_read_clipboard` (считывает структуру, скопированную в BIOVIA Draw через `Ctrl+C`, с расчётом формулы, массы, SMILES, IUPAC и InChIKey).
- **Журнальные пресеты (`Journal Settings`)** — поддержка встроенных стилей `ACS Document`, `RSC Document`, `Wiley Document`, `Presentations` и др., выбор отображения H, цветных/ч-б атомов и меток `R/S`, `E/Z`.
- **Офлайн-конвертация и валидация** — `biovia_convert_format` (SMILES ↔ IUPAC ↔ InChI ↔ InChIKey ↔ HELM ↔ V2000/V3000 ↔ SKC ↔ PNG) и `biovia_validate_structure` (проверка стереохимии через PPChemAPI).
- **SDF-библиотеки и научные базы** — `biovia_sdf_tools` (`inspect` / `split` / `merge`) и `biovia_lookup_compound` (**PubChem NIH** и **ChEMBL EMBL-EBI**, без Википедии, с расчётом правил Липински).
- **Интеграция с Microsoft Office (живые OLE-объекты)**:
  - `biovia_insert_ole_into_docx` — вставка живых OLE-объектов BIOVIA Draw в **любой существующий `.docx`** (замена плейсхолдеров `{{biovia:aspirin}}`, вставка в ячейку таблицы или в конец документа).
  - `biovia_create_drug_report` — генерация оформленного отчёта Word с таблицей, нижними индексами в формулах, OLE-объектами BIOVIA Draw, защитой от ссылок на Википедию и экспортом в PDF.
  - `biovia_create_pptx_slides` — создание презентаций PowerPoint (`.pptx`) с живыми OLE-формулами на слайдах.
  - `biovia_export_pdf` — экспорт `.docx` / `.pptx` в `.pdf` через Word/PowerPoint COM с проверкой всех встроенных OLE-объектов.

---

## Поддержка ОС (Windows / Linux / macOS)

Сервер автоматически выбирает оптимальный бэкенд под вашу ОС (можно переопределить через `BIOVIA_BACKEND=biovia|rdkit`):
- **Windows + BIOVIA Draw (`biovia`):** полный нативный режим — `.skc`, `.cdx`, 9 пресетов `Journal Settings`, буфер обмена BIOVIA и **настоящие редактируемые OLE-объекты BIOVIA Draw** (`MDLDrawOLE.MDLDrawObject.1`) в Word и PowerPoint + экспорт PDF через Office COM.
- **Linux и macOS (`rdkit` + LibreOffice):** сам BIOVIA Draw и Windows OLE существуют только под Windows, поэтому на Linux/macOS автоматически включается кроссплатформенный бэкенд на базе **RDKit** — работают генерация структур (`.mol` V2000/V3000, 300-DPI `.png`, InChI/InChIKey), реакции, пептиды (HELM/FASTA), валидация, SDF-библиотеки, PubChem/ChEMBL, генерация `.docx`/`.pptx` (с чёткими 300-DPI формулами) и экспорт PDF через LibreOffice (`soffice`).

---

## Быстрая установка

### Windows
```powershell
git clone https://github.com/jakecharisma-prog/biovia-draw-mcp.git
cd biovia-draw-mcp
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

### Linux и macOS
```bash
git clone https://github.com/jakecharisma-prog/biovia-draw-mcp.git
cd biovia-draw-mcp
chmod +x install.sh
./install.sh --configure-codex
```

Скрипт `install.ps1` автоматически найдёт установленный у вас BIOVIA Draw в GAC/реестре, скомпилирует `bin\BioviaEngine.exe`, проверит работоспособность и выведет готовые конфиги для **OpenAI Codex CLI**, **Antigravity**, **Claude Desktop** и **Cursor**.

### Подключение к OpenAI Codex CLI
Автоматически добавить сервер в `%USERPROFILE%\.codex\config.toml`:
```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1 -ConfigureCodex
```
Либо вручную в `%USERPROFILE%\.codex\config.toml` (см. [examples/codex_config.toml](./examples/codex_config.toml)):
```toml
[mcp_servers.biovia-draw]
command = "C:/path/to/python.exe"
args = ["-u", "C:/path/to/biovia-draw-mcp/server.py"]
startup_timeout_sec = 30
tool_timeout_sec = 180
```
Проверка внутри Codex: команда `/mcp`.

Внешних Python-пакетов устанавливать не нужно — сервер работает на стандартной библиотеке Python 3.9+.

---

## Лицензия

[MIT License](./LICENSE).
