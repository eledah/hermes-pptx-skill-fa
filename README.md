# persian-office-skills

Four self-contained Agent Skills for generating and editing Persian-first
PowerPoint, Word, Excel, and interactive HTML presentations. Built for Persian/RTL and bilingual
work, with logical Unicode text, Persian-capable fonts, mixed-script handling,
and format-specific layout instructions.

| Folder | Skill | Library | Typical work |
| --- | --- | --- | --- |
| [`pptx/`](pptx/SKILL.md) | `pptx` | `python-pptx` | Presentations, pitch decks, charts, slide templates |
| [`docx/`](docx/SKILL.md) | `docx` | `python-docx` | Reports, letters, proposals, structured documents |
| [`xlsx/`](xlsx/SKILL.md) | `xlsx` | `openpyxl` | Budgets, trackers, formulas, tabular reports |
| [`html/`](html/SKILL.md) | `html` | HTML, CSS, JavaScript | Offline browser presentations, interactive slides |

Each folder contains its own `SKILL.md` and can be installed independently.
There is no root skill that loads all four workflows at once. The Word and
Excel skills include working generation recipes and do not depend on resources
outside their folders. The PowerPoint folder retains its builders, references,
assets, examples, and optional diagnostic tools. The HTML skill includes a
neutral standalone starter with RTL navigation, tabs, presentation mode,
mobile reading layout, and print styles. Its instructions generalize reusable
presentation techniques without copying reference-specific identities or facts.

## Install

For agents supporting directory-based Agent Skills, install the desired folder
as a skill, or copy it into the agent's skills directory. For example, for Pi:

```bash
git clone https://github.com/eledah/persian-office-skills.git
mkdir -p ~/.pi/agent/skills
cp -R persian-office-skills/{pptx,docx,xlsx,html} ~/.pi/agent/skills/
```

For Hermes, install the skill entry points:

```bash
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/pptx/SKILL.md --name pptx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/docx/SKILL.md --name docx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/xlsx/SKILL.md --name xlsx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/html/SKILL.md --name html
```

The PowerPoint skill also uses sibling `scripts/`, `references/`, and `assets/`;
the HTML skill uses `assets/starter.html`. If an installer downloads only
`SKILL.md`, copy the entire relevant skill directory into its installed location. Run bundled builders from the
installed `pptx/` directory so their relative asset paths resolve.

After installation, reload skills or start a new agent session. The old
`powerpoint-fa` entry point is now `pptx`; remove an old installation if it
would cause duplicate skill selection.

## Python dependencies

The HTML starter needs no Python packages or build step. For the Office skills,
install only the library needed, or install all three Python libraries. Use the
Liara mirror at `https://package-mirror.liara.ir/repository/pypi/`; pip uses its
`simple/` index endpoint. All four skills specify this mirror for any Python
packages installed during their workflows.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ -r requirements.txt
```

The project also supports `pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ .` for Python dependencies; install the
skill folders separately as described above. Dependencies do not install fonts
or Office applications. Install an approved Persian-capable font such as
Vazirmatn on machines that render or view the output. Font names in files do
not embed fonts.

## Usage

Ask your agent to use the desired skill, for example:

- **pptx:** «یک ارائهٔ فارسی ۱۰ اسلایدی دربارهٔ نقشهٔ راه محصول بساز.»
- **docx:** «این یادداشت‌ها را به یک گزارش رسمی فارسی با جدول و تیترهای منظم تبدیل کن.»
- **xlsx:** «یک فایل بودجهٔ فارسی با مبالغ تومانی، فرمول جمع و فیلتر بساز.»
- **html:** «یک ارائهٔ تعاملی فارسی و آفلاین با فهرست و ناوبری صفحه‌کلید بساز.»

Supply source material, templates, units, calendar requirements, and branding
when relevant. Each skill instructs the agent to create the file directly;
mandatory test suites, checker gates, and second-agent reviews are not part
of the normal generation workflow. Existing PPTX diagnostics remain optional.

Correct instructions reduce common mistakes, but do not prove visual fidelity.
The agent must not claim rendering, formula calculation, or font availability
that it did not actually establish. Excel formulas written by `openpyxl` need
a spreadsheet calculation engine to populate results. LibreOffice can provide
PDF previews, but its rendering is not identical to Microsoft Office.

## Repository layout

```text
pptx/
  SKILL.md
  scripts/
  references/
  assets/
  examples/showcase/
  tests/                 # Retained existing PPTX tests; optional.
  build_showcase.py
  build_tark_strategy.py
  validate.py            # Retained showcase-specific utility.
  research-report.md
docx/
  SKILL.md
xlsx/
  SKILL.md
html/
  SKILL.md
  assets/starter.html     # Neutral standalone presentation foundation.
```

The original PowerPoint showcase is preserved in
[`pptx/examples/showcase/`](pptx/examples/showcase/), with its source in
[`pptx/build_showcase.py`](pptx/build_showcase.py).

## Development

The existing PowerPoint tests remain available without making them part of
the generation workflow:

```bash
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ '.[test]'
.venv/bin/pytest -q
```

This repository was expanded from `eledah/hermes-pptx-skill-fa`. Historical
research and reference documents remain under `pptx/`; the current `SKILL.md`
in each format folder defines its workflow.
