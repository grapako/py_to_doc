# py_to_doc

![Python](https://img.shields.io/badge/Python-3.8%2B-blue?logo=python&logoColor=white)
![Dependencies](https://img.shields.io/badge/Dependencies-Standard%20Library%20Only-brightgreen)
![Last Edited](https://img.shields.io/github/last-commit/grapako/py_to_doc?label=Last%20Edited)

Converts a Python script (or a string of code) into a Word table (`.docx`) with line numbers and syntax highlighting. The table can be pasted into Microsoft Word or opened in Google Docs. There are two themes: the dark color scheme of the Spyder IDE and a light one for printing. It only needs the Python standard library.

The `.docx` contains one table with one row and two cells (`line numbers | code`). The code is real text, not an image, so it stays editable and copyable.

---

## Context

This tool was written for **Introduction to Computational Thinking** (*Introducción al Pensamiento Computacional — IPC*), in the **School of Artificial Intelligence Engineering** (*Escuela de Ingeniería en Inteligencia Artificial*) at **Universidad de San Andrés (UdeSA)**, where the author is a Faculty Instructor (*Docente de Cátedra*).

Solutions, handouts and exams that include code usually end up as screenshots or as text formatted by hand. `py_to_doc` produces the same Spyder-like look as a table that can be edited afterwards, plus a light version meant for printed exams.

---

## What it does

- **No dependencies.** Standard library only (`tokenize`, `zipfile`, `xml`, `argparse`). No `python-docx`, no `Pygments`.
- **Editable output.** Real text in a Word table. Spellcheck is turned off on the code runs, so Word does not underline identifiers.
- **Two themes** (`claro` / `oscuro` are accepted as aliases):
  - `dark`: Spyder's "Spyder Dark" scheme, with the colors read from `spyder.ini`.
  - `light`: a light palette with a thin cell border, meant for printed material.
- **Highlighting by token** (`tokenize`): keywords, builtins, `True`/`False`/`None`, names after `def`/`class`, `self`/`cls`, `__dunder__` names, numbers, comments, strings, and f-strings (literal parts as strings, `{expressions}` as code). Tested on Python 3.8 to 3.13 with identical output.
- **Broken code does not stop it.** Tokens before the first problem keep their exact colors; the following lines are colored one by one and a warning is shown.
- **Default width of 79 characters**, the vertical reference line of Spyder (`edge_line_columns`). A longer line wraps inside the cell and shifts the line numbers below it, so the tool warns when that happens.
- **Forgiving paths.** Relative paths, subfolders, quotes, and Windows-style `\folder\file.py` all work (see [Paths](#paths)).

---

## Installation

There is nothing to install. Download or clone the repository and use `py_to_doc.py` from the same folder:

```bash
git clone https://github.com/grapako/py_to_doc.git
cd py_to_doc
```

---

## Usage

### 1. Guided mode (Windows launcher)

Double-click `py_to_doc.bat`, or drag a `.py` file onto it. It looks for Python and starts the guided mode, which explains the steps, shows an example and asks for:

1. the input `.py` file,
2. the output `.docx` (Enter = same folder and name as the input, with `.docx`),
3. the theme (light or dark).

The `.bat` and `py_to_doc.py` must be in the same folder. If Python is not found automatically, open the `.bat` in a text editor and set `PYTHON_EXE` to the path of your `python.exe`.

The same guided mode runs anywhere with `python py_to_doc.py --interactive`. Its prompts are currently in Spanish.

### 2. Command line

```bash
# Light theme (default in the CLI)
python py_to_doc.py path/to/script.py

# Dark theme
python py_to_doc.py path/to/script.py --mode dark

# Output path, font, size, columns and first line number
python py_to_doc.py script.py -m dark -o solution.docx --size 9 --columns 90 --start-line 10
```

| Flag | Default | Description |
| :--- | :--- | :--- |
| `source` | – | Path to the input `.py` file. Optional with `--interactive`. |
| `-i`, `--interactive` | off | Guided mode: asks for input, output and theme. |
| `-m`, `--mode` | `light` | `light`, `dark`, `claro` or `oscuro`. |
| `-o`, `--output` | `<name>_<mode>.docx` | Output file, or an existing folder. Default: next to the input. |
| `--font` | `Consolas` | Monospace font. It must be installed where the file is opened. |
| `--size` | `10` | Font size in points. |
| `--columns` | `79` | Characters that fit in the code column. |
| `--width-cm` | – | Table width in cm. If given, it replaces `--columns`. |
| `--start-line` | `1` | Number shown on the first line. |

### 3. Python / Spyder console

```python
from py_to_doc import py_to_doc

# -> Clase14-Actividad2-JIP_dark.docx, next to the input file
py_to_doc("Clase14-Actividad2-JIP.py", mode="dark")

# Light theme, chosen output name
py_to_doc("Clase14-Actividad2-JIP.py", mode="light", output="ej2.docx")

# Code given as a string -> code_dark.docx
py_to_doc("x = 1\nprint(x)", mode="dark")
```

```python
py_to_doc(
    source,
    mode="dark",
    output=None,
    *,
    font="Consolas",
    font_size=10,
    columns=79,
    width_cm=None,
    start_line=1,
    tab_size=4,
    theme=None,
)
```

- `columns`: characters that fit in the code column. The table width is computed from it, the font and the font size.
- `width_cm`: explicit table width. If given, it replaces `columns`.
- `tab_size`: tabs are expanded to this many spaces so indentation survives editing.
- `theme`: custom dictionary with the same layout as `THEMES["dark"]` (`from py_to_doc import THEMES`). It overrides `mode`.
- Returns the path of the `.docx`.

Warnings (long lines, broken code) are issued with the `warnings` module.

---

## Paths

- A relative `source` is looked up in the working folder first and then in the folder of `py_to_doc.py`.
- A leading slash or backslash, as in `\tests\a.py`, means "root of the drive" to Windows. If that file does not exist, the path is also tried relative to the two folders above.
- Quotes, `~` and environment variables are accepted, and backslashes work on Linux and macOS too.
- `output` can be a file path or an existing folder. `.docx` is added when there is no extension. The output folder must already exist.
- When the file is not found, the error lists every location that was tried.

---

## Limitations

- Colors are fixed when the file is generated. Text typed later in Word or Docs takes the color of its neighbor; to recolor, edit the `.py` and run the tool again.
- Lines longer than `columns` wrap and shift the line numbers (one row holds all the lines).
- The font is only named in the file. If it is not installed where the document is opened, Word or Docs substitutes another one and the widths change. The width calculation knows the advance width of Consolas, Courier New, DejaVu Sans Mono and a few others; for any other font it assumes 0.6 em per character.
- In the dark theme `True`, `False` and `None` use the builtin color.
- The table is set for an A4 page. It is meant to be copied into your own document.

---

## License

MIT. See [LICENSE](LICENSE).

---

## Credits

- **Author:** Juan Ignacio Peralta, Faculty Instructor (*Docente de Cátedra*), *Introduction to Computational Thinking (IPC)*, School of Artificial Intelligence Engineering, Universidad de San Andrés (UdeSA).
- **Development support:** Sonnet 5.5 Extra.
- **Last edited:** 2026-12-12. The badge at the top shows the date of the latest commit.
