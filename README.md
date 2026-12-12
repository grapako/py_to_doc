# py_to_doc

![Python](https://img.shields.io/badge/Python-3.7%2B-blue?logo=python&logoColor=white)
![Dependencies](https://img.shields.io/badge/Dependencies-Standard%20Library%20Only-brightgreen)
![Last Edited](https://img.shields.io/github/last-commit/grapako/py_to_doc?label=Last%20Edited)

Convert Python scripts (`.py`) or code strings into cleanly formatted, **editable Word documents (`.docx`)** with **Spyder IDE-style syntax highlighting**, line numbers, and both **dark** and **print-friendly light** themes — using **only the Python standard library**.

Each generated `.docx` contains a single two-column table (`| line numbers | code |`) where every line is real, selectable text (not a screenshot), ready to paste into **Microsoft Word** or open directly in **Google Docs**.

---

## Context & Motivation

This tool was developed for the course **Introduction to Computational Thinking** (*Introducción al Pensamiento Computacional — IPC*), part of the **School of Artificial Intelligence Engineering** (*Escuela de Ingeniería en Inteligencia Artificial*) at **Universidad de San Andrés (UdeSA)**, where the author serves as a Faculty Instructor (*Docente de Cátedra*).

Preparing code solutions, lecture handouts, and exam materials in Word or Google Docs often involves tedious manual formatting, broken indentation, or uneditable screenshots. `py_to_doc` automates this workflow by converting any Python script into a `.docx` table that preserves exact indentation and replicates **Spyder IDE's dark theme** — while also providing a clean **light theme** designed specifically for printed exams and assessments.

---

## Features

- **Zero External Dependencies:** Runs purely on Python's standard library (`tokenize`, `zipfile`, `xml`, `argparse`). No `python-docx` or `Pygments` required.
- **Editable & Copyable Output:** Generates a Word table (`line numbers | code`) with real text rather than images, with spellcheck (`noProof`) disabled on code runs so Word won't clutter your code with red underlines.
- **Two Built-in Themes (with Spanish Aliases):**
  - `dark` (`oscuro`): Replicates Spyder's **Spyder Dark** color scheme (colors sourced directly from `spyder.ini`).
  - `light` (`claro`): High-contrast light palette with subtle cell borders, tailored for printed exams and paper handouts.
- **Accurate Syntax Highlighting:** Tokenizes Python via `tokenize`, handles keywords, builtins, booleans/`None`, function/class definitions, `self`/`cls`, magic (`__dunder__`) methods, numbers, comments, and expressions inside **f-strings** (consistent across Python <3.12 and 3.12+).
- **Resilient & Helpful Warnings:**
  - Never aborts on incomplete or syntactically broken snippets (falls back to line-by-line highlighting with a warning).
  - Warns if any line exceeds the available width for your chosen font, size, and table width so line numbers don't drift out of alignment.
- **Flexible Input & Customization:** Accepts `.py` file paths or raw code strings, custom starting line numbers, fonts, sizes, table widths, and custom theme dictionaries.

---

## Installation

No package installation is needed — Python 3.7+ is all you need.

```bash
git clone https://github.com/grapako/py_to_doc.git
cd py_to_doc
```

You can run `py_to_doc.py` directly from the terminal or place it in your project/working directory to import it from Python or the Spyder console.

---

## Usage

### 1. Command Line (CLI)

```bash
# Dark theme (Spyder Dark)
python py_to_doc.py path/to/script.py --mode dark

# Light theme for printed exams (default in CLI)
python py_to_doc.py path/to/script.py --mode light

# Custom output path, font, size, width, and starting line number
python py_to_doc.py script.py -m dark -o solution.docx --font "JetBrains Mono" --size 9.5 --width-cm 16.5 --start-line 10
```

#### CLI Options

| Flag | Default | Description |
| :--- | :--- | :--- |
| `source` | *(required)* | Path to the input `.py` file. |
| `-m`, `--mode` | `light` | Theme: `light`, `dark`, `claro`, or `oscuro`. |
| `-o`, `--output` | `<name>_<mode>.docx` | Output `.docx` file path (defaults next to the input file). |
| `--font` | `Consolas` | Monospace font name (must be installed where the file is opened). |
| `--size` | `10` | Font size in points. |
| `--width-cm` | `17.0` | Table width in centimeters (`17.0` cm fits A4 with 2 cm margins). |
| `--start-line` | `1` | Line number displayed for the first line. |

---

### 2. Python / Spyder Console

```python
from py_to_doc import py_to_doc

# Convert a .py file in Spyder Dark mode (default in Python API)
# -> creates Clase14-Actividad2-JIP_dark.docx
py_to_doc("Clase14-Actividad2-JIP.py", mode="dark")

# Convert in light mode for an exam with a custom filename
py_to_doc("Clase14-Actividad2-JIP.py", mode="light", output="ej2.docx")

# Convert a Python code string directly
# -> creates code_dark.docx
py_to_doc("x = 1\nprint(x)", mode="dark")
```

#### Function Signature

```python
py_to_doc(
    source,
    mode="dark",
    output=None,
    *,
    font="Consolas",
    font_size=10,
    width_cm=17.0,
    start_line=1,
    tab_size=4,
    theme=None,
)
```

- **`tab_size`**: Number of spaces used to expand tabs so indentation remains consistent when edited (`4` by default).
- **`theme`**: Optional custom dictionary following the same structure as `THEMES["dark"]` (importable via `from py_to_doc import THEMES`). When provided, it overrides `mode`.
- **Returns:** The file path of the generated `.docx`.

---

## Credits & Authorship

- **Author:** Juan Ignacio Peralta — Faculty Instructor (*Docente de Cátedra*), *Introduction to Computational Thinking (IPC)*, School of Artificial Intelligence Engineering, Universidad de San Andrés (UdeSA).
- **Development Support:** Built with assistance from **Sonnet 5.5 Extra**.
- **Last Edited:** December 12, 2026 *(automatically synced via the **Last Edited** badge above)*.
