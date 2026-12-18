# Beltrix

**A lightweight, portable Windows desktop calculator for bicycle & e-bike belt drive center distance (RC) and belt length selection.**

[English](README.md) | [简体中文](README_zh.md)

[![Release](https://img.shields.io/github/v/release/hdannadH/Beltrix?color=E5C52F&label=Download)](https://github.com/hdannadH/Beltrix/releases)
![Platform](https://img.shields.io/badge/Platform-Windows-102538)
![Version](https://img.shields.io/badge/Version-v1.0.0-102538)

---

## Why Beltrix?

Designing or servicing belt-driven bicycles and e-bikes (such as **Gates Carbon Drive CDX** systems or other 11mm pitch synchronous belts) often means repeatedly opening slow spreadsheets or searching for online calculators.

**Beltrix** runs quietly in your Windows system tray and pops up instantly with a global hotkey—giving frame builders, bike engineers, mechanics, and e-bike designers accurate numbers in seconds, completely offline.

## Key Features

- **Center Distance (RC) Calculator**
  - Enter front sprocket teeth (`F`), rear sprocket teeth (`R`), belt teeth (`T`), and belt pitch (default `11.0 mm`, editable globally).
  - Instantly computes theoretical **Center Distance (RC)**, **Min Install RC (`-10 mm`)**, **Tensioned RC (`+2 mm`)**, pitch diameters, and belt pitch length.
- **Smart Belt Length Recommender (Top 4)**
  - Input your frame's adjustable center distance range (`Min RC` – `Max RC`) to get the **4 best-matching belt options**.
  - Evaluates installation clearance (`RC - 10 ≥ Min RC`) and tensioning limit (`RC + 2 ≤ Max RC`), prioritizing options where the tensioned position sits near the center or slightly rear of the dropout range.
  - Built-in **Gates Standard Teeth Only** filter (`108T`–`183T`).
- **Built for Fast Workflow**
  - **Portable `.exe`**: No installation required, works offline.
  - **System Tray & Global Hotkey**: Minimizes to tray; call it up anytime with `Alt+B` (or set your own custom hotkey).
  - **Always on Top (Pin)**: Keep it floating over CAD software while checking chainstay geometry.
  - **One-Click Screenshot**: Copy a clean snapshot of the calculator directly to your clipboard.
  - **Export to Excel / PDF**: Save calculation reports in one click.
  - **Bilingual & Theme Support**: Switch between **English / 中文** and **Dark / Light Mode** anytime.

## Download & Quick Start

1. Go to the [Releases](https://github.com/hdannadh-lgtm/Beltrix) page.
2. Download `Beltrix.exe` (portable, no installer needed).
3. Double-click to run.
   > *Note: On first launch, Windows SmartScreen may show a warning for unsigned indie apps. Click **More info → Run anyway**.*
4. Press `Alt + B` anytime to show or hide the window.

*(Tip: Avoid placing `Beltrix.exe` in a protected folder like `C:\Program Files` so it can save your settings file `beltrix_config.json`.)*

## Calculation Reference

Designed for open synchronous belt drive systems without tensioner pulleys:

- **Front / Rear Pitch Diameter**: $D = \frac{N \times P}{\pi}$
- **Belt Pitch Length**: $L_p = T \times P$
- **Center Distance**: Standard synchronous belt approximation formula (consistent with industry web calculators).
- **Clearance Defaults**:
  - Min Install RC = `RC - 10 mm`
  - Tensioned RC = `RC + 2 mm`

## Run from Source (Optional)

Requires Python 3.x on Windows:

```bash
pip install PySide6 openpyxl pyinstaller
python beltrix.py




