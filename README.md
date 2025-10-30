# bulk-generation

# Badge Generator — macOS Setup Guide

## 1. Requirements

* **Python 3.11 or later** — install from [python.org/downloads/mac-osx](https://www.python.org/downloads/mac-osx/)
* **Homebrew** — Mac package manager
* **Poppler** — required for PDF templates

---

## 2. Install Dependencies

Open **Terminal** and run these commands one by one:

**Install Homebrew:**

```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```

**Install Poppler:**

```bash
brew install poppler
```

**Check Python version:**

```bash
python3 --version
```

(Should show Python 3.11 or higher)

---

## 3. Build the App

1. Open Terminal in your project folder:

   ```bash
   cd /path/to/badge-generator
   ```
2. Create a virtual environment:

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```
3. Install required packages:

   ```bash
   pip install --upgrade pip
   pip install pillow pdf2image pandas openpyxl PySide6 arabic-reshaper python-bidi pyinstaller
   ```
4. Build the app:

   ```bash
   pyinstaller --noconsole --windowed --name "Badge Generator" --collect-all PySide6 --add-data "assets:assets" --add-data "fonts:fonts" main.py
   ```

---

## 4. Run the App

* Open **dist/Badge Generator.app**
* If macOS blocks it: right-click → **Open** → **Open** again.

---

## 5. Notes

* Use a font that supports Arabic (e.g., *Noto Naskh Arabic*).
* To rebuild cleanly: `rm -rf build dist *.spec`

---

**Result:** You now have a working, clickable Badge Generator app for macOS.
