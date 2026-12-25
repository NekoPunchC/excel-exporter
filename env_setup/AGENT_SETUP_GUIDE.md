# AI Agent Environment Setup & Troubleshooting Guide

> Audience: Autonomous AI Coding Agents (Antigravity, Claude Code, Cursor, Codex, etc.).
> Goal: Idempotently provision, verify, and troubleshoot the runtime environment for `excel-exporter` across Windows, Linux, and macOS.

---

## 1. Runtime Requirements

- **Python**: `>= 3.9` (Recommended LTS: **Python 3.12.10**).
- **Dependencies**: Declared in `../requirements.txt` (`openpyxl>=3.1.2,<4.0.0`).
  - Note: The default `EXCEL_ENGINE = "auto"` in `configs.py` uses a zero-dependency standard-library OOXML parser, so the exporter can even run on bare Python 3.9+ if offline. Installing `requirements.txt` enables `EXCEL_ENGINE = "openpyxl"` and full ecosystem tooling.
- **Virtual Environment Path (Convention)**: `<repo_root>/.venv`
  - Windows: `<repo_root>\.venv\Scripts\python.exe`
  - Linux/macOS: `<repo_root>/.venv/bin/python`
  - All one-click launcher scripts (`一键导出（<OS>）.*`) automatically prefer `.venv` over system Python.

---

## 2. Step-by-Step Provisioning Procedure

### Step 2.1 Detect Python 3.9+

- **Windows (PowerShell)**:
  Avoid the Windows Store stub (`%LOCALAPPDATA%\Microsoft\WindowsApps\python.exe`). Check `py -3` first, then filter out `WindowsApps`:
  ```powershell
  py -3 -c "import sys; print(sys.executable, sys.version)"
  ```
  If missing, install Python 3.12 via `winget` (ask user consent before installing system software):
  ```powershell
  winget install --id Python.Python.3.12 -e --source winget
  ```

- **macOS**:
  ```bash
  python3 -c "import sys; print(sys.executable, sys.version)"
  ```
  If missing or `< 3.9`, install via Homebrew (`brew install python@3.12`) or official pkg (`https://www.python.org/ftp/python/3.12.10/python-3.12.10-macos11.pkg`).

- **Linux (Debian/Ubuntu)**:
  ```bash
  python3 --version
  # If missing: sudo apt update && sudo apt install -y python3 python3-venv python3-pip
  ```

### Step 2.2 Create Virtual Environment & Install Dependencies

Run from `<repo_root>`:

- **Windows (PowerShell)**:
  ```powershell
  py -3 -m venv .venv
  .\.venv\Scripts\python.exe -m pip install --upgrade pip
  .\.venv\Scripts\python.exe -m pip install -r requirements.txt
  ```

- **Linux / macOS**:
  ```bash
  python3 -m venv .venv
  ./.venv/bin/python -m pip install --upgrade pip
  ./.venv/bin/python -m pip install -r requirements.txt
  chmod +x "一键导出（Linux）.sh" "一键导出（MacOS）.command" "env_setup/安装依赖（Linux）.sh" "env_setup/安装依赖（MacOS）.command"
  ```

If PyPI times out in mainland China, retry with Tsinghua mirror:
```bash
<venv_python> -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

---

## 3. Verification Checklist (Must Pass All)

Run from `<repo_root>`:

1. **Unit & Integration Tests**:
   ```bash
   <venv_python> -m unittest discover -s tests -v
   ```
   Expected: exit code `0`, all test cases pass.

2. **End-to-End Export Test (Force Full Export)**:
   ```bash
   <venv_python> export.py --force --verbose
   ```
   Expected:
   - Exit code `0`
   - `Data/HeroConfig.csv` and `Data/ItemConfig.csv` generated (UTF-8 without BOM, LF line endings)
   - `Protocols/{Cpp,CSharp,GDScript,Lua,JavaScript}/{HeroConfig,ItemConfig}.*` generated

3. **Incremental Cache Test**:
   Run `<venv_python> export.py` a second time immediately.
   Expected: exit code `0`, all unchanged sheets reported as `[跳过]`.

---

## 4. Exit Codes & Troubleshooting

| Exit Code | Meaning | Agent Action |
| :--- | :--- | :--- |
| `0` | All configured sheets exported or skipped via cache cleanly | Done |
| `1` | One or more sheets failed validation (old outputs preserved) | Inspect highlighted cell coordinates in stdout and fix Excel data/headers or validator logic |
| `2` | `configs.py` missing or syntax/schema invalid | Fix `configs.py` (`TABLES`, `PROTOCOL_LANGUAGES`, `VALIDATOR_MODULE`) |

### Common Pitfalls

- **WindowsApps stub error (`The file cannot be accessed by the system`)**: User never installed real Python or did not check "Add python.exe to PATH". Install Python 3.12 and re-open terminal.
- **Linux/macOS `bad interpreter: /usr/bin/env: ‘bash\r’`**: `.sh`/`.command` files were checked out with CRLF. Convert line endings to LF (`sed -i 's/\r$//' ...`) and verify `.gitattributes` is respected.
- **`PermissionError` writing CSV on Windows**: An Excel/WPS process currently locks `Data/<Sheet>.csv`. Ask the user to close the CSV file and re-run.
- **Row 4 formula cache empty**: If a third-party generator creates `.xlsm` without writing cached `<v>` tags on row 4 formulas, the built-in parser still validates the `<f>` formula reference safely; opening and saving once in Excel populates `<v>` for all tools.
