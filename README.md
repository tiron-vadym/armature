# Excel/CSV keyword filter

This script filters rows in `.xlsx` or `.csv` files by a keyword.
It supports mixed Cyrillic/Latin look-alike characters (for example, `Aрматура` will still be found for the keyword `Арматура`).

## Installation

```bash
python -m pip install -r requirements.txt
```

## Run (example for the test file)

```bash
python main.py --input "Масив_для_тестового_завдання_Оцифрування_бухгалтерії.xlsx" --keyword "Арматура" --output "result.xlsx"
```

## Useful parameters

- `--column` - column number (1-based) where the keyword search is performed. Default: `1`.
- `--output` - output file path. Extension must match the input format (`.xlsx` -> `.xlsx`, `.csv` -> `.csv`).
  If omitted, the name is generated automatically.

## What the script does

- reads the input file;
- keeps the header row;
- selects rows where the keyword is found in the selected column;
- writes the result to a new file.
