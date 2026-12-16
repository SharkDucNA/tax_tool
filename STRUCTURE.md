# Tool Structure

```text
tax_debpt_tool/
├── gdt_cuongche.py
├── requirements.txt
├── README.md
├── STRUCTURE.md
├── sample_import.xlsx
├── ket_qua_cuong_che.xlsx
├── progress.json
├── ~$ket_qua_cuong_che.xlsx
│
├── screenshots/
│   ├── <ma-so-thue>_p1.png
│   ├── <ma-so-thue>_p2.png
│   └── _captcha_current.png
│
└── model/
    ├── captcha.onnx
    └── model_config.json
```

## File and Directory Details

### `gdt_cuongche.py`

Main Python program. It:

1. Reads tax IDs from the `CUONG CHE THUE` sheet and the `Ma so thue` column in the input Excel file.
2. Removes duplicate tax IDs.
3. Opens Chromium using Playwright.
4. Opens the GDT tax-enforcement lookup page.
5. Recognizes each CAPTCHA with the ONNX model; falls back to manual entry if OCR is unavailable or cannot read the image.
6. Parses the result table, including multiple result pages.
7. Takes screenshots for each lookup.
8. Saves progress after each completed tax ID.
9. Writes the final Excel report.

### `requirements.txt`

Python dependencies:

- `playwright`
- `beautifulsoup4`
- `openpyxl`
- `onnxruntime`
- `numpy`
- `pillow`

Install with:

```bash
pip install -r requirements.txt
playwright install chromium
```

### `README.md`

Provides a short description of the tool's workflow and commands for running it.

### `STRUCTURE.md`

Documents the project layout and the purpose of each file or directory.

### `sample_import.xlsx`

Sample input workbook. The main sheet must be named `CUONG CHE THUE`, and row 1 must contain a `Ma so thue` column.

### `ket_qua_cuong_che.xlsx`

Output workbook. It contains 15 result columns:

1. STT
2. Ma so thue
3. Ten NNT
4. So QD cuong che
5. Ngay ban hanh QD cuong che
6. CQT
7. So tien cuong che (VND)
8. Bien phap cuong che
9. Thong bao ngung su dung hoa don
10. Hieu luc tu
11. Hieu luc den
12. Thoi gian thuc hien cuong che
13. Trang thai QDCC
14. Anh tham chieu
15. Cap nhat luc

### `progress.json`

Checkpoint file that records lookup results by tax ID. On restart, completed tax IDs are skipped.

### `screenshots/`

Stores lookup evidence:

- `<ma-so-thue>_p1.png`: first page screenshot.
- `<ma-so-thue>_pN.png`: screenshot for additional result pages.
- `_captcha_current.png`: latest CAPTCHA image.

### `model/`

Contains CAPTCHA-related model artifacts:

- `captcha.onnx`: ONNX model file.
- `model_config.json`: model vocabulary and dimensions.

The script loads these model files to recognize CAPTCHA images. Use `--manual-captcha` to disable OCR and always enter the code manually.

## Processing Flow

```text
sample_import.xlsx
      |
      v
Read CUONG CHE THUE sheet
      |
      v
Build unique tax-ID list
      |
      v
Remove IDs already completed in progress.json
      |
      v
Open GDT website in Chromium
      |
      v
Enter tax ID and CAPTCHA
      |
      v
Parse result table
      |
      +--> Results found
      |       |
      |       v
      |    Parse every page
      |       |
      |       v
      |    Take screenshots
      |
      +--> No enforcement decision
              |
              v
         Mark "Khong co QD cuong che"
      |
      v
Update progress.json
      |
      v
Write ket_qua_cuong_che.xlsx
```

## Run Command

```bash
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx
```

Optional quick test:

```bash
python gdt_cuongche.py --input sample_import.xlsx --output ket_qua_cuong_che.xlsx --limit 2
```
