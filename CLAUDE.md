# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A desktop GUI tool to parse WeChat group check-in (接龙打卡) messages and organize student attendance records into a formatted table and Excel file. The UI is in Chinese.

## Running the App

```bash
python dailycheck.py
```

Dependencies: `pandas`, `openpyxl`, `pyperclip` (install via pip if needed).

## Architecture

Everything lives in a single file: `dailycheck.py`.

**Data flow:**
1. User pastes raw WeChat check-in text into the input text box
2. Two regex patterns extract structured fields: class number, student number, name, and study content
3. Study content is classified by subject keywords (英语/语文/数学) with sub-keywords per subject
4. Results are sorted by class then student number
5. Output is displayed in a tab-separated text widget and can be saved to `output.xlsx`

**GUI structure (Tkinter):**
- Top frame: input text box + scrollbar
- Middle: "Generate Results" button
- Bottom frame: output text widget
- Buttons: "Clear Results", "Save to Excel"

**Subject keyword configuration** (near top of file):
```python
subject_keywords = ["英语", "语文", "数学"]
chinese_keywords = ["默写", "阅读", "小古文"]
math_keywords = ["错题本", "培优"]
english_keywords = ["阅读", "听力"]
```

**Excel output:** `openpyxl` workbook with auto-fitted column widths and bold headers, saved as `output.xlsx`.
