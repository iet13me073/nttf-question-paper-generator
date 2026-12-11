# Academic Question Paper Generator (Set A, Set B, Set C)

A local web application that extracts questions from **Excel (`.xlsx`)** and **Microsoft Word (`.docx`)** Question Bank files, validates MCQs and section counts, minimizes or eliminates question repetition across **Set A, Set B, and Set C**, and exports:
- **Question Papers (`Question_Papers_Set_A_B_C.docx`)** formatted to strict A4 / Times New Roman 12 pt specifications.
- **Answer Keys (`Answer_Keys_Set_A_B_C.docx`)** for all 3 sets.

## Quick Start

1. Double-click `start_app.bat`, or run in PowerShell:
   ```powershell
   python app.py
   ```
2. Open `http://127.0.0.1:8000` in your browser.
3. Upload one or more `.xlsx` / `.docx` Question Bank files (or click **Load Built-in Sample Bank** to test right away).
4. Review the verification table, click **Generate 3 Sets (Set A, B, C)**, preview each set, and download the `.docx` files.

## Question Bank Templates

You can download ready-made templates directly from the top bar of the app:
- **Excel Template** (`Question_Bank_Template.xlsx`)
- **Word Template** (`Question_Bank_Template.docx`)
- **Sample Full Excel** (`Sample_Question_Bank_Full.xlsx`) — pre-filled with enough questions for 0-repetition across all 3 sets.

### Ideal Bank Sizes for Zero Repetition Across 3 Sets
- **MCQs**: 45 (15 per set)
- **Fill in the Blanks**: 15 (5 per set)
- **Match the Following**: 15 pairs (5 per set)
- **2-Mark Questions**: 36 (12 per set)
- **3-Mark Questions**: 18 (6 per set)
- **5-Mark Questions**: 6 (2 per set)

## Deploy 24/7 on Fly.io

`fly.toml` and `Dockerfile` are ready in the project directory:

```powershell
cd "C:\Users\Hans K\.gemini\antigravity\scratch\question-paper-generator"
& "$env:USERPROFILE\.fly\bin\flyctl.exe" apps create nttf-question-paper-generator
& "$env:USERPROFILE\.fly\bin\flyctl.exe" secrets set GEMINI_API_KEY="YOUR_GEMINI_API_KEY"
& "$env:USERPROFILE\.fly\bin\flyctl.exe" deploy
```
