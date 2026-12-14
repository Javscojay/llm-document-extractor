# Document Extractor

Reads typed letters and reports (.txt, .docx, .pdf) and puts names, dates,
amounts and plot numbers into an Excel spreadsheet.

## Setup (Windows Command Prompt)

    python -m venv venv
    venv\Scripts\activate
    pip install -r requirements.txt

Create a file named `.env` containing `OPENAI_API_KEY=your-key-here`.

## Run

Put files in `documents`, then run `python extract.py`. Open `extracted.xlsx`.

## Limits

- Scanned images are not supported.
- "OK" in the Check column means the names, amounts and plot numbers appear in
  the text. It does not prove they have the right role, and dates are not checked.
- Document text is sent to OpenAI. Do not use files you are not allowed to share.

## What I learned

I have learned how to extract information from documents.
