# quote-filler

Fills an Excel quotation template from supplier PDFs. Claude reads the line
items off the PDF pages; you confirm; it writes them into a copy of the
template, matching the existing formatting.

## Setup

    python -m venv venv && source venv/bin/activate
    pip install -r requirements.txt
    cp .env.example .env   # add ANTHROPIC_API_KEY

Needs Poppler for pdf2image.

## Usage

    python script.py template.xlsx supplier.pdf [more.pdf ...]
