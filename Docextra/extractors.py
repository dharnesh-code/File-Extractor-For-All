
import csv
import json
import re
import subprocess
import tempfile
import shutil

from pathlib import Path
from collections import Counter
from io import BytesIO, StringIO

import fitz

from docx import Document
from pptx import Presentation
from openpyxl import load_workbook
from bs4 import BeautifulSoup


# ==========================================
# SUPPORTED DOCUMENT FORMATS
# ==========================================

SUPPORTED_FORMATS = {
    ".doc", ".docx",
    ".ppt", ".pptx",
    ".xlsx",
    ".pdf",
    ".txt",
    ".csv",
    ".json",
    ".html", ".htm"
}


# ==========================================
# STOPWORDS
# ==========================================

STOPWORDS = {
    "the", "is", "are", "was", "were", "a", "an",
    "and", "or", "but", "of", "in", "on", "to",
    "for", "with", "by", "from", "as", "at", "it",
    "this", "that", "these", "those", "be", "been",
    "being", "has", "have", "had", "do", "does",
    "did", "can", "could", "will", "would", "should",
    "may", "might", "must", "we", "you", "they",
    "he", "she", "i", "their", "our", "your", "its",
    "not", "no", "if", "then", "than", "also",
    "such", "into", "about", "which", "who", "what",
    "when", "where", "how", "all", "any", "each",
    "more", "most", "other", "some", "there", "here"
}


# ==========================================
# DOCUMENT TEXT EXTRACTION
# ==========================================

# DOCX EXTRACTION

def extract_docx(file_bytes):

    document = Document(BytesIO(file_bytes))

    content = []

    for paragraph in document.paragraphs:
        if paragraph.text.strip():
            content.append(paragraph.text.strip())

    for table in document.tables:
        for row in table.rows:
            values = [
                cell.text.strip()
                for cell in row.cells
            ]

            content.append(" | ".join(values))

    return "\n".join(content)


# PPTX EXTRACTION

def extract_pptx(file_bytes):

    presentation = Presentation(BytesIO(file_bytes))

    content = []

    for slide_number, slide in enumerate(
        presentation.slides, start=1
    ):

        content.append(f"SLIDE {slide_number}")

        for shape in slide.shapes:

            if shape.has_text_frame:
                if shape.text.strip():
                    content.append(shape.text.strip())

            if shape.has_table:
                for row in shape.table.rows:

                    values = [
                        cell.text.strip()
                        for cell in row.cells
                    ]

                    content.append(" | ".join(values))

    return "\n".join(content)


# XLSX EXTRACTION

def extract_xlsx(file_bytes):

    workbook = load_workbook(
        BytesIO(file_bytes),
        data_only=True
    )

    content = []

    for sheet in workbook.worksheets:

        content.append(f"WORKSHEET: {sheet.title}")

        for row in sheet.iter_rows(values_only=True):

            values = [
                str(value)
                for value in row
                if value is not None
            ]

            if values:
                content.append(" | ".join(values))

    return "\n".join(content)


# PDF EXTRACTION

def extract_pdf(file_bytes):

    document = fitz.open(
        stream=file_bytes,
        filetype="pdf"
    )

    content = []

    try:
        for page_number, page in enumerate(
            document, start=1
        ):

            content.append(f"PAGE {page_number}")

            page_text = page.get_text("text")

            if page_text.strip():
                content.append(page_text)

    finally:
        document.close()

    return "\n".join(content)


# TXT EXTRACTION

def extract_txt(file_bytes):

    return file_bytes.decode(
        "utf-8-sig",
        errors="replace"
    )


# CSV EXTRACTION

def extract_csv(file_bytes):

    decoded = file_bytes.decode(
        "utf-8-sig",
        errors="replace"
    )

    reader = csv.reader(StringIO(decoded))

    content = []

    for row in reader:
        content.append(" | ".join(row))

    return "\n".join(content)


# JSON EXTRACTION

def extract_json(file_bytes):

    data = json.loads(
        file_bytes.decode("utf-8-sig")
    )

    return json.dumps(
        data,
        indent=4,
        ensure_ascii=False
    )


# HTML EXTRACTION

def extract_html(file_bytes):

    html = file_bytes.decode(
        "utf-8",
        errors="replace"
    )

    soup = BeautifulSoup(
        html,
        "html.parser"
    )

    for element in soup([
        "script", "style", "noscript"
    ]):
        element.decompose()

    return soup.get_text(
        separator="\n",
        strip=True
    )


# ==========================================
# OLD OFFICE FORMAT CONVERSION
# DOC AND PPT
# ==========================================

def extract_legacy_office(file_bytes, filename):

    extension = Path(filename).suffix.lower()

    if extension == ".doc":

        target_extension = ".docx"
        extractor = extract_docx

    elif extension == ".ppt":

        target_extension = ".pptx"
        extractor = extract_pptx

    else:

        raise ValueError(
            "Unsupported legacy format."
        )

    soffice = shutil.which("soffice")

    if not soffice:

        raise RuntimeError(
            "LibreOffice is not installed or not in PATH."
        )

    # Use only the uploaded file's name, not its path.
    safe_name = Path(filename).name

    with tempfile.TemporaryDirectory() as temp_dir:

        input_path = Path(temp_dir) / safe_name

        input_path.write_bytes(file_bytes)

        subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                target_extension.lstrip("."),
                "--outdir",
                temp_dir,
                str(input_path)
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=60
        )

        output_path = (
            Path(temp_dir) /
            (input_path.stem + target_extension)
        )

        if not output_path.exists():

            raise RuntimeError(
                "Office document conversion failed."
            )

        converted_bytes = output_path.read_bytes()

        return extractor(converted_bytes)


# ==========================================
# IMPORTANT TOPICS
# ==========================================

def extract_topics(text, limit=10):

    words = re.findall(
        r"\b[a-zA-Z][a-zA-Z0-9-]{2,}\b",
        text.lower()
    )

    filtered_words = [
        word for word in words
        if word not in STOPWORDS
    ]

    word_counts = Counter(filtered_words)

    return [
        {
            "topic": word.title(),
            "frequency": count
        }
        for word, count in word_counts.most_common(limit)
    ]


# ==========================================
# IMPORTANT DETAILS
# ==========================================

def extract_details(text, limit=10):

    sentences = re.split(
        r"(?<=[.!?])\s+|\n+",
        text
    )

    useful_sentences = []

    for sentence in sentences:

        sentence = sentence.strip()

        if len(sentence.split()) >= 5:
            useful_sentences.append(sentence)

    words = re.findall(
        r"\b[a-zA-Z][a-zA-Z0-9-]{2,}\b",
        text.lower()
    )

    word_counts = Counter(
        word for word in words
        if word not in STOPWORDS
    )

    scored_sentences = []

    for sentence in useful_sentences:

        sentence_words = re.findall(
            r"\b[a-zA-Z][a-zA-Z0-9-]{2,}\b",
            sentence.lower()
        )

        score = sum(
            word_counts[word]
            for word in sentence_words
            if word not in STOPWORDS
        )

        scored_sentences.append(
            (score, sentence)
        )

    scored_sentences.sort(
        key=lambda item: item[0],
        reverse=True
    )

    # Avoid duplicate sentences

    selected = []
    seen = set()

    for score, sentence in scored_sentences:

        normalized = sentence.lower()

        if normalized not in seen:

            selected.append(sentence)
            seen.add(normalized)

        if len(selected) >= limit:
            break

    return selected


# ==========================================
# BASIC INFORMATION EXTRACTION
# ==========================================

def extract_information(text):

    emails = list(set(re.findall(
        r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
        text
    )))

    urls = list(set(re.findall(
        r"https?://[^\s<>\"']+",
        text
    )))

    numbers = list(set(re.findall(
        r"\b\d+(?:[.,]\d+)?%?\b",
        text
    )))

    dates = list(set(re.findall(
        r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|"
        r"\d{4}-\d{2}-\d{2})\b",
        text
    )))

    return {
        "Emails": emails,
        "URLs": urls,
        "Dates": dates,
        "Numbers": numbers
    }


# ==========================================
# MAIN EXTRACTION FUNCTION
# ==========================================

def extract_document(filename, file_bytes):

    extension = Path(filename).suffix.lower()

    if extension not in SUPPORTED_FORMATS:

        raise ValueError(
            "Unsupported document format."
        )

    extractors = {

        ".docx": extract_docx,
        ".pptx": extract_pptx,
        ".xlsx": extract_xlsx,
        ".pdf": extract_pdf,
        ".txt": extract_txt,
        ".csv": extract_csv,
        ".json": extract_json,
        ".html": extract_html,
        ".htm": extract_html

    }

    # Handle old Office formats

    if extension in [".doc", ".ppt"]:

        extracted_text = extract_legacy_office(
            file_bytes,
            filename
        )

    else:

        extracted_text = extractors[extension](
            file_bytes
        )

    # Return extracted information

    return {

        "file_name": filename,

        "file_type": extension.upper().replace(".", ""),

        "text": extracted_text,

        "topics": extract_topics(extracted_text),

        "details": extract_details(extracted_text),

        "information": extract_information(extracted_text),

        "total_words": len(extracted_text.split()),

        "total_characters": len(extracted_text)

    }
