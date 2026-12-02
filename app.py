from collections import Counter
from difflib import get_close_matches
import html
import os
import re
from math import ceil
import time

import docx
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from google import genai
from google.genai import errors
from PyPDF2 import PdfReader
from PyPDF2.errors import PdfReadError
import pymupdf


GEMINI_MODEL = "gemini-3.8-flash"
DOCUMENT_EXTRACTION_VERSION = 2

st.set_page_config(
    page_title="DocuMind AI | Document Assistant",
    page_icon="D",
    layout="wide",
    initial_sidebar_state="expanded",
)

load_dotenv()
api_key = os.getenv("GOOGLE_API_KEY")
client = genai.Client(api_key=api_key) if api_key else None

LOCAL_STOP_WORDS = {
    "about", "after", "again", "also", "and", "are", "because", "been", "before",
    "being", "but", "can", "could", "document", "does", "during", "each", "from",
    "give", "have", "here", "into", "its", "just", "more", "most", "not", "our",
    "please", "show", "some", "than", "that", "the", "their", "there", "these",
    "they", "this", "those", "through", "under", "use", "was", "were", "what",
    "when", "where", "which", "who", "will", "with", "would", "your",
}

st.markdown(
    """
    <style>
    :root {
        color-scheme: dark;
        --canvas: #0B1020;
        --panel: #111827;
        --panel-soft: #151D30;
        --border: rgba(148, 163, 184, .14);
        --muted: #94A3B8;
        --text: #F8FAFC;
        --accent: #6366F1;
        --accent-bright: #A5B4FC;
    }
    html, body, [data-testid="stAppViewContainer"] {
        background: var(--canvas);
        color: var(--text);
        font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }
    [data-testid="stHeader"] { background: transparent; }
    [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stMainMenu"],
    [data-testid="stHeaderActionElements"], footer, #MainMenu { visibility: hidden; height: 0; }
    [data-testid="stMainBlockContainer"] { max-width: 1180px; padding-top: 2rem; padding-bottom: 4rem; }
    [data-testid="stSidebar"] {
        background: #111827;
        border-right: 1px solid var(--border);
    }
    [data-testid="stSidebar"] > div:first-child { padding-top: 1.4rem; }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color: #a4abc0; }
    .brand-lockup { display: flex; align-items: center; gap: 12px; margin: 0 0 5px; }
    .brand-mark {
        display: grid; place-items: center; width: 38px; height: 38px; border-radius: 12px;
        color: #fff; font-size: 15px; font-weight: 750;
        background: linear-gradient(140deg, #6366F1, #4F46E5);
        box-shadow: 0 8px 24px rgba(99, 102, 241, .25);
    }
    .brand-name { color: #f4f3ff; font-size: 16px; font-weight: 700; letter-spacing: -.3px; }
    .brand-subtitle { color: #9299ae; font-size: 11px; margin-top: 2px; }
    .side-label { margin: 26px 0 8px; color: #777f96; font-size: 10px; font-weight: 700; letter-spacing: 1.2px; }
    [data-testid="stRadio"] > div { gap: 4px; }
    [data-testid="stRadio"] label {
        padding: 8px 10px; border: 1px solid transparent; border-radius: 10px;
        color: #b8bed0; font-size: 13px;
    }
    [data-testid="stRadio"] label:has(input:checked) {
        background: rgba(141, 124, 255, .12); border-color: rgba(157, 143, 255, .2); color: #ded9ff;
    }
    [data-testid="stRadio"] label > div:first-child { display: none; }
    .sidebar-note {
        padding: 13px; border: 1px solid var(--border); border-radius: 12px;
        background: rgba(255,255,255,.025); color: #a4abc0; font-size: 12px; line-height: 1.6;
    }
    .sidebar-note strong { color: #e6e8f2; font-weight: 600; }
    .hero { display: flex; align-items: flex-start; justify-content: space-between; gap: 20px; margin: 0 0 30px; }
    .eyebrow { color: var(--accent-bright); font-size: 11px; font-weight: 700; letter-spacing: 1.5px; text-transform: uppercase; }
    .hero h1 { margin: 9px 0 7px; color: #f3f2fb; font-size: clamp(29px, 4vw, 42px); letter-spacing: -1.6px; line-height: 1.12; }
    .hero p { margin: 0; color: #a0a6ba; font-size: 14px; line-height: 1.65; }
    .ready-pill {
        flex: 0 0 auto; display: inline-flex; align-items: center; gap: 8px; margin-top: 5px;
        padding: 8px 11px; border: 1px solid rgba(119, 213, 171, .18); border-radius: 999px;
        background: rgba(71, 160, 119, .08); color: #a6e2c5; font-size: 11px; font-weight: 600;
    }
    .ready-dot { width: 7px; height: 7px; border-radius: 50%; background: #68d59c; box-shadow: 0 0 10px rgba(104,213,156,.65); }
    .setup-pill { border-color: rgba(235, 190, 112, .2); background: rgba(176, 128, 48, .09); color: #e6c88c; }
    .setup-pill .ready-dot { background: #e3b65e; box-shadow: 0 0 10px rgba(227,182,94,.55); }
    .section-heading { margin: 4px 0 12px; color: #e8eaf4; font-size: 15px; font-weight: 650; letter-spacing: -.15px; }
    [data-testid="stVerticalBlockBorderWrapper"] {
        border-color: var(--border) !important; border-radius: 16px !important;
        background: linear-gradient(145deg, rgba(21,25,41,.96), rgba(15,18,30,.96));
        box-shadow: 0 12px 30px rgba(0,0,0,.12);
    }
    [data-testid="stFileUploaderDropzone"] {
        min-height: 150px; border: 1px dashed rgba(160,148,255,.38) !important;
        border-radius: 13px !important; background: rgba(135,116,245,.045) !important;
    }
    [data-testid="stFileUploaderDropzone"]:hover { border-color: rgba(176,164,255,.7) !important; background: rgba(135,116,245,.08) !important; }
    [data-testid="stFileUploaderDropzone"] button {
        border: 1px solid rgba(176,164,255,.3) !important; border-radius: 9px !important;
        background: rgba(137,117,245,.15) !important; color: #e6e0ff !important;
    }
    [data-testid="stMetric"] {
        min-height: 104px; padding: 15px 16px; border: 1px solid var(--border);
        border-radius: 13px; background: rgba(255,255,255,.025);
    }
    [data-testid="stMetricLabel"] { color: #8f97ad !important; font-size: 11px !important; }
    [data-testid="stMetricValue"] { color: #eef0f8 !important; font-size: 18px !important; }
    [data-testid="stTextInput"] input {
        min-height: 46px; border: 1px solid rgba(165,174,207,.18); border-radius: 11px;
        background: #0c0f19; color: #f0f1f8;
    }
    [data-testid="stTextInput"] input:focus { border-color: rgba(157,143,255,.65); box-shadow: 0 0 0 2px rgba(157,143,255,.12); }
    .stButton > button {
        min-height: 42px; border: 1px solid rgba(165,174,207,.16); border-radius: 10px;
        background: rgba(255,255,255,.045); color: #dfe1ed; font-weight: 600;
        transition: border-color .16s ease, background .16s ease, transform .16s ease;
    }
    .stButton > button:hover { border-color: rgba(171,158,255,.5); background: rgba(141,124,255,.12); color: #fff; transform: translateY(-1px); }
    .stButton > button[kind="primary"] {
        border-color: transparent; background: linear-gradient(110deg, #7967df, #6859c7);
        color: white; box-shadow: 0 7px 20px rgba(104,89,199,.2);
    }
    [data-testid="stExpander"] { border-color: var(--border); border-radius: 12px; background: rgba(255,255,255,.02); }
    [data-testid="stChatMessage"] { border: 1px solid var(--border); border-radius: 14px; background: rgba(255,255,255,.025); }
    [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] { color: #f5f6fc !important; }
    [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] li,
    [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] blockquote,
    [data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] strong { color: #f5f6fc !important; }
    .answer-label { margin-bottom: 7px; color: #aaa1ff; font-size: 10px; font-weight: 700; letter-spacing: 1.1px; text-transform: uppercase; }
    .citation {
        display: inline-block; margin: 3px 5px 3px 0; padding: 5px 9px;
        border: 1px solid rgba(157,143,255,.18); border-radius: 8px;
        background: rgba(141,124,255,.08); color: #c9c1ff; font-size: 12px;
    }
    .feature-title { color: #ebe9f8; font-size: 14px; font-weight: 650; }
    .feature-copy { margin-top: 6px; color: #9299ae; font-size: 12px; line-height: 1.55; }
    .feature-mark { color: #a99eff; font-size: 11px; font-weight: 700; letter-spacing: 1px; }
    .muted-caption { color: #858da3; font-size: 12px; }
    .upload-intro { display: flex; align-items: center; gap: 12px; margin-bottom: 12px; }
    .upload-icon {
        display: grid; place-items: center; width: 38px; height: 38px; flex: 0 0 auto;
        border: 1px solid rgba(99,102,241,.24); border-radius: 12px;
        background: rgba(99,102,241,.12); color: #A5B4FC;
    }
    .document-card {
        display: flex; align-items: center; justify-content: space-between; gap: 16px;
        padding: 15px 17px; border: 1px solid var(--border); border-radius: 13px;
        background: rgba(255,255,255,.025);
    }
    .document-name { color: #F8FAFC; font-size: 14px; font-weight: 650; overflow-wrap: anywhere; }
    .document-meta { margin-top: 5px; color: #94A3B8; font-size: 12px; }
    .status-tag {
        display: inline-flex; align-items: center; gap: 7px; flex: 0 0 auto;
        padding: 6px 9px; border: 1px solid rgba(74,222,128,.16); border-radius: 999px;
        background: rgba(34,197,94,.08); color: #86EFAC; font-size: 11px; font-weight: 650;
    }
    .status-warning { border-color: rgba(251,191,36,.18); background: rgba(245,158,11,.08); color: #FCD34D; }
    .summary-copy { color: #D7DEEB; font-size: 14px; line-height: 1.8; }
    .summary-copy h3 { margin: 20px 0 8px; color: #F8FAFC; font-size: 15px; }
    .summary-copy ul { padding-left: 20px; }
    .summary-copy li { margin: 6px 0; }
    hr { border-color: var(--border); }
    @media (max-width: 700px) {
        [data-testid="stMainBlockContainer"] { padding: 1.2rem 1rem 3rem; }
        .hero { flex-direction: column; gap: 12px; }
        .ready-pill { margin-top: 0; }
        .document-card { align-items: flex-start; }
        .status-tag { font-size: 10px; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def clean_extracted_text(text):
    text = (text or "").replace("\u00ad", "")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    text = re.sub(r"(?<=[A-Za-z])-\n(?=[A-Za-z])", "", text)
    text = re.sub(r"[ \t]{2,}", " ", text)
    text = re.sub(r"\s+([,.;!?:%])", r"\1", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def text_quality_score(text):
    words = re.findall(r"\b[\w'-]+\b", text)
    joined_words = sum(len(word) >= 22 for word in words)
    return len(words) - 2 * joined_words


def get_pdf_pages(file):
    file.seek(0)
    pdf = PdfReader(file)
    pages = [clean_extracted_text(page.extract_text()) for page in pdf.pages]

    try:
        file.seek(0)
        fitz_document = pymupdf.open(stream=file.read(), filetype="pdf")
        tessdata_candidates = [
            os.getenv("TESSDATA_PREFIX"),
            r"C:\Program Files\Tesseract-OCR\tessdata",
            r"C:\Program Files (x86)\Tesseract-OCR\tessdata",
            "/usr/share/tesseract-ocr/5/tessdata",
            "/usr/share/tesseract-ocr/4.00/tessdata",
            "/usr/share/tessdata",
        ]
        tessdata = next(
            (
                path
                for path in tessdata_candidates
                if path and os.path.isdir(path)
            ),
            None,
        )
        for index, page in enumerate(fitz_document):
            fitz_text = clean_extracted_text(page.get_text("text", sort=True))
            if text_quality_score(fitz_text) > text_quality_score(pages[index]):
                pages[index] = fitz_text
            page_words = re.findall(r"\b[\w'-]+\b", pages[index])
            joined_words = [word for word in page_words if len(word) >= 22]
            if len(page_words) >= 40 and len(joined_words) < 2:
                continue
            try:
                text_page = page.get_textpage_ocr(
                    language="eng",
                    dpi=300,
                    full=True,
                    tessdata=tessdata,
                )
                ocr_text = clean_extracted_text(page.get_text("text", textpage=text_page))
                ocr_words = re.findall(r"\b[\w'-]+\b", ocr_text)
                if (
                    ocr_text
                    and len(ocr_words) >= len(page_words) * 0.8
                    and text_quality_score(ocr_text) > text_quality_score(pages[index])
                ):
                    pages[index] = ocr_text
            except (pymupdf.mupdf.FzErrorBase, RuntimeError, ValueError):
                continue
        fitz_document.close()
    except (pymupdf.mupdf.FzErrorBase, RuntimeError, ValueError):
        pass

    file.seek(0)
    return pages


def get_text_from_pdf(file):
    return "\n".join(get_pdf_pages(file))


def get_text_from_docx(file):
    document = docx.Document(file)
    return "\n".join(paragraph.text for paragraph in document.paragraphs)


def get_text_from_txt(file):
    return file.read().decode("utf-8", errors="ignore")


def get_text_from_csv(file):
    frame = pd.read_csv(file)
    return frame.to_string(index=False)


def build_pdf_context(pages, max_chars=15000):
    parts = []
    characters_used = 0
    for page_number, text in enumerate(pages, start=1):
        separator = "\n\n" if parts else ""
        page_label = f"[Page {page_number}]\n"
        available_chars = max_chars - characters_used - len(separator) - len(page_label)
        if available_chars <= 0:
            break
        page_text = text[:available_chars]
        parts.append(f"{page_label}{page_text}")
        characters_used += len(separator) + len(page_label) + len(page_text)
        if len(page_text) < len(text):
            break
    return "\n\n".join(parts)


def get_retry_delay_seconds(error):
    details = getattr(error, "details", None)
    if isinstance(details, dict):
        details = details.get("error", details)
        if isinstance(details, dict):
            details = details.get("details", [])
    if not isinstance(details, list):
        return None
    for detail in details:
        if not isinstance(detail, dict) or detail.get("@type") != "type.googleapis.com/google.rpc.RetryInfo":
            continue
        retry_delay = detail.get("retryDelay", "")
        if not isinstance(retry_delay, str):
            continue
        match = re.fullmatch(r"(\d+(?:\.\d+)?)s", retry_delay)
        if match:
            return ceil(float(match.group(1)))
    return None


def generate_gemini_content(contents):
    for attempt in range(2):
        try:
            return client.models.generate_content(
                model=GEMINI_MODEL,
                contents=contents,
            )
        except errors.APIError as error:
            if attempt == 0 and error.code in {500, 502, 503, 504}:
                time.sleep(1)
                continue
            raise


def build_passages(doc_text, pdf_pages):
    source_pages = (
        [(page_number, text) for page_number, text in enumerate(pdf_pages, start=1)]
        if pdf_pages
        else [(None, doc_text)]
    )
    passages = []
    for page_number, page_text in source_pages:
        for segment in re.split(r"(?<=[.!?])\s+|\n{2,}", page_text):
            text = re.sub(r"\s+", " ", segment).strip()
            if text:
                passages.append(
                    {
                        "text": text,
                        "page": page_number,
                        "tokens": frozenset(re.findall(r"\w+", text.casefold())),
                    }
                )
    return passages


def generate_local_answer(question, passages):
    query_terms = {
        token
        for token in re.findall(r"\w+", question.casefold())
        if len(token) > 2 and token not in LOCAL_STOP_WORDS
    }
    summary_request = re.search(r"\b(summary|summarize|overview|key points|highlights)\b", question, re.IGNORECASE)

    if summary_request:
        ranked = sorted(
            enumerate(passages),
            key=lambda item: (-min(len(item[1]["tokens"]), 35), item[0]),
        )[:3]
        selected = [passage for _, passage in sorted(ranked, key=lambda item: item[0])]
        if selected:
            answer = "Local extractive highlights (not an AI-generated summary):\n\n"
            answer += "\n".join(f"- {passage['text'][:400]}" for passage in selected)
        else:
            answer = "No readable passages were found in this document."
    else:
        ranked = []
        for index, passage in enumerate(passages):
            exact_matches = query_terms.intersection(passage["tokens"])
            fuzzy_matches = set()
            for query_term in query_terms - exact_matches:
                if get_close_matches(query_term, list(passage["tokens"]), n=1, cutoff=0.82):
                    fuzzy_matches.add(query_term)
            ranked.append((len(exact_matches) + len(fuzzy_matches) * 0.75, index, passage))
        ranked = [item for item in ranked if item[0] > 0]
        top_matches = sorted(ranked, key=lambda item: (-item[0], item[1]))[:3]
        selected = [passage for _, _, passage in sorted(top_matches, key=lambda item: item[1])]
        if selected:
            answer = "Local text matches (not an AI-generated answer):\n\n"
            answer += "\n".join(f"- {passage['text'][:400]}" for passage in selected)
        else:
            answer = "No direct keyword match was found. Try specific words from the document, or switch to Gemini AI when API access is available."

    sources = sorted({passage["page"] for passage in selected if passage["page"] is not None})
    return {
        "answer": answer,
        "sources": sources,
        "answer_label": "Fast local document search · no API",
    }


def generate_question_suggestions(doc_text):
    sample = doc_text[:30000]
    suggestions = ["Summarize this document"]
    ignored_entities = {
        "chapter", "conclusion", "document", "figure", "introduction",
        "page", "report", "section", "summary", "table", "the", "these",
        "this", "those",
    }
    entities = []
    for match in re.finditer(r"\b[A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2}\b", sample):
        entity = match.group(0)
        if entity.split()[0].casefold() not in ignored_entities and entity not in entities:
            entities.append(entity)
        if len(entities) == 2:
            break
    if entities:
        suggestions.append(f"What does the document say about {entities[0]}?")

    year = re.search(r"\b(?:19|20)\d{2}\b", sample)
    if year:
        suggestions.append(f"What happened in {year.group(0)}?")

    amount = re.search(r"(?:[$€£]\s?\d[\d,]*(?:\.\d{1,2})?|\b\d+(?:\.\d+)?%)", sample)
    if amount and len(suggestions) < 3:
        suggestions.append(f"What does {amount.group(0)} refer to?")

    if len(suggestions) < 3:
        common_terms = Counter(
            token.casefold()
            for token in re.findall(r"\b[A-Za-z][A-Za-z'-]{3,}\b", sample)
            if token.casefold() not in LOCAL_STOP_WORDS
        )
        for term, _ in common_terms.most_common():
            candidate = f"What does the document say about {term}?"
            if candidate not in suggestions:
                suggestions.append(candidate)
            if len(suggestions) == 3:
                break

    defaults = ["What are the key points?", "Find important names"]
    for default in defaults:
        if len(suggestions) == 3:
            break
        suggestions.append(default)
    return suggestions[:3]


def append_local_answer(question, passages):
    item = generate_local_answer(question, passages)
    item["question"] = question
    st.session_state.setdefault("chat_history", []).append(item)


def get_local_passages(doc_text, pdf_pages):
    if "document_passages" not in st.session_state:
        with st.spinner("Preparing local document search..."):
            st.session_state["document_passages"] = build_passages(doc_text, pdf_pages)
    return st.session_state["document_passages"]


def render_brand():
    st.markdown(
        """
        <div class="brand-lockup">
            <div class="brand-mark">D</div>
            <div><div class="brand-name">DocuMind AI</div>
            <div class="brand-subtitle">Intelligent Document Knowledge Assistant</div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_hero():
    status_text = "AI Assistant Ready" if client else "Set up API key"
    status_class = "ready-pill" if client else "ready-pill setup-pill"
    st.markdown(
        f"""
        <div class="hero">
            <div>
                <div class="eyebrow">AI Document Intelligence</div>
                <h1>Your documents, understood.</h1>
                <p>Upload your documents, ask questions, and get accurate answers grounded in your files.</p>
            </div>
            <div class="{status_class}"><span class="ready-dot"></span>{status_text}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_empty_state():
    st.markdown('<div class="section-heading">A clearer way to work with documents</div>', unsafe_allow_html=True)
    feature_columns = st.columns(3)
    features = [
        ("01", "Document analysis", "Extract text and explore PDF, DOCX, TXT, and CSV files."),
        ("02", "Intelligent Q&A", "Ask in natural language and get a concise response."),
        ("03", "Source-based answers", "Keep answers grounded in the uploaded content."),
    ]
    for column, (mark, title, copy) in zip(feature_columns, features):
        with column:
            with st.container(border=True):
                st.markdown(
                    f'<div class="feature-mark">{mark}</div><div class="feature-title">{title}</div>'
                    f'<div class="feature-copy">{copy}</div>',
                    unsafe_allow_html=True,
                )
    st.markdown("<br>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown('<div class="section-heading">Get started in three steps</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="muted-caption">Upload a document &nbsp; / &nbsp; Ask a question &nbsp; / &nbsp; Review the answer and its source</div>',
            unsafe_allow_html=True,
        )
        st.markdown("<br>", unsafe_allow_html=True)
        st.caption("Try asking: “Summarize this document” · “What are the key points?” · “Find important names”")


def render_answer(item):
    with st.chat_message("user"):
        st.markdown(item["question"])
    with st.chat_message("assistant"):
        answer_label = item.get("answer_label", "Generated from uploaded document")
        st.markdown(f'<div class="answer-label">{answer_label}</div>', unsafe_allow_html=True)
        st.markdown(item["answer"])
        with st.expander("Source references"):
            if item["sources"]:
                for page_number in item["sources"]:
                    st.markdown(f'<span class="citation">PDF · Page {page_number}</span>', unsafe_allow_html=True)
            elif answer_label.startswith("Fast local document search"):
                st.caption("Page references are available for PDF documents.")
            else:
                st.caption("No page references were returned for this answer.")
        with st.expander("Copy answer"):
            st.code(item["answer"], language=None)


def render_document_assistant(preserve_document=False):
    render_hero()
    with st.container(border=True):
        st.markdown(
            '<div class="upload-intro"><div class="upload-icon">'
            '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" aria-hidden="true">'
            '<path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 14.5v3A2.5 2.5 0 0 0 7.5 20h9a2.5 2.5 0 0 0 2.5-2.5v-3" '
            'stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
            '</svg></div><div><div class="section-heading" style="margin:0">Upload your document</div>'
            '<div class="muted-caption">Drag your file here or browse to choose one</div></div></div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="muted-caption">PDF · DOCX · TXT · CSV</div>',
            unsafe_allow_html=True,
        )
        uploaded = st.file_uploader(
            "Choose a document",
            type=["pdf", "docx", "txt", "csv"],
            label_visibility="collapsed",
            help="Supported formats: PDF, DOCX, TXT, CSV",
            key=f"document_uploader_{st.session_state.get('uploader_version', 0)}",
        )
        max_upload_mb = st.get_option("server.maxUploadSize")
        st.caption(f"Processed for this session · Maximum file size: {max_upload_mb} MB")

    if not uploaded and not (preserve_document and st.session_state.get("doc_text") is not None):
        st.session_state.pop("active_document_file_id", None)
        st.session_state.pop("document_extraction_version", None)
        st.session_state.pop("doc_text", None)
        st.session_state.pop("pdf_pages", None)
        st.session_state.pop("document_name", None)
        st.session_state.pop("document_size", None)
        st.session_state.pop("document_word_count", None)
        st.session_state.pop("document_passages", None)
        st.session_state.pop("suggested_questions", None)
        st.session_state.pop("document_summary", None)
        render_empty_state()
        return

    if uploaded:
        file_id = uploaded.file_id
        if (
            file_id != st.session_state.get("active_document_file_id")
            or st.session_state.get("document_extraction_version") != DOCUMENT_EXTRACTION_VERSION
        ):
            uploaded.seek(0)
            extension = uploaded.name.rsplit(".", 1)[-1].lower()
            pdf_pages = []
            try:
                with st.spinner("Extracting text from your document..."):
                    if extension == "pdf":
                        pdf_pages = get_pdf_pages(uploaded)
                        doc_text = "\n".join(pdf_pages)
                    elif extension == "docx":
                        doc_text = get_text_from_docx(uploaded)
                    elif extension == "txt":
                        doc_text = get_text_from_txt(uploaded)
                    else:
                        doc_text = get_text_from_csv(uploaded)
            except (PdfReadError, OSError, ValueError) as error:
                st.error(f"Unable to read this document: {error}")
                st.stop()
            st.session_state["active_document_file_id"] = file_id
            st.session_state["document_extraction_version"] = DOCUMENT_EXTRACTION_VERSION
            st.session_state["doc_text"] = doc_text
            st.session_state["pdf_pages"] = pdf_pages
            st.session_state["document_name"] = uploaded.name
            st.session_state["document_size"] = uploaded.size
            st.session_state["document_word_count"] = len(doc_text.split())
            st.session_state["suggested_questions"] = generate_question_suggestions(doc_text)
            st.session_state["chat_history"] = []
            st.session_state.pop("document_summary", None)

    doc_text = st.session_state.get("doc_text", "")
    pdf_pages = st.session_state.get("pdf_pages", [])
    page_count = str(len(pdf_pages)) if pdf_pages else "—"
    word_count = st.session_state.get("document_word_count")
    if word_count is None:
        word_count = len(doc_text.split())
        st.session_state["document_word_count"] = word_count
    size_kb = st.session_state["document_size"] / 1024
    status = "Ready" if doc_text.strip() else "No text found"
    file_type = st.session_state["document_name"].rsplit(".", 1)[-1].upper()

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown('<div class="section-heading">Document overview</div>', unsafe_allow_html=True)
    status_class = "status-tag" if doc_text.strip() else "status-tag status-warning"
    st.markdown(
        f'<div class="document-card"><div><div class="document-name">{html.escape(st.session_state["document_name"])}</div>'
        f'<div class="document-meta">{file_type} · {size_kb:,.1f} KB · {word_count:,} extracted words'
        f' · {page_count} pages</div></div><div class="{status_class}">'
        f'<span class="ready-dot"></span>{status}</div></div>',
        unsafe_allow_html=True,
    )
    st.markdown("<br>", unsafe_allow_html=True)
    metric_columns = st.columns(4)
    metric_columns[0].metric("File type", file_type)
    metric_columns[1].metric("Total pages", page_count)
    metric_columns[2].metric("Extracted words", f"{word_count:,}")
    metric_columns[3].metric("File size", f"{size_kb:,.1f} KB")
    if st.button("Remove document", key="remove_document"):
        st.session_state["uploader_version"] = st.session_state.get("uploader_version", 0) + 1
        for key in (
            "active_document_file_id",
            "document_extraction_version",
            "doc_text",
            "pdf_pages",
            "document_name",
            "document_size",
            "document_word_count",
            "document_passages",
            "suggested_questions",
            "chat_history",
            "document_summary",
        ):
            st.session_state.pop(key, None)
        st.rerun()
    if not doc_text.strip():
        st.warning("No readable text was extracted. Scanned or image-only PDFs may need OCR before they can be searched.")
        return

    with st.expander("Document preview", expanded=False):
        st.caption("Review the extracted text. The preview stays collapsed until you open it.")
        st.text_area("Extracted document text", value=doc_text, height=260, disabled=True, label_visibility="collapsed")

    st.markdown("<br>", unsafe_allow_html=True)
    ask_heading, clear_column = st.columns([0.78, 0.22])
    with ask_heading:
        st.markdown('<div class="section-heading">Ask your document</div>', unsafe_allow_html=True)
    with clear_column:
        if st.button("Clear conversation", key="clear_conversation", use_container_width=True):
            st.session_state["chat_history"] = []
            st.rerun()
    st.caption("Suggested questions based on the uploaded file")
    suggestion_columns = st.columns(3)
    suggestions = st.session_state.get("suggested_questions")
    if suggestions is None:
        suggestions = generate_question_suggestions(doc_text)
        st.session_state["suggested_questions"] = suggestions
    for index, (column, suggestion) in enumerate(zip(suggestion_columns, suggestions)):
        with column:
            if st.button(suggestion, key=f"suggestion_{index}", use_container_width=True):
                st.session_state["question_input"] = suggestion

    answer_mode = st.session_state.get("answer_mode", "Gemini AI (with local fallback)")
    submit_label = "Search document" if answer_mode == "Fast local search (no API)" else "Ask AI"
    with st.form("question_form", clear_on_submit=False):
        question = st.text_input(
            "Question",
            placeholder="Ask anything about your uploaded document...",
            label_visibility="collapsed",
            key="question_input",
        )
        ask_clicked = st.form_submit_button(submit_label, type="primary")

    if ask_clicked:
        if not question.strip():
            st.warning("Enter a question to get started.")
        elif answer_mode == "Fast local search (no API)":
            append_local_answer(question.strip(), get_local_passages(doc_text, pdf_pages))
        else:
            response = None
            api_error = None
            if client is None:
                st.info("Gemini isn't configured. Showing local document matches instead.")
            else:
                if pdf_pages:
                    document_context = build_pdf_context(pdf_pages)
                else:
                    document_context = doc_text[:15000]
                prompt = f"""
You are DocuMind AI. Answer only from the provided document context.
If the answer is not present, say "Not found in this document."
Keep the answer concise (no more than 5 sentences). For PDFs, cite the relevant page
using exact markers such as [Page 2]. Only cite page numbers shown in the context.
Preserve exact names, numbers, dates, units, symbols, and punctuation from the document.
Do not silently correct misspellings or approximate close words.
Do not include a separate source list.

DOCUMENT:
{document_context}

QUESTION: {question.strip()}
ANSWER:
"""
                try:
                    with st.spinner("Asking Gemini about your document..."):
                        response = generate_gemini_content(prompt)
                except errors.APIError as error:
                    api_error = error

            if response is not None and response.text and response.text.strip():
                answer_text = response.text
                valid_pages = set(range(1, len(pdf_pages) + 1))
                cited_pages = {
                    int(match)
                    for match in re.findall(r"\[Page\s+(\d+)\]", answer_text, flags=re.IGNORECASE)
                    if int(match) in valid_pages
                }
                answer = re.sub(r"\s*\[Page\s+\d+\]", "", answer_text, flags=re.IGNORECASE).strip()
                st.session_state.setdefault("chat_history", []).append(
                    {
                        "question": question.strip(),
                        "answer": answer,
                        "sources": sorted(cited_pages),
                        "answer_label": "Gemini 3.8 Flash · API answer",
                    }
                )
            else:
                if api_error and api_error.code == 429:
                    retry_delay = get_retry_delay_seconds(api_error)
                    wait_message = (
                        f"Try again in about {retry_delay} seconds."
                        if retry_delay is not None
                        else "Check your quota before trying again."
                    )
                    st.info(
                        f"Gemini quota reached. {wait_message} Showing local document matches now. "
                        "[View quota](https://ai.dev/rate-limit)."
                    )
                elif api_error:
                    if api_error.code in {500, 502, 503, 504}:
                        st.info(
                            f"Gemini's service is temporarily unavailable (HTTP {api_error.code}) "
                            "after a retry. Showing local document matches now; try again shortly."
                        )
                    else:
                        st.info(
                            f"Gemini request failed (HTTP {api_error.code}). "
                            "Showing local document matches now."
                        )
                elif client is not None:
                    st.info("Gemini returned no answer. Showing local document matches instead.")
                append_local_answer(question.strip(), get_local_passages(doc_text, pdf_pages))

    for item in st.session_state.get("chat_history", []):
        render_answer(item)


def render_chat_history():
    render_hero()
    st.markdown('<div class="section-heading">Chat history</div>', unsafe_allow_html=True)
    history = st.session_state.get("chat_history", [])
    if not history:
        with st.container(border=True):
            st.markdown('<div class="feature-title">No questions yet</div>', unsafe_allow_html=True)
            st.markdown('<div class="feature-copy">Your questions and answers from this session will appear here.</div>', unsafe_allow_html=True)
    else:
        for item in history:
            render_answer(item)
    if st.button("Clear chat history"):
        st.session_state["chat_history"] = []
        st.rerun()


def generate_local_summary(doc_text, pdf_pages):
    passages = build_passages(doc_text, pdf_pages)
    if not passages:
        return None

    def content_score(passage):
        return len(
            {
                token for token in passage["tokens"]
                if len(token) > 3 and token not in LOCAL_STOP_WORDS
            }
        )

    ranked = sorted(
        enumerate(passages),
        key=lambda item: (-content_score(item[1]), item[0]),
    )
    selected = [passage for _, passage in ranked[:5]]
    summary_text = " ".join(passage["text"][:450] for passage in selected[:3])
    term_counts = Counter(
        token.casefold()
        for token in re.findall(r"\b[A-Za-z][A-Za-z'-]{3,}\b", doc_text)
        if token.casefold() not in LOCAL_STOP_WORDS
    )
    topics = [term for term, _ in term_counts.most_common(5)]
    return {
        "content": (
            "### Summary\n"
            f"{summary_text}\n\n"
            "### Key points\n"
            + "\n".join(f"- {passage['text'][:450]}" for passage in selected)
            + "\n\n### Main topics\n"
            + (", ".join(topics) if topics else "No recurring topics could be identified.")
        ),
        "sources": sorted({passage["page"] for passage in selected if passage["page"] is not None}),
        "answer_label": "Extractive summary · selected from document text",
    }


def render_document_summary():
    render_hero()
    doc_text = st.session_state.get("doc_text", "")
    if not doc_text.strip():
        with st.container(border=True):
            st.markdown('<div class="feature-title">Your summary will appear here</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="feature-copy">Upload a document in Document Assistant first. '
                'The summary will be based only on text extracted from that file.</div>',
                unsafe_allow_html=True,
            )
        return

    document_name = st.session_state.get("document_name", "Uploaded document")
    st.markdown(
        f'<div class="section-heading">{html.escape(document_name)}</div>',
        unsafe_allow_html=True,
    )
    controls, _ = st.columns([0.24, 0.76])
    with controls:
        generate_clicked = st.button("Generate summary", type="primary", use_container_width=True)

    if generate_clicked:
        summary = None
        summary_error = None
        if client is not None:
            pdf_pages = st.session_state.get("pdf_pages", [])
            document_context = (
                build_pdf_context(pdf_pages)
                if pdf_pages
                else doc_text[:15000]
            )
            prompt = f"""
You are DocuMind AI. Summarize only the provided document context; do not invent facts.
Return concise Markdown with exactly these sections: Summary, Key points (3-5 bullets),
and Main topics (up to 5 bullets). Keep the entire response under 250 words.
For PDFs, cite source pages using exact markers like [Page 2]. Only cite pages shown below.
Preserve exact names, numbers, dates, units, symbols, and punctuation from the document.

DOCUMENT:
{document_context}
"""
            try:
                with st.spinner("Reading your document and preparing a summary..."):
                    response = generate_gemini_content(prompt)
                if response.text and response.text.strip():
                    summary_text = response.text.strip()
                    valid_pages = set(range(1, len(pdf_pages) + 1))
                    cited_pages = {
                        int(match)
                        for match in re.findall(r"\[Page\s+(\d+)\]", summary_text, flags=re.IGNORECASE)
                        if int(match) in valid_pages
                    }
                    summary_text = re.sub(
                        r"\s*\[Page\s+\d+\]",
                        "",
                        summary_text,
                        flags=re.IGNORECASE,
                    ).strip()
                    summary = {
                        "content": summary_text,
                        "sources": sorted(cited_pages),
                        "answer_label": "Gemini 3.8 Flash · document-based summary",
                    }
            except errors.APIError as error:
                summary_error = error

        if summary is None:
            if client is None:
                st.info("Gemini isn't configured. Showing an extractive summary from the document text.")
            elif summary_error:
                if summary_error.code in {500, 502, 503, 504}:
                    st.info(
                        f"Gemini's service is temporarily unavailable (HTTP {summary_error.code}) "
                        "after a retry. Showing an extractive summary instead; try again shortly."
                    )
                else:
                    st.info(
                        f"Gemini request failed (HTTP {summary_error.code}). "
                        "Showing an extractive summary instead."
                    )
            else:
                st.info("Gemini returned no summary. Showing an extractive summary instead.")
            summary = generate_local_summary(doc_text, st.session_state.get("pdf_pages", []))

        if summary is None:
            st.warning("No readable text was available to summarize.")
            st.session_state.pop("document_summary", None)
        else:
            st.session_state["document_summary"] = summary

    summary = st.session_state.get("document_summary")
    if summary:
        with st.container(border=True):
            st.markdown(
                f'<div class="answer-label">{summary["answer_label"]}</div>',
                unsafe_allow_html=True,
            )
            st.markdown(summary["content"])
            if summary["sources"]:
                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown(
                    "".join(
                        f'<span class="citation">PDF · Page {page_number}</span>'
                        for page_number in summary["sources"]
                    ),
                    unsafe_allow_html=True,
                )
            elif st.session_state.get("pdf_pages"):
                st.caption("No page references were returned for this summary.")


with st.sidebar:
    render_brand()
    st.markdown('<div class="side-label">WORKSPACE</div>', unsafe_allow_html=True)
    active_view = st.radio(
        "Workspace",
        ["Document Assistant", "Document Summary", "Chat History"],
        format_func=lambda view: {
            "Document Assistant": "◉  Document Assistant",
            "Document Summary": "▤  Document Summary",
            "Chat History": "◷  Chat History",
        }[view],
        label_visibility="collapsed",
    )
    previous_view = st.session_state.get("_previous_view", active_view)
    preserve_document = previous_view != active_view and active_view == "Document Assistant"
    st.session_state["_previous_view"] = active_view
    st.markdown('<div class="side-label">DOCUMENTS</div>', unsafe_allow_html=True)
    current_document = st.session_state.get("document_name")
    if current_document:
        sidebar_status = "Ready" if st.session_state.get("doc_text", "").strip() else "No readable text"
        st.markdown(
            f'<div class="sidebar-note"><strong>Uploaded document</strong><br>'
            f'{html.escape(current_document)}<br><span class="muted-caption">{sidebar_status} · this session</span>'
            f'<br><br><strong>Supported formats</strong><br>PDF · DOCX · TXT · CSV</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            '<div class="sidebar-note"><strong>No document yet</strong><br>PDF · DOCX · TXT · CSV</div>',
            unsafe_allow_html=True,
        )
    st.markdown('<div class="side-label">SETTINGS</div>', unsafe_allow_html=True)
    st.selectbox(
        "Answer mode",
        ["Gemini AI (with local fallback)", "Fast local search (no API)"],
        key="answer_mode",
        help="Local search is immediate and does not use Gemini, but returns matching text rather than a generated answer.",
    )
    if st.button("Clear chat", use_container_width=True):
        st.session_state["chat_history"] = []
        st.rerun()
    st.markdown('<div class="side-label">ABOUT DOCUMIND AI</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="sidebar-note">Your documents, understood.<br><br>'
        'Use Gemini when available, or switch to local document matching without an API.</div>',
        unsafe_allow_html=True,
    )

if active_view == "Document Assistant":
    render_document_assistant(preserve_document=preserve_document)
elif active_view == "Document Summary":
    render_document_summary()
else:
    render_chat_history()