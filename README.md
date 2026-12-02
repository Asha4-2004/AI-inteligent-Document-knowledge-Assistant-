# DocuMind AI

## Project Overview

DocuMind AI is a Streamlit document assistant. Upload a PDF, DOCX, TXT, or CSV file, then ask questions about its extracted text. Gemini generates answers when available; local keyword search provides a no-API option and fallback.

---

## Problem Statement

Finding specific facts in long documents can take time, especially when users have to search manually. DocuMind AI makes document text easier to explore with natural-language questions and source references.

---

## Solution Summary

The app extracts text from an uploaded document and shows its basic details and a collapsible preview. In Gemini mode, it sends up to 15,000 characters of context and the question to Gemini 3.8 Flash. Fast local mode searches for matching passages without an API call. If Gemini is unavailable or quota-limited, the app returns local matches instead. The Document Summary view creates a document-grounded summary with Gemini when available and selected text excerpts when it is not.

---

## Tech Stack

- **Language:** Python 3.13 (validated in the development environment)
- **Backend and UI:** Streamlit
- **Styling:** Custom CSS and Streamlit components
- **Document extraction:** PyPDF2, PyMuPDF, python-docx, pandas
- **LLM / AI model:** Google Gemini API, `gemini-3.8-flash`
- **Configuration:** python-dotenv and `GOOGLE_API_KEY`
- **Database / vector database:** None; documents and chat history use Streamlit session state
- **Cloud / hosting:** Not deployed; currently runs locally
- **Version control:** No Git remote is configured for this project workspace

---

## Project Structure

```text
DocuMind/
├── app.py            # Streamlit UI, document processing, Gemini and local search
├── requirements.txt  # Python dependencies
├── README.md         # Project documentation
└── .gitignore        # Excludes local keys and Python cache
```

Keep local `.env` and `api_key.txt` files out of source control; never put API keys in the README.

---

## Setup Instructions

### 1. Open the project directory

If you have cloned or downloaded the project, open a terminal in its root directory:

```powershell
cd "C:\path\to\DocuMind"
```

### 2. Create and activate a Conda environment

```powershell
conda create -n documind python=3.13 -y
conda activate documind
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Scanned or image-only PDFs use Tesseract OCR. Windows users can install it with
`winget install -e --id UB-Mannheim.TesseractOCR`; Streamlit Cloud installs it from
the root `packages.txt` file.

### 4. Configure Gemini (optional)

Set the key for the current PowerShell session:

```powershell
$env:GOOGLE_API_KEY = "your-api-key"
```

Alternatively, add `GOOGLE_API_KEY=your-api-key` to a local `.env` file. Do not commit the file. Gemini mode requires a valid key; local search does not.

### 5. Run the app

```powershell
python -m streamlit run app.py
```

Open the local URL printed by Streamlit, usually `http://localhost:8501`. The app is Streamlit-based, so run it with Streamlit rather than `python app.py`.

---

## Deployment

**Live demo:** Not deployed. Run locally using the setup steps above.

---

## Demo Video

**YouTube link:** Not recorded yet. Add a 2–3 minute walkthrough before submitting or publishing the project.

---

## Features

- Upload PDF, DOCX, TXT, and CSV documents; view extracted word count and PDF page count
- Automatically OCR scanned or image-only PDF pages at higher resolution when normal text extraction finds too little text
- Prefer the PDF text extraction that better preserves word spacing, then use OCR when a page has little readable text
- Preserve document names, numbers, symbols, and punctuation in extracted context and AI prompts
- Use fuzzy local keyword matching to tolerate small OCR mistakes
- Ask document questions using Gemini 3.8 Flash and receive concise answers with model-provided PDF page references
- Switch to fast local keyword search that does not require an API key
- Automatically use local matching when Gemini is unavailable or request quota is exhausted
- Generate a concise document-based summary with key points and topics, using an extractive fallback when Gemini is unavailable
- Get clickable question suggestions based on names, years, and terms in the uploaded text
- Review extracted text in a collapsed preview and keep chat history for the current session

The local summary fallback selects passages from the uploaded text and reports recurring terms; it does not generate or infer new document facts.

---

## Technical Architecture

```text
User uploads a document
        |
        v
Streamlit reads and extracts text
        |
        +---- Gemini mode ----> Up to 15,000 characters + question
        |                              |
        |                              v
        |                       Gemini 3.8 Flash
        |                              |
        |                              v
        |                       Answer and optional page citations
        |
        +---- Local mode / Gemini error ----> Keyword-match extracted passages
                                                |
                                                v
                                      Result and PDF page references
        |
        +---- Document Summary view ----> Gemini summary or extractive text fallback
```

There is no separate REST backend, database, or vector search service. OCR is performed locally through PyMuPDF and requires bundled Tesseract OCR support.

---

## Testing

There is no automated test suite yet. Validation performed during development:

```powershell
python -m py_compile app.py
```

The local search flow was also manually checked with a sample question and document passage.

---

## Known Limitations

- Local search returns matching passages, not a generative answer; queries that use words from the document work best.
- Gemini only receives up to the first 15,000 characters of extracted text, so relevant content beyond that limit may be missed.
- Gemini-generated page citations are checked for valid page numbers but are not independently verified against the cited text.
- OCR accuracy for scanned PDFs depends on scan quality, resolution, handwriting, and language support.
- Documents and chat history are held in session state and are not saved to a persistent library.
- Gemini quota and response time depend on the Google API account and service availability.
- There is no login system or persistent document/chat history.

---

## References and AI Tools Used

- [Streamlit documentation](https://docs.streamlit.io/)
- [Google Gemini API documentation](https://ai.google.dev/gemini-api/docs)
- [Google Gen AI Python SDK](https://googleapis.github.io/python-genai/)
- [PyPDF2 documentation](https://pypdf.readthedocs.io/en/latest/)
- **Runtime AI:** Google Gemini API with `gemini-3.8-flash`
- **Development assistance:** GitHub Copilot

---

## License

No license file is currently included. Add a `LICENSE` file before distributing the project under a specific open-source license.

---

## Acknowledgements

Thanks to the maintainers of Streamlit, PyPDF2, python-docx, pandas, and the Google Gen AI Python SDK.
