# Extraction sequence

```mermaid
sequenceDiagram
 participant P as Python extractor
 participant O as PyMuPDF and OCR
 participant A as OpenRouter
 participant D as Excel output
 P->>O: Render PDF pages at 300 DPI
 P->>O: Detect emissions keywords
 alt Relevant pages found
 O-->>P: Selected pages
 else No match
 O-->>P: Full-document fallback
 end
 P->>A: Gemini visual extraction
 A-->>P: Structured JSON
 opt Graphical estimate
 P->>A: Claude visual review
 A-->>P: Reviewed values
 end
 P->>P: Arithmetic consistency check
 P->>D: Save incremental results
```
