# Discovery sequence

```mermaid
sequenceDiagram
 participant P as Python sourcing
 participant G as Google Search API
 participant W as Company web server
 P->>P: Normalize company name
 P->>W: Test predicted domains
 alt Domain found
 W-->>P: HTTP 200
 else Prediction fails
 P->>G: Search company
 G-->>P: Titles and URLs
 P->>P: Filter irrelevant domains
 P->>W: Validate URL
 W-->>P: HTTP response
 end
 P->>P: Save candidate URL for human review
```
