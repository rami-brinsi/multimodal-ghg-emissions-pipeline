# Collection sequence

```mermaid
sequenceDiagram
 participant P as Python crawler
 participant W as Web server
 participant D as Local storage
 loop Up to configured page limit
 P->>W: Request page
 W-->>P: HTML
 P->>P: Parse links with BeautifulSoup
 alt Relevant PDF
 P->>W: Download PDF
 W-->>P: Binary content
 P->>P: Compute MD5 fingerprint
 alt Unique document
 P->>D: Archive report
 else Duplicate
 P->>P: Skip duplicate
 end
 else Internal link
 P->>P: Add to queue
 end
 end
 P->>D: Export Excel summary and JSON checkpoint
```
