# Matter Insight Engine – Case Strategy Edition

This build recenters the product around case structure rather than generic document insight.

## What it does
- Upload **pleadings**, **defence**, **particulars**, and the broader **document collection**.
- Extract a **machine-assisted pleaded fact outline**.
- Classify facts as **agreed / disputed / unclear**.
- Link **helpful / harmful evidence** from the document collection with citations to source documents.
- Suggest **possible missing facts** that appear in the collection but not clearly in the pleaded outline.
- Surface a visible **defensibility layer** so the interface stays cautious rather than overconfident.

## Supported files
- txt, md, csv, json, log, eml, docx
- zip archives containing the above

## Current limitations
- This is a prototype, not legal advice.
- PDF extraction is not included in this build.
- Fact extraction and evidence linking are heuristic and similarity-based.
- Always verify wording and paragraph references against the source documents.

## Run locally
### Windows
Double-click `start_windows.bat`

### Mac / Linux
Run:

```bash
./start_mac_linux.sh
```

Then open:

`http://127.0.0.1:8765`
