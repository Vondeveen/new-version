from __future__ import annotations

import csv
import io
import json
import math
import os
import re
import tempfile
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles
import uvicorn

try:
    import docx  # python-docx
except Exception:
    docx = None

APP_DIR = Path(__file__).resolve().parent
STATIC_DIR = APP_DIR / "static"
PORT = int(os.environ.get("PORT", "8765"))

app = FastAPI(title="Matter Insight Engine – Case Strategy Edition")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

STOPWORDS = {
    "the","and","for","that","with","this","from","have","will","would","there","their",
    "about","into","after","before","were","was","been","being","shall","could","should",
    "they","them","than","then","also","just","such","some","each","only","other","more",
    "most","very","much","many","your","ours","ourselves","ours","because","while","where",
    "when","which","what","who","whom","whose","over","under","between","within","without",
    "onto","upon","during","through","against","into","here","there","these","those","does",
    "did","doing","done","had","has","having","not","but","you","our","any","all","may",
    "can","its","it's","him","her","his","hers","she","himself","herself","we","us","are",
    "is","a","an","of","to","in","on","or","as","at","by","be","if","it","no","so",
    "do","i","he","my","me","than","per","re","fw","fwd","subject","regarding"
}

RISK_PATTERNS = {
    "Legal escalation": [r"lawyer", r"counsel", r"legal", r"claim", r"plead", r"litigation", r"breach", r"liability", r"settlement"],
    "Privilege indicators": [r"privileged", r"without prejudice", r"legal advice", r"confidential legal", r"outside counsel"],
    "Financial stress": [r"budget", r"cost", r"overrun", r"invoice", r"payment", r"funding", r"shortfall"],
    "Delay / delivery pressure": [r"delay", r"deadline", r"late", r"urgent", r"slip", r"missed"],
    "Reputational concern": [r"press", r"public", r"reputation", r"media", r"brand", r"embarrass"],
}

FACT_HINTS = [
    r"plead", r"allege", r"contend", r"state", r"say", r"assert", r"deny", r"admit", r"failed", r"breach",
    r"did not", r"was", r"were", r"agreed", r"caused", r"represented", r"promised", r"delivered", r"delayed"
]

ADMISSION_PATTERNS = [r"admits?", r"agrees?", r"accepts?", r"does not dispute", r"concedes?"]
DENIAL_PATTERNS = [r"denies?", r"disputes?", r"rejects?", r"does not admit", r"not admitted"]


def safe_text(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def sentence_split(text: str) -> list[str]:
    text = re.sub(r"\r", "\n", text)
    text = re.sub(r"\n{2,}", "\n\n", text)
    parts = re.split(r"(?<=[.!?])\s+|\n+", text)
    return [safe_text(p) for p in parts if safe_text(p)]


def tokenize(text: str) -> list[str]:
    return [t for t in re.findall(r"[A-Za-z][A-Za-z\-']+", text.lower()) if t not in STOPWORDS and len(t) > 2]


def keyword_set(text: str) -> set[str]:
    return set(tokenize(text))


def jaccard(a: set[str], b: set[str]) -> float:
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def split_paragraphs_with_refs(text: str) -> list[dict[str, Any]]:
    paras = []
    for i, block in enumerate(re.split(r"\n\s*\n", text), start=1):
        block = safe_text(block)
        if block:
            paras.append({"ref": f"para {i}", "text": block})
    if not paras:
        for i, line in enumerate(sentence_split(text), start=1):
            paras.append({"ref": f"line {i}", "text": line})
    return paras


def extract_text_from_bytes(filename: str, data: bytes) -> str:
    name = filename.lower()
    if name.endswith((".txt", ".md", ".csv", ".json", ".log", ".eml")):
        for enc in ("utf-8", "utf-8-sig", "latin-1"):
            try:
                return data.decode(enc)
            except Exception:
                pass
        return ""
    if name.endswith(".docx") and docx is not None:
        try:
            d = docx.Document(io.BytesIO(data))
            return "\n".join(p.text for p in d.paragraphs)
        except Exception:
            return ""
    return ""


async def read_uploaded_group(files: list[UploadFile]) -> tuple[list[dict[str, Any]], list[str]]:
    docs: list[dict[str, Any]] = []
    notes: list[str] = []
    for uf in files or []:
        raw = await uf.read()
        fname = uf.filename or "unnamed"
        if fname.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    added = 0
                    for info in zf.infolist():
                        if info.is_dir():
                            continue
                        inner_name = info.filename
                        try:
                            data = zf.read(info)
                        except Exception:
                            continue
                        text = extract_text_from_bytes(inner_name, data)
                        if safe_text(text):
                            docs.append({"name": Path(inner_name).name, "path": inner_name, "text": text})
                            added += 1
                    notes.append(f"Expanded archive {fname} into {added} readable files.")
            except Exception:
                notes.append(f"Could not read archive {fname}.")
        else:
            text = extract_text_from_bytes(fname, raw)
            if safe_text(text):
                docs.append({"name": fname, "path": fname, "text": text})
            else:
                notes.append(f"Skipped unreadable file {fname}.")
    return docs, notes


def score_evidence_for_fact(fact_text: str, docs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    fact_kw = keyword_set(fact_text)
    results = []
    for d in docs:
        text = d["text"]
        sents = sentence_split(text)
        best_sent = ""
        best_score = 0.0
        contradict = False
        for sent in sents[:120]:
            kws = keyword_set(sent)
            overlap = jaccard(fact_kw, kws)
            if overlap > best_score:
                best_score = overlap
                best_sent = sent
                if re.search(r"\b(no|not|never|deny|denied|dispute|disputed|reject|rejected|incorrect)\b", sent.lower()):
                    contradict = True
        if best_score >= 0.12:
            results.append({
                "doc": d["name"],
                "snippet": best_sent[:280],
                "score": round(best_score, 3),
                "direction": "contradicts" if contradict else "supports",
                "doc_id": d["id"],
            })
    results.sort(key=lambda x: x["score"], reverse=True)
    return results[:8]


def fact_candidate_strength(text: str) -> int:
    score = 0
    lower = text.lower()
    for pat in FACT_HINTS:
        if re.search(pat, lower):
            score += 1
    score += min(4, len(keyword_set(text)) // 4)
    return score


def normalize_fact(text: str) -> str:
    text = re.sub(r"\b(the plaintiff|plaintiff|claimant|applicant)\b", "plaintiff", text, flags=re.I)
    text = re.sub(r"\b(the defendant|defendant|respondent)\b", "defendant", text, flags=re.I)
    return safe_text(text)


def extract_fact_rows(source_name: str, label: str, docs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows = []
    for doc in docs:
        text = doc["text"]
        for para in split_paragraphs_with_refs(text):
            parasents = sentence_split(para["text"])
            for sent in parasents:
                if len(sent) < 35:
                    continue
                if fact_candidate_strength(sent) < 2:
                    continue
                rows.append({
                    "fact": normalize_fact(sent),
                    "pleaded_by": label,
                    "source_doc": doc["name"],
                    "source_ref": para["ref"],
                    "source_group": source_name,
                })
    # dedupe similar
    deduped = []
    seen = []
    for row in rows:
        kws = keyword_set(row["fact"])
        if any(jaccard(kws, prev) > 0.72 for prev in seen):
            continue
        seen.append(kws)
        deduped.append(row)
    return deduped[:40]


def build_fact_matrix(pleadings: list[dict[str, Any]], defence: list[dict[str, Any]], particulars: list[dict[str, Any]], collection: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    pl_facts = extract_fact_rows("pleadings", "Plaintiff", pleadings)
    df_facts = extract_fact_rows("defence", "Defendant", defence)
    pt_facts = extract_fact_rows("particulars", "Particulars", particulars)
    all_primary = pl_facts + pt_facts
    matrix = []
    for idx, fact in enumerate(all_primary, start=1):
        fact_kw = keyword_set(fact["fact"])
        status = "Unclear"
        opposing_ref = None
        confidence = 0.45
        for other in df_facts:
            sim = jaccard(fact_kw, keyword_set(other["fact"]))
            if sim >= 0.18:
                status = "Disputed"
                opposing_ref = f"{other['source_doc']} ({other['source_ref']})"
                confidence = min(0.92, 0.55 + sim)
                if any(re.search(p, other["fact"].lower()) for p in ADMISSION_PATTERNS):
                    status = "Agreed"
                if any(re.search(p, other["fact"].lower()) for p in DENIAL_PATTERNS):
                    status = "Disputed"
                break
        evidence = score_evidence_for_fact(fact["fact"], collection)
        if status == "Unclear" and len(evidence) >= 3:
            confidence = 0.65
        elif status == "Unclear":
            confidence = 0.42
        matrix.append({
            "id": f"fact-{idx}",
            "fact": fact["fact"],
            "pleaded_by": fact["pleaded_by"],
            "status": status,
            "source": f"{fact['source_doc']} ({fact['source_ref']})",
            "opposing_reference": opposing_ref,
            "confidence": round(confidence, 2),
            "evidence": evidence,
            "helpful_count": sum(1 for e in evidence if e["direction"] == "supports"),
            "harmful_count": sum(1 for e in evidence if e["direction"] == "contradicts"),
            "warnings": [
                "Machine-assisted draft only.",
                "Verify pleaded fact wording against source paragraphs.",
                "Evidence links are keyword/similarity based and may be incomplete.",
            ],
        })
    # missing facts from collection not in matrix
    matrix_kw = [keyword_set(m["fact"]) for m in matrix]
    missing = []
    candidate_sentences = []
    for doc in collection[:250]:
        for sent in sentence_split(doc["text"])[:50]:
            if len(sent) < 45:
                continue
            kws = keyword_set(sent)
            if len(kws) < 5:
                continue
            if max([jaccard(kws, mk) for mk in matrix_kw] or [0]) < 0.1:
                candidate_sentences.append((sent, doc["name"], kws))
    # score candidates by risk patterns and repetition
    counts = Counter(sent for sent, _, _ in candidate_sentences)
    ranked = []
    for sent, docname, kws in candidate_sentences:
        risk_bonus = sum(1 for pats in RISK_PATTERNS.values() if any(re.search(p, sent.lower()) for p in pats))
        ranked.append((len(kws) + risk_bonus * 2 + counts[sent], sent, docname))
    seen = []
    for score, sent, docname in sorted(ranked, reverse=True)[:200]:
        kws = keyword_set(sent)
        if any(jaccard(kws, s) > 0.55 for s in seen):
            continue
        seen.append(kws)
        missing.append({
            "fact": sent,
            "doc": docname,
            "reason": "Appears repeatedly or carries dispute/risk language, but is not clearly reflected in the pleaded fact outline.",
        })
        if len(missing) >= 8:
            break
    return matrix, missing


def build_overview(matrix: list[dict[str, Any]], missing: list[dict[str, Any]], collection: list[dict[str, Any]]) -> dict[str, Any]:
    disputed = [m for m in matrix if m["status"] == "Disputed"]
    agreed = [m for m in matrix if m["status"] == "Agreed"]
    unclear = [m for m in matrix if m["status"] == "Unclear"]

    people = Counter()
    for doc in collection[:300]:
        for match in re.findall(r"\b[A-Z][a-z]+\s+[A-Z][a-z]+\b", doc["text"]):
            people[match] += 1
    top_people = [{"name": n, "count": c} for n, c in people.most_common(8)]

    risk_summary = []
    for name, patterns in RISK_PATTERNS.items():
        hits = []
        for d in collection:
            text = d["text"].lower()
            count = sum(len(re.findall(p, text)) for p in patterns)
            if count:
                hits.append((count, d["name"]))
        if hits:
            total = sum(c for c, _ in hits)
            severity = "High" if total >= 18 else "Medium" if total >= 7 else "Low"
            risk_summary.append({
                "name": name,
                "severity": severity,
                "count": total,
                "top_docs": [doc for _, doc in sorted(hits, reverse=True)[:4]],
            })

    narrative = (
        f"This machine-assisted draft identified {len(matrix)} candidate pleaded facts across the uploaded case materials. "
        f"At present, {len(disputed)} appear disputed, {len(agreed)} appear agreed, and {len(unclear)} remain unclear on the current inputs. "
        f"The next review step should focus on disputed facts with the thinnest evidence support and on any potentially missing facts suggested from the document collection."
    )

    next_steps = [
        "Verify each disputed fact against the cited pleading / defence paragraphs before relying on the table.",
        "Open the highest-value evidence links for disputed facts with both helpful and harmful material.",
        "Review suggested missing facts and decide whether any should be added to the case theory or particulars.",
    ]

    return {
        "narrative": narrative,
        "counts": {
            "facts": len(matrix),
            "disputed": len(disputed),
            "agreed": len(agreed),
            "unclear": len(unclear),
            "missing": len(missing),
        },
        "top_people": top_people,
        "risks": risk_summary[:5],
        "next_steps": next_steps,
        "defensibility": [
            "All outputs are machine-assisted drafts and should be checked against source pleadings and evidence.",
            "Each fact row keeps a source paragraph reference and confidence estimate.",
            "Evidence matches are similarity-based and may miss nuance, context, or contrary material.",
        ],
    }


@app.get("/")
async def index() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.post("/api/analyze")
async def analyze(
    pleadings: list[UploadFile] = File(default=[]),
    defence: list[UploadFile] = File(default=[]),
    particulars: list[UploadFile] = File(default=[]),
    collection: list[UploadFile] = File(default=[]),
):
    pleading_docs, notes1 = await read_uploaded_group(pleadings)
    defence_docs, notes2 = await read_uploaded_group(defence)
    particulars_docs, notes3 = await read_uploaded_group(particulars)
    collection_docs, notes4 = await read_uploaded_group(collection)

    all_docs = pleading_docs + defence_docs + particulars_docs + collection_docs
    for i, d in enumerate(all_docs, start=1):
        d["id"] = f"doc-{i}"

    if not pleading_docs and not defence_docs and not particulars_docs:
        return JSONResponse({"error": "Please upload at least pleadings, defence, or particulars."}, status_code=400)
    if not collection_docs:
        return JSONResponse({"error": "Please upload a document collection to link evidence."}, status_code=400)

    matrix, missing = build_fact_matrix(pleading_docs, defence_docs, particulars_docs, collection_docs)
    overview = build_overview(matrix, missing, collection_docs)

    docs_index = [{
        "id": d["id"],
        "name": d["name"],
        "group": "collection" if d in collection_docs else ("pleadings" if d in pleading_docs else ("defence" if d in defence_docs else "particulars")),
        "text": d["text"][:15000],
    } for d in all_docs]

    return {
        "generated_at": datetime.utcnow().isoformat() + "Z",
        "notes": notes1 + notes2 + notes3 + notes4,
        "overview": overview,
        "fact_matrix": matrix,
        "missing_facts": missing,
        "documents": docs_index,
    }


@app.post("/api/export/fact-matrix.csv")
async def export_fact_matrix_csv(
    pleadings: list[UploadFile] = File(default=[]),
    defence: list[UploadFile] = File(default=[]),
    particulars: list[UploadFile] = File(default=[]),
    collection: list[UploadFile] = File(default=[]),
):
    pleading_docs, _ = await read_uploaded_group(pleadings)
    defence_docs, _ = await read_uploaded_group(defence)
    particulars_docs, _ = await read_uploaded_group(particulars)
    collection_docs, _ = await read_uploaded_group(collection)
    all_docs = pleading_docs + defence_docs + particulars_docs + collection_docs
    for i, d in enumerate(all_docs, start=1):
        d["id"] = f"doc-{i}"
    if not collection_docs:
        return JSONResponse({"error": "Please upload a document collection to link evidence."}, status_code=400)
    matrix, _ = build_fact_matrix(pleading_docs, defence_docs, particulars_docs, collection_docs)
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["fact", "pleaded_by", "status", "source", "confidence", "helpful_count", "harmful_count", "top_evidence"])
    for row in matrix:
        top_evidence = " | ".join(f"{e['direction']}: {e['doc']} ({e['score']})" for e in row['evidence'][:3])
        writer.writerow([row['fact'], row['pleaded_by'], row['status'], row['source'], row['confidence'], row['helpful_count'], row['harmful_count'], top_evidence])
    return PlainTextResponse(buf.getvalue(), media_type='text/csv', headers={"Content-Disposition": "attachment; filename=fact_matrix.csv"})


if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=PORT)
