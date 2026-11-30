"""Local, version-pinned clause snapshots and exact citation export."""

import argparse
from contextlib import closing
from http.client import HTTPConnection, HTTPException
import json
import math
from pathlib import Path
import re
import sqlite3


MIN_SEMANTIC_SIMILARITY = 0.8


def required_string(obj, key):
    value = obj.get(key)
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{key} must be a nonempty string")
    return value


def import_file(db, path):
    data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("expected a snapshot object")
    document = required_string(data, "document_id")
    version = required_string(data, "version")
    rows = data.get("clauses")
    if not isinstance(rows, list) or not rows:
        raise ValueError("clauses must be a nonempty list")

    citations = {}
    for row in rows:
        if not isinstance(row, dict):
            raise ValueError("expected a clause object")
        key = required_string(row, "clause_id")
        page = row.get("page")
        if type(page) is not int or page < 1:
            raise ValueError("page must be a positive integer")
        if key in citations:
            raise ValueError(f"duplicate clause_id: {key}")
        citations[key] = dict(clause_id=key, page=page, text=required_string(row, "text"))

    payload = json.dumps(citations, sort_keys=True, separators=(",", ":"))
    with db:
        cursor = db.execute("INSERT INTO clause_snapshots VALUES (?, ?, ?) "
                            "ON CONFLICT(document_id, version) DO NOTHING",
                            (document, version, payload))
        inserted = cursor.rowcount == 1
        if not inserted:
            existing = db.execute("SELECT payload FROM clause_snapshots WHERE document_id=? AND version=?",
                                  (document, version)).fetchone()[0]
            if existing != payload:
                raise ValueError("snapshot is immutable; import changed content under a new version")
    return dict(document_id=document, version=version, clauses=len(citations),
                status="imported" if inserted else "existing")


def snapshot(db, document, version):
    row = db.execute("SELECT payload FROM clause_snapshots WHERE document_id=? AND version=?",
                     (document, version)).fetchone()
    if row is None:
        raise ValueError(f"unknown snapshot: {document} {version}")
    return {key: dict(document_id=document, version=version, **clause)
            for key, clause in json.loads(row[0]).items()}


def diff(before, after):
    changes = []
    for key in sorted(before.keys() & after.keys()):
        if any(before[key][field] != after[key][field] for field in ("text", "page")):
            changes.append(dict(before=before[key], after=after[key]))
    return dict(added=[after[k] for k in sorted(after.keys() - before.keys())],
                removed=[before[k] for k in sorted(before.keys() - after.keys())], changed=changes)


def ollama_embed(model, texts):
    vectors = []
    for start in range(0, len(texts), 32):
        batch = texts[start:start + 32]
        body = json.dumps(dict(model=model, input=batch, truncate=False))
        with closing(HTTPConnection("127.0.0.1", 11434, timeout=120)) as connection:
            connection.request("POST", "/api/embed", body, {"Content-Type": "application/json"})
            response = connection.getresponse()
            if response.status != 200:
                raise ValueError(f"local embedding request failed (HTTP {response.status})")
            data = json.load(response)
        result = data.get("embeddings") if isinstance(data, dict) else None
        if not isinstance(result, list) or len(result) != len(batch):
            raise ValueError("invalid local embedding response")
        vectors.extend(result)
    return vectors


def unit_vector(vector):
    if not isinstance(vector, list) or not vector or not all(
            type(n) in (int, float) and math.isfinite(n) for n in vector):
        raise ValueError("invalid embedding vector")
    length = math.hypot(*vector)
    if not length or not math.isfinite(length):
        raise ValueError("invalid embedding norm")
    return [n / length for n in vector]


def words(text):
    # Han bigrams let an unsegmented Chinese query match a longer sentence.
    tokens = set()
    for token in re.findall(r"[\u3400-\u9fff]+|[^\W_]+", text.casefold()):
        if "\u3400" <= token[0] <= "\u9fff" and len(token) > 1:
            tokens.update(token[i:i + 2] for i in range(len(token) - 1))
        else:
            tokens.add(token)
    return tokens


def search(citations, query, limit, embed=None):
    query = query.strip().casefold()
    if not query or limit < 1:
        raise ValueError("search needs a nonempty query and positive limit")
    terms = words(query)
    vectors = None
    if embed:
        vectors = [unit_vector(v) for v in embed([query] + [c["text"] for c in citations])]
        if len(vectors) != len(citations) + 1 or any(len(v) != len(vectors[0]) for v in vectors):
            raise ValueError("embedding dimensions or count differ")
    matches = []
    for index, citation in enumerate(citations):
        text = citation["text"].casefold()
        overlap = len(terms & words(text)) / max(len(terms), 1)
        lexical = overlap + float(query in text)
        similarity = 0.0
        if vectors:
            similarity = max(0, sum(a * b for a, b in zip(vectors[0], vectors[index + 1])))
        exact_id = query == citation["clause_id"].casefold()
        if exact_id or lexical > 0 or similarity >= MIN_SEMANTIC_SIMILARITY:
            score = lexical + similarity
            matches.append((not exact_id, -score, citation["clause_id"], citation))
    return [row[-1] for row in sorted(matches)[:limit]]


def main(argv):
    parser = argparse.ArgumentParser(prog="askdoc clauses", description=__doc__)
    parser.add_argument("--db", default="askdoc_clauses.sqlite3", help="local SQLite file")
    subs = parser.add_subparsers(dest="command", required=True)
    subs.add_parser("import", help="import a curated JSON snapshot").add_argument("file")
    for name in ("cite", "diff", "search"):
        sub = subs.add_parser(name)
        sub.add_argument("document_id")
        sub.add_argument("version")
        if name == "cite":
            sub.add_argument("clause_id")
        if name == "diff":
            sub.add_argument("to_version")
        if name == "search":
            sub.add_argument("query")
            sub.add_argument("--limit", type=int, default=5)
            sub.add_argument("--embed-model", help="installed local Ollama embedding model")
    args = parser.parse_args(argv)
    try:
        with closing(sqlite3.connect(args.db)) as db:
            db.execute("CREATE TABLE IF NOT EXISTS clause_snapshots (document_id TEXT NOT NULL, "
                       "version TEXT NOT NULL, payload TEXT NOT NULL, PRIMARY KEY(document_id, version))")
            if args.command == "import":
                result = import_file(db, args.file)
            else:
                clauses = snapshot(db, args.document_id, args.version)
                if args.command == "cite":
                    if args.clause_id not in clauses:
                        raise ValueError(f"unknown clause: {args.clause_id}")
                    result = clauses[args.clause_id]
                elif args.command == "diff":
                    result = diff(clauses, snapshot(db, args.document_id, args.to_version))
                else:
                    embed = None
                    if args.embed_model:
                        embed = lambda texts: ollama_embed(args.embed_model, texts)
                    result = search(list(clauses.values()), args.query, args.limit, embed)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    except (ValueError, OSError, sqlite3.Error, HTTPException) as error:
        parser.exit(1, f"askdoc clauses: {error}\n")
