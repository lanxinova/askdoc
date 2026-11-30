import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
V1 = {"document_id": "SAMPLE", "version": "v1", "clauses": [
    {"clause_id": "4.1", "page": 2, "text": "  每日检查记录。\n留存原文。 "},
    {"clause_id": "5.2", "page": 3, "text": "A supervisor signs the register."},
]}
V2 = {"document_id": "SAMPLE", "version": "v2", "clauses": [
    {"clause_id": "4.1", "page": 4, "text": V1["clauses"][0]["text"]},
    {"clause_id": "6.1", "page": 5, "text": "A reviewer signs the register."},
]}


class ClauseCommandTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.db = self.folder / "library.db"

    def command(self, *args, ok=True):
        result = subprocess.run([sys.executable, str(ROOT / "ask_doc.py"), "clauses",
                                 "--db", str(self.db), *args], capture_output=True,
                                encoding="utf-8")
        if ok:
            self.assertEqual(result.returncode, 0, result.stderr + result.stdout)
            return json.loads(result.stdout)
        self.assertNotEqual(result.returncode, 0)
        self.assertNotIn("Traceback", result.stderr)
        return result.stderr

    def ingest(self, snapshot, **kwargs):
        file = self.folder / "input.json"
        file.write_text(json.dumps(snapshot, ensure_ascii=False), encoding="utf-8")
        return self.command("import", str(file), **kwargs)

    def test_idempotent_import_and_exact_export(self):
        self.assertEqual(self.ingest(V1)["status"], "imported")
        self.assertEqual(self.ingest(dict(V1, clauses=list(reversed(V1["clauses"]))))["status"], "existing")
        self.assertEqual(self.command("cite", "SAMPLE", "v1", "4.1"),
                         dict(document_id="SAMPLE", version="v1", **V1["clauses"][0]))

    def test_conflicting_import_preserves_original(self):
        self.ingest(V1)
        self.assertIn("immutable", self.ingest(dict(V2, version="v1"), ok=False))
        self.assertEqual(self.command("cite", "SAMPLE", "v1", "4.1")["page"], 2)

    def test_invalid_import_is_atomic(self):
        for bad in [dict(V1["clauses"][0]), {"clause_id": "6", "page": True, "text": "X"}]:
            self.ingest(dict(V1, clauses=[V1["clauses"][0], bad]), ok=False)
            self.assertIn("unknown", self.command("cite", "SAMPLE", "v1", "4.1", ok=False))

    def test_all_citation_fields_have_strict_types(self):
        for key in ("document_id", "version"):
            for invalid in ("  ", 1):
                with self.subTest(key=key, invalid=invalid):
                    error = self.ingest(dict(V1, **{key: invalid}), ok=False)
                    self.assertIn(key, error)
        for key, invalid in [("clause_id", "  "), ("text", 1), ("text", "\t"),
                             ("page", 0), ("page", -1), ("page", 1.0), ("page", "1")]:
            with self.subTest(key=key, invalid=invalid):
                clause = dict(V1["clauses"][0], **{key: invalid})
                error = self.ingest(dict(V1, clauses=[clause]), ok=False)
                self.assertIn(key, error)

    def test_diff_includes_page_changes_and_missing_version_fails(self):
        self.ingest(V1)
        self.ingest(V2)
        delta = self.command("diff", "SAMPLE", "v1", "v2")
        self.assertEqual([x["clause_id"] for x in delta["added"]], ["6.1"])
        self.assertEqual([x["clause_id"] for x in delta["removed"]], ["5.2"])
        self.assertEqual(delta["changed"][0]["before"]["page"], 2)
        self.assertEqual(delta["changed"][0]["after"]["page"], 4)
        self.assertIn("unknown", self.command("diff", "SAMPLE", "v2", "v3", ok=False))

    def test_search_is_scoped_and_handles_chinese_and_clause_ids(self):
        self.ingest(V1)
        self.ingest(V2)
        self.assertEqual(self.command("search", "SAMPLE", "v1", "检查")[0]["clause_id"], "4.1")
        self.assertEqual(self.command("search", "SAMPLE", "v2", "6.1")[0]["page"], 5)
        self.assertEqual(self.command("search", "SAMPLE", "v1", "absent"), [])
        self.assertEqual(self.command("search", "SAMPLE", "v2", "supervisor"), [])

    def test_hybrid_includes_semantically_related_clause(self):
        from clause_store import search
        docs = [dict(document_id="SAMPLE", version="v1", **c) for c in V1["clauses"]]
        def embed(texts):
            self.assertEqual(texts, ["manager"] + [c["text"] for c in docs])
            return [[1, 0], [0, 1], [1, 0]]
        self.assertEqual(search(docs, "manager", 5, embed), [docs[1]])

    def test_weak_positive_similarity_alone_returns_no_evidence(self):
        from clause_store import search
        docs = [dict(document_id="SAMPLE", version="v1", **V1["clauses"][1])]
        def embed(texts):
            return [[1, 0], [0.1, 0.995]]
        self.assertEqual(search(docs, "unrelated", 5, embed), [])
