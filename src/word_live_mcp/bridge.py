"""All COM objects are created and used on one dedicated STA worker thread."""
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path
import json
import os
import sys
import uuid

from .core import digest, validate_edit


class WordBridge:
    def __init__(self):
        self.worker = ThreadPoolExecutor(max_workers=1, thread_name_prefix="word-sta")
        self.initialized = False
        self.documents = {}
        self.snapshots = {}
        self.reports = {}

    def call(self, method, **kwargs):
        return self.worker.submit(self._dispatch, method, kwargs).result()

    def _dispatch(self, method, kwargs):
        if sys.platform != "win32":
            raise RuntimeError("Run this MCP with Windows Python on the computer running desktop Word.")
        if not self.initialized:
            import pythoncom
            pythoncom.CoInitialize()
            self.initialized = True
        return getattr(self, method)(**kwargs)

    def _app(self):
        import win32com.client
        try:
            return win32com.client.GetActiveObject("Word.Application")
        except Exception as exc:
            raise RuntimeError("Open desktop Word and a document first. Run Word and Codex as the same Windows user, without elevation. If needed, switch focus away from Word once.") from exc

    def list_documents(self):
        app = self._app()
        result = []
        for doc in app.Documents:
            # Keep stable IDs based on COM object equality, never on current active document.
            key = next((k for k, v in self.documents.items() if v == doc), None)
            if key is None:
                key = uuid.uuid4().hex
                self.documents[key] = doc
            result.append({"document_id": key, "name": doc.Name, "path": doc.FullName,
                           "saved": bool(doc.Saved), "read_only": bool(doc.ReadOnly)})
        return result

    def _doc(self, document_id):
        if document_id not in self.documents:
            raise ValueError("Unknown document_id. Call list_documents first.")
        doc = self.documents[document_id]
        _ = doc.Name  # Detect a document closed since discovery.
        return doc

    @staticmethod
    def _stories(doc):
        # Includes main text/tables, notes, headers, footers, and accessible text frames.
        # Word can omit drawing-layer objects; this is reported as a scope limitation.
        for first in doc.StoryRanges:
            current = first
            chain = 0
            while current is not None:
                yield f"{int(current.StoryType)}:{chain}", current
                current = current.NextStoryRange
                chain += 1

    @staticmethod
    def _page(rng):
        point = rng.Duplicate
        point.Collapse(1)  # wdCollapseStart; report start of replacement.
        try:
            physical = int(point.Information(3))
            printed = int(point.Information(1))
            return {"physical": physical if physical > 0 else None,
                    "printed": printed if printed > 0 else None}
        except Exception:
            return {"physical": None, "printed": None}

    def create_snapshot(self, document_id):
        doc = self._doc(document_id)
        doc.Repaginate()
        blocks, fingerprints = [], {}
        for story_id, story in self._stories(doc):
            fingerprints[story_id] = digest(story.Text)
            for i, para in enumerate(story.Paragraphs):
                rng = para.Range.Duplicate
                blocks.append({"block_id": f"{story_id}:{i}", "story": story_id,
                               "text": rng.Text, "page": self._page(rng), "range": rng})
        sid = uuid.uuid4().hex
        self.snapshots[sid] = {"document_id": document_id, "blocks": blocks,
                               "fingerprints": fingerprints, "used": False}
        # Bound retained COM ranges and memory. Reports are kept separately.
        while len(self.snapshots) > 8:
            self.snapshots.pop(next(iter(self.snapshots)))
        return {"snapshot_id": sid, "document_id": document_id, "block_count": len(blocks),
                "page_basis": "Snapshot layout before this correction batch; physical and printed numbers.",
                "scope": "Word StoryRanges: main text including tables, notes, headers, footers and accessible text frames. Some drawing objects may be absent. Header/footer page numbers may be unavailable or refer to the first occurrence."}

    def read_blocks(self, snapshot_id, offset=0, limit=40):
        if offset < 0 or not 1 <= limit <= 100:
            raise ValueError("offset >= 0, limit between 1 and 100 required.")
        snap = self.snapshots[snapshot_id]
        blocks = snap["blocks"]
        return {"snapshot_id": snapshot_id,
                "blocks": [{k: v for k, v in b.items() if k != "range"} for b in blocks[offset:offset+limit]],
                "next_offset": offset + limit if offset + limit < len(blocks) else None}

    def apply_corrections(self, snapshot_id, edits):
        snap = self.snapshots[snapshot_id]
        if snap["used"]:
            raise ValueError("Snapshot already consumed. Create and read a new snapshot.")
        if not 1 <= len(edits) <= 100:
            raise ValueError("Provide 1 to 100 corrections per batch.")
        doc = self._doc(snap["document_id"])
        if doc.ReadOnly or int(doc.ProtectionType) != -1:
            raise ValueError("Document is read-only or protected.")
        current = {key: digest(r.Text) for key, r in self._stories(doc)}
        if current != snap["fingerprints"]:
            raise ValueError("Document text changed since snapshot. Create and read a fresh snapshot.")
        by_id = {b["block_id"]: b for b in snap["blocks"]}
        plan = []
        for edit in edits:
            b = by_id[edit["block_id"]]
            old, new = edit["old_text"], edit["new_text"]
            validate_edit(b["text"], old, new)
            rng = b["range"].Duplicate
            find = rng.Find
            find.ClearFormatting()
            found = find.Execute(FindText=old, MatchCase=True, MatchWholeWord=False,
                                 MatchWildcards=False, MatchSoundsLike=False,
                                 MatchAllWordForms=False, Forward=True, Wrap=0, Format=False)
            if not found or rng.Text != old:
                raise ValueError("Word could not locate the exact literal text; no edits applied.")
            if rng.Fields.Count or rng.Revisions.Count or rng.InlineShapes.Count or rng.ContentControls.Count:
                raise ValueError("Correction touches a field, existing revision, object or content control.")
            # Fields can enclose a range even when Range.Fields.Count is zero.
            if rng.Information(44) or rng.Information(45):
                raise ValueError("Correction is inside a field code/result.")
            start, end = int(rng.Start), int(rng.End)
            for previous in plan:
                if previous["story"] == b["story"] and start < previous["end"] and end > previous["start"]:
                    raise ValueError("Overlapping corrections are not allowed.")
            plan.append({"range": rng, "start": start, "end": end, "story": b["story"],
                         "block_id": b["block_id"], "old_text": old, "new_text": new,
                         "reason": edit["reason"], "page_before": self._page(rng)})
        batch_id = uuid.uuid4().hex
        report = {"batch_id": batch_id, "document_id": snap["document_id"],
                  "snapshot_id": snapshot_id, "document_name": doc.Name,
                  "timestamp": datetime.now(timezone.utc).isoformat(), "changes": [],
                  "status": "applying", "saved_to_document": False}
        self.reports[batch_id] = report
        # Open journal before mutation, so unwritable audit storage blocks edits.
        journal_dir = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "WordLiveMCP" / "reports"
        journal_dir.mkdir(parents=True, exist_ok=True)
        journal = journal_dir / f"{batch_id}.jsonl"
        snap["used"] = True
        original_tracking = bool(doc.TrackRevisions)
        undo_started = False
        with journal.open("x", encoding="utf-8") as log:
            def record(event):
                log.write(json.dumps(event, ensure_ascii=False) + "\n")
                log.flush()
                os.fsync(log.fileno())
            record({"event": "begin", **report})
            try:
                doc.TrackRevisions = True
                doc.Application.UndoRecord.StartCustomRecord("Word Live MCP proofreading")
                undo_started = True
                for item in sorted(plan, key=lambda x: (x["story"], -x["start"])):
                    rng = item["range"]
                    if rng.Text != item["old_text"]:
                        raise ValueError("Text changed during application; remaining corrections stopped.")
                    clean = {k: v for k, v in item.items() if k != "range"}
                    record({"event": "intent", **clean})
                    rng.Text = item["new_text"]
                    # Text in Track Changes can include deleted runs; log successful COM replacement.
                    report["changes"].append(clean)
                    record({"event": "applied", **clean})
                report["status"] = "completed"
            except Exception as exc:
                report["status"] = "partial_failure"
                report["error"] = str(exc)
            finally:
                try:
                    if undo_started:
                        doc.Application.UndoRecord.EndCustomRecord()
                    doc.TrackRevisions = original_tracking
                except Exception as exc:
                    report["cleanup_error"] = str(exc)
                report["journal_path"] = str(journal)
                record({"event": "end", **report})
        return report

    def get_change_report(self, batch_id):
        return self.reports[batch_id]

    def save_document(self, document_id):
        doc = self._doc(document_id)
        if not doc.Path:
            raise ValueError("New document: save it once manually in Word before using this tool.")
        doc.Save()
        return {"document_id": document_id, "saved": bool(doc.Saved), "path": doc.FullName}
