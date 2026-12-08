import pytest
from word_live_mcp.bridge import WordBridge
from word_live_mcp.core import digest


class Doc:
    ReadOnly = False
    ProtectionType = -1


class Story:
    Text = 'новый текст'


def test_stale_snapshot_blocks_mutation():
    bridge = WordBridge()
    bridge.documents['doc'] = Doc()
    bridge._doc = lambda _: bridge.documents['doc']
    bridge._stories = lambda _: [('1:0', Story())]
    bridge.snapshots['s'] = {'document_id': 'doc', 'used': False,
                             'fingerprints': {'1:0': digest('старый текст')}}
    with pytest.raises(ValueError, match='changed since snapshot'):
        bridge.apply_corrections('s', [{'old_text': 'старый'}])
    assert bridge.snapshots['s']['used'] is False
    bridge.worker.shutdown()


def test_replay_rejected_before_accessing_word():
    bridge = WordBridge()
    bridge.snapshots['s'] = {'used': True}
    with pytest.raises(ValueError, match='consumed'):
        bridge.apply_corrections('s', [{}])
    bridge.worker.shutdown()


class Count:
    Count = 0


class FakeFind:
    def __init__(self, rng):
        self.rng = rng

    def ClearFormatting(self):
        pass

    def Execute(self, **kw):
        old = kw['FindText']
        self.rng.Start = self.rng.doc.text.index(old)
        self.rng.End = self.rng.Start + len(old)
        return True


class FakeRange:
    Fields = Revisions = InlineShapes = ContentControls = Count()

    def __init__(self, doc, start=0, end=None):
        self.doc, self.Start = doc, start
        self.End = len(doc.text) if end is None else end

    @property
    def Duplicate(self):
        return FakeRange(self.doc, self.Start, self.End)

    @property
    def Text(self):
        return self.doc.text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        assert self.doc.TrackRevisions is True
        if value == 'FAIL':
            raise RuntimeError('Simulated Word failure')
        self.doc.text = self.doc.text[:self.Start] + value + self.doc.text[self.End:]
        self.End = self.Start + len(value)

    @property
    def Find(self):
        return FakeFind(self)

    def Information(self, key):
        return 2 if key in (1, 3) else False

    def Collapse(self, _):
        self.End = self.Start


class Undo:
    def StartCustomRecord(self, _):
        pass

    def EndCustomRecord(self):
        pass


class FakeDoc(Doc):
    Name = 'test.docx'
    TrackRevisions = False

    def __init__(self):
        self.text = 'ошбка и опчатка'
        self.Application = type('Application', (), {'UndoRecord': Undo()})()


@pytest.mark.parametrize('replacement,status,count', [
    ('ошибка', 'completed', 2), ('FAIL', 'partial_failure', 1)
])
def test_tracked_batch_report_and_partial_failure(tmp_path, monkeypatch, replacement, status, count):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path))
    bridge = WordBridge()
    doc = FakeDoc()
    bridge._doc = lambda _: doc
    bridge._stories = lambda _: [('1:0', type('Story', (), {'Text': doc.text})())]
    block = {'block_id': 'b', 'story': '1:0', 'text': doc.text, 'range': FakeRange(doc)}
    bridge.snapshots['s'] = {'used': False, 'document_id': 'doc', 'blocks': [block],
                             'fingerprints': {'1:0': digest(doc.text)}}
    report = bridge.apply_corrections('s', [
        {'block_id': 'b', 'old_text': 'ошбка', 'new_text': replacement, 'reason': 'typo'},
        {'block_id': 'b', 'old_text': 'опчатка', 'new_text': 'опечатка', 'reason': 'typo'}
    ])
    assert report['status'] == status
    assert len(report['changes']) == count
    assert report['changes'][0]['old_text'] == 'опчатка'  # Reverse position order.
    assert report['changes'][0]['page_before']['physical'] == 2
    assert doc.TrackRevisions is False
    assert 'опечатка' in doc.text
    assert bridge.get_change_report(report['batch_id']) == report
    assert list(tmp_path.rglob('*.jsonl'))
    bridge.worker.shutdown()
