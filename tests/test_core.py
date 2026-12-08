import pytest
from word_live_mcp.core import digest, validate_edit


def test_russian_context():
    validate_edit('Перевод осущетвляется банком.', 'осущетвляется', 'осуществляется')


@pytest.mark.parametrize('text,old,new', [
    ('банк банк', 'банк', 'банки'),
    ('банк', 'Банк', 'банки'),
    ('банк', '', 'банки'),
    ('банк', 'банк', 'банк'),
    ('а\rб', 'а\r', 'а'),
    ('а', 'а', 'а\x07'),
    ('а', 'а', 'x' * 201),
])
def test_reject_unsafe_edits(text, old, new):
    with pytest.raises(ValueError):
        validate_edit(text, old, new)


def test_unicode_digest():
    assert digest('рубль 😀') == digest('рубль 😀')
    assert digest('рубль') != digest('Рубль')
