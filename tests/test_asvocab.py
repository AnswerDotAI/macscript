import gzip, sys
import pytest
from macscript import asvocab, skill
from macscript.asvocab import sd, sdfind, sdefs, sdef_path


def test_cross_platform_imports():
    for mod in ('aem', 'appscript', 'Quartz', 'Foundation'): assert mod not in sys.modules
    assert {'word', 'excel', 'powerpoint', 'finder', 'system_events', 'standard_additions'} <= set(sdefs())
    assert skill.sd is sd


def test_word_xinclude_types_and_filtering():
    for verb in ('make', 'close', 'save', 'quit', 'count', 'delete'):
        assert f'command {verb}' in sd('word', verb)
    doc_fonts = sd('word', 'application', 'font names')
    assert 'font names: list of text' in doc_fonts and ': None' not in doc_fonts
    margins = sd('word', 'document', 'margin')
    assert 'class document' in margins and len(margins.splitlines()) < 15
    assert 'Standard Suite' in sd('word')
    assert 'commands:' in sd('word', 'Standard Suite')
    assert sd('Microsoft Word', 'save_as') == sd('word', 'save as')
    assert sd('xl') == sd('excel') and sd('ppt') == sd('powerpoint')
    assert asvocab.app_name('xl') == 'Microsoft Excel' and asvocab.app_name('osax') == 'StandardAdditions' and asvocab.app_name('OmniFocus') == 'OmniFocus'
    with pytest.raises(KeyError): sd('word', 'not a Word term')


def test_extensions_records_and_responds_to():
    win = sd('safari', 'window')
    assert 'current tab:' in win and 'element: tab' in win
    assert any(k == 'property' and n == 'window.current tab' for k, n, _ in sdfind('safari', 'current tab'))
    assert 'element: note' in sd('notes', 'application')
    assert 'element: process' in sd('se', 'application')
    assert 'record-type' in sd('osax', 'alert reply')
    assert 'responds to:' in sd('safari', 'document') and 'do JavaScript' in sd('safari', 'document')


def test_raw_xml_and_custom_sdef(tmp_path):
    xml = ('<dictionary><suite name="Demo"><command name="greet_user" description="Say hello">'
        '<parameter name="name" type="text" optional="yes"/></command></suite></dictionary>')
    assert 'name: text (optional)' in sd(xml, 'greet_user')
    assert 'name: text (optional)' in sd(gzip.compress(xml.encode()), 'greet_user')
    assert sdfind(xml, 'hello', kind='command') == [('command', 'greet_user', 'Say hello')]
    assert sdfind(xml, 'hello', kind='class') == []
    path = tmp_path/'example.sdef'
    path.write_text(xml)
    assert 'name: text (optional)' in sd(path, 'greet user')


@pytest.mark.skipif(sys.platform != 'darwin', reason='macOS only')
def test_word_module_delegation():
    from macscript.word import SDEF, sd as wsd, sdfind as wsdfind
    assert SDEF == sdef_path('word')
    assert wsd('save_as') == sd('word', 'save as')
    assert any(k == 'property' and n.startswith('document.') for k, n, _ in wsdfind('name'))
