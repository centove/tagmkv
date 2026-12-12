"""Language-specific item titles and descriptions, separate from the main editor."""
from collections import defaultdict

from lxml import etree as ET
from PyQt5 import QtCore, QtWidgets as W

# Matroska uses ISO 639-2/B alongside the IETF language tag.
CODES = dict(pair.split('/') for pair in (
    'ar/ara bg/bul ca/cat cs/cze da/dan de/ger el/gre en/eng es/spa et/est fa/per fi/fin '
    'fr/fre he/heb hi/hin hr/hrv hu/hun id/ind it/ita ja/jpn ko/kor lt/lit lv/lav ms/may '
    'nl/dut no/nor pl/pol pt/por ro/rum ru/rus sk/slo sl/slv sr/srp sv/swe th/tha tr/tur '
    'uk/ukr vi/vie zh/chi').split())
LEGACY = {value: key for key, value in CODES.items()}
FIELDS = ('TITLE', 'DESCRIPTION')


def nodes(file, root):
    result = defaultdict(list)
    for tag in root.findall('Tag'):
        if file.tag_level(tag) != 50:
            continue
        for node in tag.findall('Simple'):
            name = file.simple_name(node)
            language = (node.findtext('TagLanguageIETF') or node.findtext('TagLanguageBCP47')
                        or node.findtext('TagLanguage') or 'und').lower()
            if name in FIELDS and language != 'und':
                result[LEGACY.get(language, language) + ' ' + name].append(node)
    return result


def read(file):
    values = {}
    existing = nodes(file, file.source_xml)
    for key, matches in existing.items():
        node = matches[0]
        if (len(matches) == 1 and node not in file.source_fields and node.find('String') is not None
                and node.find('Simple') is None and node.find('Binary') is None):
            values[key] = node.findtext('String')
    return values, existing.keys() - values.keys()


def merge(file, root, clean):
    before, protected = read(file)
    after = file.metadata['tags']['translations']
    existing = nodes(file, root)
    for key in sorted(before.keys() | after.keys()):
        if before.get(key) == after.get(key):
            continue
        lang, name = key.split(' ')
        matches = existing[key]
        if key in protected or name not in FIELDS or len(matches) != int(key in before):
            raise ValueError('Cannot modify a protected or ambiguous translation.')
        if key not in after:
            tag = matches[0].getparent()
            tag.remove(matches[0])
            if tag.find('Simple') is None:
                root.remove(tag)
        elif matches:
            matches[0].find('String').text = clean(after[key])
        else:
            if lang not in CODES or not clean(after[key]).strip():
                raise ValueError('Invalid language or empty translation.')
            tag = next((t for t in root.findall('Tag') if file.tag_level(t) == 50), None)
            if tag is None:
                tag = file.add_target_tag(root, 50, 'EPISODE' if file.is_tvshow() else 'MOVIE')
            node = file.add_simple_tag(tag, name, after[key])
            ET.SubElement(node, 'TagLanguage').text = CODES[lang]
            ET.SubElement(node, 'TagLanguageIETF').text = lang
            ET.SubElement(node, 'TagDefault').text = '0'


class Editor(W.QDialog):
    def __init__(self, parent, file):
        super().__init__(parent)
        self.setWindowTitle('Translations — ' + file.metadata['file_name'])
        self.resize(600, 370)
        self.values = file.metadata['tags'].get('translations', {}).copy()
        self.protected = read(file)[1]
        layout = W.QFormLayout(self)
        self.language = W.QComboBox()
        for code in sorted(CODES.keys() | {key.split()[0] for key in self.values}):
            locale = QtCore.QLocale(code)
            self.language.addItem(f'{locale.languageToString(locale.language())} ({code})', code)
        layout.addRow('Language', self.language)
        self.inputs = {'TITLE': W.QLineEdit(), 'DESCRIPTION': W.QPlainTextEdit()}
        for field, editor in self.inputs.items():
            layout.addRow(field.title(), editor)
        layout.addRow(W.QLabel('Clear a translation to remove it. Primary and ambiguous fields are locked.'))
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Ok | W.QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)
        self.current = None
        self.language.currentIndexChanged.connect(self.switch)
        self.switch()

    def collect(self):
        if self.current:
            for field, editor in self.inputs.items():
                if editor.isEnabled():
                    key = self.current + ' ' + field
                    text = editor.text() if field == 'TITLE' else editor.toPlainText()
                    if text.strip():
                        self.values[key] = text
                    else:
                        self.values.pop(key, None)

    def switch(self):
        self.collect()
        self.current = self.language.currentData()
        for field, editor in self.inputs.items():
            key = self.current + ' ' + field
            editor.setEnabled(key not in self.protected and (self.current in CODES or key in self.values))
            text = self.values.get(key, '')
            if field == 'TITLE':
                editor.setText(text)
            else:
                editor.setPlainText(text)

    def accept(self):
        self.collect()
        super().accept()
