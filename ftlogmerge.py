# -*- coding: utf-8 -*-
"""
FastText - unione di piu' file di log (per esempio frontend e backend) in un'unica vista
ordinata per data e ora.

Ogni riga che inizia con data e ora apre una nuova voce, per esempio
    20260903 12:52:51.431 : T_INFO - ...
    2026-09-03 12:52:51,431 INFO ...
Le righe senza data/ora (stack trace, JSON su piu' righe...) restano attaccate alla voce
che le precede. Nel risultato ogni riga comincia con l'etichetta del file ([FE], [BE]...)
e viene colorata in base al file da cui arriva.
"""

import os
import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QSyntaxHighlighter, QTextCharFormat
from PySide6.QtWidgets import (
    QAbstractItemView, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QHeaderView, QLabel,
    QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

# data e ora all'inizio della riga: 20260903 12:52:51.431  oppure  2026-09-03 12:52:51,431 / T12:52:51
TS_RE = re.compile(r"^\[?(\d{4})-?(\d{2})-?(\d{2})[ T](\d{2}):(\d{2}):(\d{2})(?:[.,](\d{1,6}))?")
# riga del log unito: [ETICHETTA] seguita da data e ora
MERGED_RE = re.compile(r"^\[([^\]\n]{1,20})\] +\[?\d{4}-?\d{2}-?\d{2}[ T]\d{2}:\d{2}")
PREFIX_RE = re.compile(r"^\[([^\]\n]{1,20})\]")
ERROR_RE = re.compile(r"\b(?:T_)?(?:ERROR|FATAL|SEVERE|CRITICAL)\b")

COLORS = ("#1e88e5", "#43a047", "#fb8c00", "#8e24aa", "#00897b", "#5c6bc0", "#c0a000", "#d81b60")
FIXED_COLORS = {"FE": 0, "BE": 1}       # indice in COLORS
ERROR_COLOR = "#e53935"
SCAN_LINES = 200            # righe lette per capire se un testo e' un log


def ts_key(line):
    """Chiave ordinabile (stringa di cifre) della data/ora a inizio riga, o None."""
    m = TS_RE.match(line)
    if not m:
        return None
    return "".join(m.group(i) for i in range(1, 7)) + (m.group(7) or "").ljust(6, "0")


def looks_like_log(text):
    """True se fra le prime righe ce n'e' almeno una che inizia con data e ora."""
    for i, line in enumerate(text.split("\n", SCAN_LINES)):
        if i >= SCAN_LINES:
            break
        if TS_RE.match(line):
            return True
    return False


def parse_entries(text):
    """Divide il testo in voci: [(chiave, [righe])]. Le righe prima della prima data hanno chiave ''."""
    entries = []
    cur = None
    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        key = ts_key(line)
        if key is not None:
            cur = (key, [line])
            entries.append(cur)
        elif cur is not None:
            cur[1].append(line)
        elif line.strip():
            cur = ("", [line])
            entries.append(cur)
    # le righe vuote in fondo a una voce non servono
    for _key, lines in entries:
        while len(lines) > 1 and not lines[-1].strip():
            lines.pop()
    return entries


def merge(sources):
    """sources = [(etichetta, testo)]. Ritorna (righe del log unito, numero di voci).
    Ordine: data/ora; a parita' di data/ora vale l'ordine dei file e poi quello delle righe."""
    width = max((len(lab) for lab, _t in sources), default=0) + 3
    tagged = []
    for idx, (label, text) in enumerate(sources):
        tag = f"[{label}]".ljust(width)
        for key, lines in parse_entries(text):
            tagged.append((key, idx, tag, lines))
    tagged.sort(key=lambda e: (e[0], e[1]))     # sort stabile: dentro lo stesso file resta l'ordine originale
    out = []
    for _key, _idx, tag, lines in tagged:
        for line in lines:
            out.append(tag + line)
    return out, len(tagged)


def guess_label(name):
    """FE / BE dal nome del file, altrimenti il nome senza estensione (corto)."""
    base = os.path.splitext(os.path.basename(name))[0]
    low = base.lower()
    if re.search(r"(^|[^a-z])(fe|front|frontend|client|web|ui)([^a-z]|$)", low):
        return "FE"
    if re.search(r"(^|[^a-z])(be|back|backend|server|srv|api)([^a-z]|$)", low):
        return "BE"
    return base[:12] or "LOG"


def is_merged_document(doc):
    """True se il documento sembra un log unito (righe che iniziano con [ETICHETTA] data ora)."""
    first = doc.firstBlock()
    if not first.isValid() or not first.text().startswith("["):
        return False
    b = first
    for _ in range(50):
        if not b.isValid():
            break
        if MERGED_RE.match(b.text()):
            return True
        b = b.next()
    return False


# ---------------------------------------------------------------------------
#  Colori: ogni file un colore (etichetta in grassetto + sfondo leggero), errori in rosso
# ---------------------------------------------------------------------------

class LogHighlighter(QSyntaxHighlighter):
    def __init__(self, doc):
        self.colors = {}
        self.err = QTextCharFormat()
        self.err.setForeground(QColor(ERROR_COLOR))
        super().__init__(doc)

    def _formats(self, label):
        f = self.colors.get(label)
        if f is None:
            # FE e BE hanno sempre lo stesso colore; le altre etichette prendono i successivi
            others = sum(1 for k in self.colors if k not in FIXED_COLORS)
            c = QColor(COLORS[FIXED_COLORS.get(label, len(FIXED_COLORS) + others) % len(COLORS)])
            bg = QColor(c)
            bg.setAlpha(26)
            tag = QTextCharFormat()
            tag.setForeground(c)
            tag.setFontWeight(QFont.Bold)
            tag.setBackground(bg)
            body = QTextCharFormat()
            body.setBackground(bg)
            err = QTextCharFormat(body)
            err.setForeground(QColor(ERROR_COLOR))
            f = self.colors[label] = (tag, body, err)
        return f

    def highlightBlock(self, text):
        m = PREFIX_RE.match(text)
        if not m:
            return
        tag, body, err = self._formats(m.group(1))
        n = m.end()
        self.setFormat(0, n, tag)
        self.setFormat(n, len(text) - n, err if ERROR_RE.search(text, n) else body)


# ---------------------------------------------------------------------------
#  Finestra di scelta dei file
# ---------------------------------------------------------------------------

FILTER_LOG = "Log e testo (*.log *.txt *.out);;Tutti i file (*)"


class LogMergeDialog(QDialog):
    """Elenco dei log da unire: le schede aperte che sembrano log + i file aggiunti dal disco."""

    def __init__(self, win):
        super().__init__(win)
        self.win = win
        self.setWindowTitle("Unisci log per data e ora")
        self.resize(720, 380)
        self.rows = []              # per ogni riga: ("tab", scheda) oppure ("file", percorso)

        info = QLabel("Scegli i log da unire (almeno due). Le righe vengono ordinate per data e ora "
                      "in una nuova scheda; ogni riga inizia con l'etichetta del file, che puoi cambiare.")
        info.setWordWrap(True)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Usa", "Etichetta", "File"])
        self.table.verticalHeader().hide()
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.Interactive)
        hh.setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.setColumnWidth(1, 110)
        self.table.itemChanged.connect(self._update_ok)

        b_add = QPushButton("Aggiungi file...")
        b_add.clicked.connect(self.add_files)
        b_rm = QPushButton("Rimuovi")
        b_rm.clicked.connect(self.remove_selected)
        side = QHBoxLayout()
        side.addWidget(b_add)
        side.addWidget(b_rm)
        side.addStretch(1)

        self.bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.bb.button(QDialogButtonBox.Ok).setText("Unisci")
        self.bb.accepted.connect(self.accept)
        self.bb.rejected.connect(self.reject)

        lay = QVBoxLayout(self)
        lay.addWidget(info)
        lay.addWidget(self.table, 1)
        lay.addLayout(side)
        lay.addWidget(self.bb)

        for t in win.all_tabs():
            if looks_like_log(t.editor.toPlainText()):
                self._add_row(("tab", t), t.title(), t.path or t.title())
        self._update_ok()

    def _add_row(self, src, name, where):
        self.table.blockSignals(True)
        r = self.table.rowCount()
        self.table.insertRow(r)
        use = QTableWidgetItem()
        use.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        use.setCheckState(Qt.Checked)
        self.table.setItem(r, 0, use)
        self.table.setItem(r, 1, QTableWidgetItem(guess_label(name)))
        loc = QTableWidgetItem(where)
        loc.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        loc.setToolTip(where)
        self.table.setItem(r, 2, loc)
        self.rows.append(src)
        self.table.blockSignals(False)

    def add_files(self):
        start = self.win.settings.value("lastdir", "")
        paths, _ = QFileDialog.getOpenFileNames(self, "Aggiungi log", start, FILTER_LOG)
        known = {os.path.normcase(os.path.abspath(s[1].path if s[0] == "tab" else s[1]))
                 for s in self.rows if s[0] == "file" or s[1].path}
        for p in paths:
            if os.path.normcase(os.path.abspath(p)) not in known:
                self._add_row(("file", p), p, p)
        self._update_ok()

    def remove_selected(self):
        for r in sorted({i.row() for i in self.table.selectedIndexes()}, reverse=True):
            self.table.removeRow(r)
            del self.rows[r]
        self._update_ok()

    def _checked(self):
        return [r for r in range(self.table.rowCount()) if self.table.item(r, 0).checkState() == Qt.Checked]

    def _update_ok(self, *_):
        self.bb.button(QDialogButtonBox.Ok).setEnabled(len(self._checked()) >= 2)

    def sources(self):
        """[(etichetta, testo)] dei log scelti, nell'ordine dell'elenco. Solleva OSError se un file non si legge."""
        from ftcore import _decode_text
        out = []
        for r in self._checked():
            kind, obj = self.rows[r]
            label = self.table.item(r, 1).text().strip().replace("]", ")") or f"LOG{r + 1}"
            if kind == "tab":
                text = obj.editor.toPlainText()
            else:
                with open(obj, "rb") as f:
                    text = _decode_text(f.read())
            out.append((label[:20], text))
        return out

    def labels(self):
        return [self.table.item(r, 1).text().strip() for r in self._checked()]
