# -*- coding: utf-8 -*-
"""
FastText - sessione: alla riapertura tornano tutte le schede, anche quelle mai salvate
e quelle con modifiche non salvate (come Notepad++, "session snapshot e backup periodico").

Cartella dati:  %APPDATA%\\FastText\\
    session.json        elenco delle schede: ordine, file, posizione del cursore, scheda attiva
    backup\\<id>.ftx     copia di ogni scheda con modifiche non salvate (o mai salvata)

Ogni BACKUP_MS millisecondi i backup delle schede cambiate vengono riscritti: anche se il
programma si chiude male (crash, spegnimento, Gestione attivita') si perdono al massimo
pochi secondi di lavoro. Quando una scheda viene salvata o chiusa il suo backup si cancella.
"""

import json
import os
import re

from PySide6.QtCore import QTimer
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QApplication, QMessageBox

from ftcore import APP_NAME, ImageStore, load_ftx, save_ftx

BACKUP_MS = 5000
SESSION_VERSION = 1


def data_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, APP_NAME)


def file_mtime(path):
    try:
        return os.path.getmtime(path) if path else None
    except OSError:
        return None


class SessionManager:
    """Backup periodico delle schede modificate e file di sessione."""

    def __init__(self, win, enabled=True):
        self.win = win
        self.enabled = enabled            # False in una finestra aperta con --new-window
        self.dir = data_dir()
        self.backup_dir = os.path.join(self.dir, "backup")
        self.session_file = os.path.join(self.dir, "session.json")
        self._last_session = None
        self._error_shown = False
        self.timer = QTimer(win)
        self.timer.setInterval(BACKUP_MS)
        self.timer.timeout.connect(self.flush)

    # ---- impostazione -------------------------------------------------
    @property
    def snapshot(self):
        """Ricordare le modifiche non salvate (senza chiedere alla chiusura)?"""
        s = self.win.settings
        return (self.enabled and s.value("snapshot", True, type=bool)
                and s.value("restore_session", True, type=bool))

    def start(self):
        if not self.enabled:
            return
        self.timer.start()
        app = QApplication.instance()
        if app is not None:                 # disconnessione / spegnimento di Windows
            app.commitDataRequest.connect(lambda _m: self.flush(force=True))

    # ---- backup delle schede --------------------------------------------
    @staticmethod
    def needs_backup(t):
        """Modifiche non salvate, oppure una scheda "Nuovo" con del testo."""
        return t.modified() or (not t.path and not t.editor.document().isEmpty())

    def backup_path(self, t):
        return os.path.join(self.backup_dir, t.backup_id + ".ftx")

    def write_backup(self, t):
        try:
            os.makedirs(self.backup_dir, exist_ok=True)
            save_ftx(self.backup_path(t), t.editor.get_model(), t.store)
            t.backup_dirty = False
            return True
        except Exception as ex:
            if not self._error_shown:
                self._error_shown = True
                self.win.statusBar().showMessage(f"Backup automatico non riuscito: {ex}", 8000)
            return False

    def discard(self, t):
        """La scheda e' stata salvata o chiusa: il suo backup non serve piu'."""
        try:
            os.remove(self.backup_path(t))
        except OSError:
            pass

    def flush(self, force=False):
        """Riscrive i backup delle schede cambiate e il file di sessione."""
        if not self.enabled:
            return
        snap = self.snapshot
        if snap:
            for t in self.win.all_tabs():
                if self.needs_backup(t) and (force or t.backup_dirty or not os.path.isfile(self.backup_path(t))):
                    self.write_backup(t)
        self.write_session(include_backups=snap)

    # ---- file di sessione -----------------------------------------------
    def write_session(self, include_backups=True):
        entries, current = [], -1
        cur_tab = self.win.tabs.currentWidget()
        for t in self.win.all_tabs():
            keep_backup = include_backups and self.needs_backup(t)
            if not t.path and not keep_backup:
                continue                    # scheda "Nuovo" vuota o da scartare
            ed = t.editor
            e = {"path": t.path, "kind": t.kind, "title": t.untitled_name,
                 "cursor": ed.textCursor().position(), "scroll": ed.verticalScrollBar().value()}
            if keep_backup:
                e["backup"] = t.backup_id + ".ftx"
                e["disk_mtime"] = t.disk_mtime
            if t is cur_tab:
                current = len(entries)
            entries.append(e)
        data = json.dumps({"version": SESSION_VERSION, "current": current, "tabs": entries},
                          ensure_ascii=False, indent=1)
        if data == self._last_session:
            return
        try:
            os.makedirs(self.dir, exist_ok=True)
            tmp = self.session_file + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(data)
            os.replace(tmp, self.session_file)
            self._last_session = data
        except OSError:
            pass
        # mantiene aggiornata anche la vecchia sessione (solo percorsi)
        self.win.settings.setValue("session", [t.path for t in self.win.all_tabs() if t.path])
        self.win.settings.setValue("session_current", cur_tab.path if cur_tab is not None and cur_tab.path else "")

    def on_close(self):
        """Chiusura del programma: ultimo backup, sessione, pulizia dei backup inutili."""
        if not self.enabled:
            return
        self.timer.stop()
        self.flush()
        self.cleanup()

    def cleanup(self):
        """Cancella i backup che nessuna scheda usa piu'."""
        if not self.enabled or not os.path.isdir(self.backup_dir):
            return
        used = {t.backup_id + ".ftx" for t in self.win.all_tabs() if self.needs_backup(t)} if self.snapshot else set()
        for name in os.listdir(self.backup_dir):
            if name not in used:
                try:
                    os.remove(os.path.join(self.backup_dir, name))
                except OSError:
                    pass

    # ---- ripristino ---------------------------------------------------------
    def restore(self):
        """Riapre le schede della sessione. False se non c'e' una sessione nel nuovo formato."""
        if not self.enabled:
            return True                     # finestra in piu': parte vuota
        try:
            with open(self.session_file, encoding="utf-8") as f:
                data = json.load(f)
            entries = list(data.get("tabs", []))
        except (OSError, ValueError, AttributeError):
            return False
        win = self.win
        opened, changed, max_untitled = [], [], 0
        for e in entries:
            path, backup = e.get("path"), e.get("backup")
            t = None
            if backup and os.path.isfile(os.path.join(self.backup_dir, backup)):
                t = self._restore_backup(e)
                if t is not None and path and os.path.isfile(path):
                    old, now = e.get("disk_mtime"), file_mtime(path)
                    if old is not None and now is not None and abs(now - old) > 1:
                        changed.append(t)
            if t is None and path and os.path.isfile(path):
                t = win.open_path(path, select=False)
            if t is None:
                continue
            m = re.match(r"Nuovo (\d+)$", t.untitled_name or "")
            if m:
                max_untitled = max(max_untitled, int(m.group(1)))
            opened.append((t, e))
        if opened:                          # i prossimi "Nuovo N" non ripetono i numeri ripristinati
            cls = type(opened[0][0])
            cls._untitled = max(cls._untitled, max_untitled)

        cur = data.get("current", -1)
        if 0 <= cur < len(entries):
            for t, e in opened:
                if e is entries[cur]:
                    win.tabs.setCurrentWidget(t)
                    break
        for t, e in opened:
            self._restore_cursor(t, e)
        QTimer.singleShot(0, lambda: self._restore_scroll(opened))
        if changed:
            QTimer.singleShot(300, lambda: self._warn_changed(changed))
        self.cleanup()
        return True

    def _restore_backup(self, e):
        store = ImageStore()
        try:
            model = load_ftx(os.path.join(self.backup_dir, e["backup"]), store)
        except Exception:
            return None
        win = self.win
        t = win.new_tab()
        t.store.data = store.data
        t.editor.set_model(model)
        t.path, t.kind = e.get("path"), e.get("kind")
        if not t.path and e.get("title"):
            t.untitled_name = e["title"]
        t.backup_id = os.path.splitext(e["backup"])[0]
        t.disk_mtime = e.get("disk_mtime")
        t.editor.document().setModified(True)
        t.backup_dirty = False
        win.update_tab(t)
        return t

    @staticmethod
    def _restore_cursor(t, e):
        try:
            ed = t.editor
            c = QTextCursor(ed.document())
            c.setPosition(max(0, min(int(e.get("cursor", 0)), ed.document().characterCount() - 1)))
            ed.setTextCursor(c)
        except (RuntimeError, ValueError, TypeError):
            pass                            # dati strani: pazienza

    @staticmethod
    def _restore_scroll(opened):
        """Dopo che la finestra e' comparsa (prima lo scroll non ha ancora la sua lunghezza)."""
        for t, e in opened:
            try:
                t.editor.verticalScrollBar().setValue(int(e.get("scroll", 0)))
            except (RuntimeError, ValueError, TypeError):
                pass                        # scheda gia' chiusa

    def _warn_changed(self, tabs):
        names = "\n".join("  " + t.path for t in tabs if t.path)
        QMessageBox.information(
            self.win, APP_NAME,
            "Questi file sono stati modificati sul disco dopo la chiusura di FastText:\n\n"
            f"{names}\n\nHo riaperto la tua versione con le modifiche non salvate (pallino ●).\n"
            "Se vuoi invece la versione del disco usa File > Ricarica dal disco.")
