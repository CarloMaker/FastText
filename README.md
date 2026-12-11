# FastText

Un Blocco note per Windows con **tabelle**, **immagini** e **schede**, in stile Notepad++.
Un solo font, nessuna formattazione: solo testo, intestazioni, tabelle e immagini.

## Download
L'ultima versione pronta da usare (senza installare Python) è nelle
[Releases](https://github.com/CarloMaker/FastText/releases): scarica lo zip, estrailo e avvia `FastText.exe`.

## Funzioni
- Schede multiple, pannello laterale con l'elenco dei file aperti e la struttura del documento
- Alla riapertura tornano tutte le schede, anche quelle mai salvate o con modifiche non salvate (come Notepad++)
- Intestazioni (Ctrl+1/2/3) e linee di separazione
- Tabelle (Ctrl+T) e immagini incollate (Ctrl+V) o trascinate
- Ricerca avanzata: normale, estesa, espressioni regolari; trova tutti, nei tab aperti e nei file di una cartella
- Unione di log (Ctrl+Shift+M): piu' log, per esempio frontend e backend, in un'unica vista ordinata per data e ora, con un colore per file
- Maiuscole/minuscole e operazioni sulle righe (ordina, duplica, sposta, rimuovi duplicati...)
- Apre i file Word (.docx) in vista semplificata; esporta in Word e PDF

## Formato `.ftx`
Un file ZIP con `content.md` (Markdown: `#` titoli, `|` tabelle, `![](images/...)` immagini, `---` linee)
e la cartella `images/`.

## Avvio dal codice sorgente
1. `installa.bat` (una volta: installa PySide6, python-docx, pillow)
2. `FastText.bat`
3. facoltativo: `crea_exe.bat` (crea `dist\FastText\FastText.exe`) e `associa_ftx.bat`

Dettagli e scorciatoie in [LEGGIMI.txt](LEGGIMI.txt).

## File
| File | Contenuto |
| --- | --- |
| `fasttext.py` | finestra, schede, editor |
| `ftcore.py` | modello del documento, `.ftx`, Word, conversioni |
| `ftsearch.py` | ricerca e sostituzione |
| `fttextops.py` | maiuscole/minuscole e operazioni sulle righe |
| `ftpanels.py` | pannello laterale (file aperti, struttura) |
| `ftsession.py` | sessione: backup automatico delle modifiche non salvate e ripristino delle schede |
| `ftlogmerge.py` | unione di piu' log ordinati per data e ora |

## Pubblicare una nuova versione
```
git tag v1.3
git push origin v1.3
```
GitHub Actions crea l'exe su Windows e lo allega a una nuova Release (vedi `.github/workflows/release.yml`).
