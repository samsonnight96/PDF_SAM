# PDF Sam

Legge, evidenzia, annota e modifica i PDF. Gira tutto sul tuo PC: i documenti non vengono inviati da nessuna parte.

## Installazione (Windows 10 e 11)

1. Clicca qui: **[Scarica PDF Sam](../../releases/latest/download/PDF.Sam.Setup.exe)**
2. Apri il file scaricato con un doppio clic.
3. Se appare la finestra blu «Windows ha protetto il PC», clicca **Ulteriori informazioni** e poi **Esegui comunque**.
   Succede perché il programma non ha una firma a pagamento.
4. Clicca **Installa** e poi **Fine**. Trovi l'icona PDF Sam sul desktop.

## Usarlo per tutti i PDF

Dopo **Fine** si aprono le Impostazioni di Windows sulla pagina di PDF Sam:

1. Clicca sul programma indicato sotto **.pdf**.
2. Scegli **PDF Sam** e conferma.

Da ora ogni PDF si apre con PDF Sam.

## Scrivere una nota

1. Trascina il mouse sopra una frase.
2. Clicca **Nota** e scrivi.
3. Clicca **Esporta con note** per creare una copia con le note scritte a lato della pagina.

Word, Excel e PowerPoint (.docx, .xlsx, .pptx) PDF Sam li trasforma in PDF da solo. Solo per i formati vecchi (.doc, .xls, .ppt) e per quelli di LibreOffice serve [LibreOffice](https://it.libreoffice.org/), gratuito.

## Per chi sviluppa

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py           # avvia
.\.venv\Scripts\python.exe test_engine.py   # prove del motore
.\crea_installer.ps1                        # crea il Setup: servono pyinstaller e Inno Setup 6
```

Licenza AGPL-3.0, come PyMuPDF su cui si basa. I dati OCR in `tessdata` sono del progetto Tesseract (Apache 2.0).
