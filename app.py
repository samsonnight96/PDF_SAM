"""PDF Sam: finestra desktop. Collega l'interfaccia (ui/) al motore (engine.py)."""
import ctypes
import json
import logging
import os
import sys
import threading
import time
import traceback
import webbrowser
import winreg
from multiprocessing.connection import Client, Listener
from pathlib import Path
from uuid import UUID

import webview

from engine import DATA, Engine, IMAGES, NeedPassword, OFFICE, PdfError, page_image

HERE = Path(__file__).resolve().parent
SIGNS = DATA / "firme.json"
RECENT = DATA / "recenti.json"
PDF = "PDF (*.pdf)"
PICTURES = "Immagini (%s)" % ";".join("*" + e for e in sorted(IMAGES))
DOCS = "Documenti Office (%s)" % ";".join("*" + e for e in sorted(OFFICE))
OPENABLE = {".pdf", *IMAGES, *OFFICE}
ALL = "Tutti i formati supportati (%s)" % ";".join("*" + e for e in [".pdf", *sorted(IMAGES | OFFICE)])
# canale con cui un secondo avvio passa i suoi file alla finestra gia' aperta (una per utente;
# le copie di prova con PDFSAM_DEBUG_PORT hanno il loro)
PIPE = r"\\.\pipe\PDFSam-%s-%s" % (os.environ.get("USERNAME", ""), os.environ.get("PDFSAM_DEBUG_PORT", ""))

# le sole funzioni del motore che l'interfaccia puo' chiamare
ALLOWED = {
    "open", "state", "words", "links", "outline", "print_data", "render", "search", "undo", "redo", "touch", "add_markup",
    "add_shape", "set_text", "add_image", "set_note", "set_color", "move_annot", "delete_annot",
    "set_widget", "text_at", "replace_text", "redact", "arrange", "rotate", "insert_files",
    "insert_blank", "merge", "images_to_pdf", "extract", "split", "watermark", "page_numbers",
    "ocr_page", "save", "export_notes", "compress", "to_images", "to_docx", "protect", "unlock",
}


def read_json(path):
    try:
        return json.loads(path.read_text("utf8"))
    except (OSError, ValueError):
        return []


def write_json(path, value):
    DATA.mkdir(exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False), "utf8")


def openable(files):
    return [str(Path(f).resolve()) for f in files
            if isinstance(f, str) and os.path.isfile(f) and Path(f).suffix.lower() in OPENABLE]


class Api:
    def __init__(self):
        self._docs = {}  # scheda -> motore con il suo documento
        self._next = 0
        self._last = None  # l'ultima scheda usata: da li' partono le finestre Apri/Salva
        self._lock = threading.Lock()  # MuPDF non e' thread-safe, pywebview usa un thread per chiamata
        self._window = None
        self._waiting = openable(sys.argv[1:])  # file da aprire appena l'interfaccia e' pronta
        self._ready = False

    def new_tab(self):
        with self._lock:
            self._next += 1
            self._docs[self._next] = Engine()
            return self._next

    def close_tab(self, tab):
        with self._lock:
            engine = self._docs.pop(tab, None)
            if engine and engine.doc:
                engine.doc.close()

    def tabs(self):
        """Le schede ancora aperte nel motore (servono dopo un F5)."""
        return [{"id": t, "name": e.name, "path": e.path, "dirty": e.dirty} for t, e in self._docs.items() if e.doc]

    def dirty(self):
        return any(e.doc and e.dirty for e in self._docs.values())

    def call(self, tab, name, args):
        try:
            if name not in ALLOWED:
                raise PdfError(f"Funzione sconosciuta: {name}")
            engine = self._docs.get(tab)
            if not engine:
                raise PdfError("Questo documento è stato chiuso.")
            self._last = tab
            with self._lock:
                value = getattr(engine, name)(*args)
            if name in ("open", "save") and engine.path:
                path = engine.path
                write_json(RECENT, [path] + [p for p in read_json(RECENT) if p != path][:7])
            return {"ok": True, "value": value}
        except NeedPassword as e:
            return {"ok": False, "password": True, "error": str(e)}
        except PdfError as e:
            return {"ok": False, "error": str(e)}
        except Exception as e:
            traceback.print_exc()
            return {"ok": False, "error": f"Errore imprevisto: {e}"}

    def pick(self, kind, name=""):
        """Finestre Apri/Salva di Windows. Restituisce percorso, lista di percorsi o None."""
        types = {"pdf": (PDF,), "scan": ("Scansioni e immagini (%s)" % ";".join("*" + e for e in [".pdf", *sorted(IMAGES)]),), "open": (ALL, PDF), "files": (ALL, PDF, PICTURES, DOCS), "office": (DOCS,),
                 "images": (PICTURES,), "save": (PDF,), "docx": ("Word (*.docx)",), "folder": ()}[kind]
        engine = self._docs.get(self._last)
        path = engine and engine.path
        folder = str(Path(path).parent) if path else ""
        if kind == "folder":
            got = self._window.create_file_dialog(webview.FileDialog.FOLDER, directory=folder)
        elif kind in ("save", "docx"):
            got = self._window.create_file_dialog(webview.FileDialog.SAVE, directory=folder,
                                                  save_filename=name, file_types=types)
        else:
            got = self._window.create_file_dialog(webview.FileDialog.OPEN, directory=folder,
                                                  allow_multiple=kind in ("open", "files", "images"),
                                                  file_types=types)
        if not got:
            return None
        if kind in ("open", "files", "images"):
            return list(got)
        return got if isinstance(got, str) else got[0]

    def start_info(self):
        files, self._waiting, self._ready = self._waiting, [], True
        return {"files": files, "recent": [p for p in read_json(RECENT) if os.path.isfile(p)],
                "signs": read_json(SIGNS)}

    def page_image(self, path, pno):
        """Pagina di una scansione da cui ritagliare la firma."""
        try:
            if not os.path.isfile(path) or Path(path).suffix.lower() not in {".pdf", *IMAGES}:
                raise PdfError("Scegli un PDF o un'immagine.")
            with self._lock:
                return {"ok": True, "value": page_image(path, int(pno))}
        except PdfError as e:
            return {"ok": False, "error": str(e)}

    def save_signs(self, signs):
        write_json(SIGNS, signs)

    def reveal(self, path):
        """Apre un file o una cartella appena creati dal programma."""
        if os.path.exists(path) and (os.path.isdir(path) or
                                     Path(path).suffix.lower() in IMAGES | {".pdf", ".docx"}):
            os.startfile(path)

    def open_link(self, uri):
        if uri.lower().startswith(("http://", "https://", "mailto:")):
            webbrowser.open(uri)

    def title(self, text):
        self._window.set_title(text)

    def receive(self, files):
        """File mandati da un secondo avvio di PDF Sam: si aprono qui, in nuove schede."""
        files = openable(files)
        if not self._ready:
            self._waiting += files
            return
        hwnd = self._window.native.Handle.ToInt64()
        if ctypes.windll.user32.IsIconic(hwnd):
            ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        ctypes.windll.user32.SetForegroundWindow(hwnd)
        if files:
            self._window.evaluate_js(f"window.opened({json.dumps(files)})")


def single_instance():
    """Il primo avvio resta in ascolto e restituisce il canale; gli altri gli passano
    i propri file, portano davanti la sua finestra e restituiscono None."""
    for _ in range(100):  # due doppi clic quasi insieme: uno vince, l'altro riprova da client
        try:
            return Listener(PIPE)  # fallisce se il canale esiste gia'
        except OSError:
            pass
        try:
            with Client(PIPE) as c:
                ctypes.windll.user32.AllowSetForegroundWindow(-1)  # ASFW_ANY: la finestra aperta puo' venire avanti
                c.send_bytes(json.dumps(openable(sys.argv[1:])).encode())
            return None
        except OSError:
            time.sleep(0.05)
    return None


def listen(channel, api):
    while True:
        try:
            with channel.accept() as c:
                files = json.loads(c.recv_bytes(1 << 20))  # solo testo: niente pickle da altri processi
            if isinstance(files, list):
                api.receive(files)
        except Exception:
            traceback.print_exc()


# un'icona personale in dati/ sostituisce quella del programma; dati/ non va mai su GitHub
ICON = next(p for p in (DATA / "icona.ico", HERE / "ui" / "icona.ico") if p.exists())
# il comando che avvia PDF Sam: il programma installato, oppure Python con questo file
PROGRAM = f'"{sys.executable}"' if getattr(sys, "frozen", False) else \
    f'"{Path(sys.executable).with_name("pythonw.exe")}" "{HERE / "app.py"}"'


def taskbar_identity(hwnd):
    """Dice a Windows nome, icona e comando da usare se la finestra viene fissata sulla barra:
    senza, fissa il solo pythonw.exe, che si chiama «Python» e non apre nulla."""
    class PropertyKey(ctypes.Structure):
        _fields_ = [("format", ctypes.c_byte * 16), ("id", ctypes.c_uint32)]

    class PropVariant(ctypes.Structure):
        _fields_ = [("type", ctypes.c_uint64), ("text", ctypes.c_wchar_p), ("pad", ctypes.c_void_p)]

    def guid(text):
        return (ctypes.c_byte * 16).from_buffer_copy(UUID(text).bytes_le)

    store = ctypes.c_void_p()
    ctypes.oledll.shell32.SHGetPropertyStoreForWindow(
        ctypes.c_void_p(hwnd), guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), ctypes.byref(store))
    methods = ctypes.cast(ctypes.cast(store, ctypes.POINTER(ctypes.c_void_p))[0],
                          ctypes.POINTER(ctypes.c_void_p))  # IPropertyStore: 2 Release, 6 SetValue
    set_value = ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, ctypes.POINTER(PropertyKey),
                                   ctypes.POINTER(PropVariant))(methods[6])
    try:
        for number, text in ((2, PROGRAM), (3, f"{ICON},0"), (4, "PDF Sam"), (5, "PDFSam")):
            set_value(store, PropertyKey(guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), number),
                      PropVariant(31, text))  # 31 = VT_LPWSTR
    finally:
        ctypes.WINFUNCTYPE(ctypes.c_uint32, ctypes.c_void_p)(methods[2])(store)


def register(on):
    """Iscrive PDF Sam fra le app per i PDF (solo per questo utente), o lo toglie.
    La scelta del predefinito spetta all'utente: Windows non la lascia fare ai programmi."""
    icon = str(ICON)
    classes, caps = r"Software\Classes\PDFSam.pdf", r"Software\PDFSam\Capabilities"
    values = {
        classes: {"": "Documento PDF"},
        classes + r"\DefaultIcon": {"": icon},
        classes + r"\Application": {"ApplicationName": "PDF Sam", "ApplicationIcon": icon,
                                    "AppUserModelID": "PDFSam"},
        classes + r"\shell\open\command": {"": PROGRAM + ' "%1"'},
        caps: {"ApplicationName": "PDF Sam", "ApplicationIcon": icon,
               "ApplicationDescription": "Legge, annota e modifica i PDF"},
        caps + r"\FileAssociations": {".pdf": "PDFSam.pdf"},
    }
    shared = {r"Software\Classes\.pdf\OpenWithProgids": ("PDFSam.pdf", ""),
              r"Software\RegisteredApplications": ("PDF Sam", caps)}  # chiavi di tutti: solo la nostra voce
    user = winreg.HKEY_CURRENT_USER
    if on:
        for key, pairs in values.items():
            with winreg.CreateKey(user, key) as k:
                for name, value in pairs.items():
                    winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)
        for key, (name, value) in shared.items():
            with winreg.CreateKey(user, key) as k:
                winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)
    else:
        for key, (name, _) in shared.items():
            try:
                with winreg.OpenKey(user, key, 0, winreg.KEY_SET_VALUE) as k:
                    winreg.DeleteValue(k, name)
            except FileNotFoundError:
                pass
        for key in (*sorted(values, key=len, reverse=True), classes + r"\shell\open", classes + r"\shell",
                    classes, r"Software\PDFSam"):
            try:
                winreg.DeleteKey(user, key)
            except OSError:
                pass  # ha ancora sottochiavi: ci si ripassa piu' avanti nell'elenco
    ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)  # associazioni cambiate


def main():
    if "--registra" in sys.argv or "--rimuovi" in sys.argv:
        on = "--registra" in sys.argv
        register(on)
        print("PDF Sam registrato: ora sceglilo per .pdf nella finestra che si apre." if on
              else "PDF Sam tolto dalle app per i PDF.")
        if on and "--zitto" not in sys.argv:
            os.startfile("ms-settings:defaultapps?registeredAppUser=PDF%20Sam")
        return
    channel = single_instance()
    if not channel:
        return
    if sys.stderr is None:  # avviato con pythonw: gli errori finiscono in un file
        DATA.mkdir(exist_ok=True)
        sys.stdout = sys.stderr = open(DATA / "errori.log", "a", encoding="utf8", buffering=1)
    logging.getLogger("pdf2docx").setLevel(logging.WARNING)
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PDFSam")  # icona propria nella barra
    api = Api()
    threading.Thread(target=listen, args=(channel, api), daemon=True).start()
    debug_port = os.environ.get("PDFSAM_DEBUG_PORT")
    if debug_port:
        webview.settings["REMOTE_DEBUGGING_PORT"] = int(debug_port)
    window = webview.create_window("PDF Sam", str(HERE / "ui" / "index.html"), js_api=api,
                                   width=1400, height=900, min_size=(960, 600), maximized=not debug_port)
    api._window = window

    def closing():
        if api.dirty():
            yes = ctypes.windll.user32.MessageBoxW(
                None, "Ci sono modifiche non salvate.\nVuoi chiudere senza salvare?", "PDF Sam",
                0x4 | 0x30 | 0x100 | 0x2000)  # Sì/No, avviso, predefinito No, modale
            return yes == 6
        return True

    def drop(event):
        files = [f.get("pywebviewFullPath") for f in event["dataTransfer"]["files"]]
        files = [f for f in files if f]
        if files:
            window.evaluate_js(f"window.dropped({json.dumps(files)})")

    def ready():
        from webview.dom import DOMEventHandler
        window.dom.document.events.drop += DOMEventHandler(drop, prevent_default=True)

    window.events.shown += lambda: taskbar_identity(window.native.Handle.ToInt64())
    window.events.closing += closing
    window.events.loaded += ready
    webview.start(gui="edgechromium", icon=str(ICON))


if __name__ == "__main__":
    main()
