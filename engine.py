"""Motore PDF: tutte le operazioni sul documento, senza interfaccia.

Il documento aperto vive in memoria; note ed evidenziazioni sono annotazioni PDF
standard, quindi il PDF stesso e' l'unico posto in cui sono salvati i dati.
Le coordinate sono in punti PDF, origine in alto a sinistra.
"""
import base64
import functools
import html
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import winreg
from pathlib import Path

import pymupdf as fitz

HERE = Path(__file__).resolve().parent
TESSDATA = str(HERE / "tessdata")
# firme, recenti, profilo LibreOffice: accanto al codice, o nei dati utente se installato con il Setup
DATA = (Path(os.environ["LOCALAPPDATA"]) / "PDF Sam dati") if getattr(sys, "frozen", False) else HERE / "dati"
UNDO_BYTES = 600_000_000
MARKS = {"Highlight", "Underline", "StrikeOut", "Squiggly"}
IMAGES = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".webp"}
OOXML = {".docx", ".docm", ".dotx", ".xlsx", ".xlsm", ".xltx", ".pptx", ".pptm", ".ppsx", ".potx"}  # li converte office.py
OFFICE = OOXML | {".doc", ".odt", ".rtf", ".xls", ".ods", ".ppt", ".odp"}  # i vecchi formati solo se c'è LibreOffice

fitz.TOOLS.mupdf_display_errors(False)
fitz.TOOLS.mupdf_display_warnings(False)


class PdfError(Exception):
    """Errore con un messaggio pensato per l'utente."""


class NeedPassword(Exception):
    pass


def rgb(color):
    color = color.lstrip("#")
    return tuple(int(color[i:i + 2], 16) / 255 for i in (0, 2, 4))


def hexa(color):
    if not color:
        return None
    if len(color) == 1:
        color = color * 3
    if len(color) == 4:
        c, m, y, k = color
        color = [(1 - v) * (1 - k) for v in (c, m, y)]
    return "#%02x%02x%02x" % tuple(round(max(0, min(1, v)) * 255) for v in color)


def parse_ranges(spec, count):
    """'1-3, 5, 8-' -> [[0,1,2],[4],[7,...]]"""
    out = []
    for part in filter(None, (p.strip() for p in re.split(r"[,;]", spec))):
        m = re.fullmatch(r"(\d+)(?:\s*(-)\s*(\d*))?", part)
        if not m:
            raise PdfError(f"Intervallo non valido: «{part}». Esempio: 1-3, 5, 8-")
        a = int(m[1])
        b = int(m[3]) if m[3] else (count if m[2] else a)
        if not 1 <= a <= b <= count:
            raise PdfError(f"Intervallo fuori dal documento: «{part}» (pagine 1-{count}).")
        out.append(list(range(a - 1, b)))
    if not out:
        raise PdfError("Indica almeno un intervallo di pagine.")
    return out


def reading_order(words):
    """Un testo corretto finisce in coda al contenuto della pagina: lo rimette fra le righe
    vicine, altrimenti selezionando da li' si prenderebbe mezza pagina. Le colonne non cambiano."""
    lines = []
    for w in words:
        if lines and lines[-1][0][5:7] == w[5:7]:
            lines[-1].append(w)
        else:
            lines.append([w])

    def box(ln):
        return (min(w[0] for w in ln), min(w[1] for w in ln), max(w[2] for w in ln), max(w[3] for w in ln))

    def row(a, b):
        return min(a[3], b[3]) - max(a[1], b[1]) > .5 * min(a[3] - a[1], b[3] - b[1])

    def before(a, b):
        return a[0] < b[0] if row(a, b) else a[1] < b[1]

    def near(a, b):
        h = b[3] - b[1]
        if row(a, b):
            return max(a[0] - b[2], b[0] - a[2]) < 2 * h
        return min(a[2], b[2]) > max(a[0], b[0]) and max(a[1] - b[3], b[1] - a[3]) < 1.5 * h

    out = []  # (riquadro, parole)
    for ln in lines:
        b = box(ln)
        spot = len(out)
        if out and before(b, out[-1][0]):  # salto all'indietro: nuova colonna o testo corretto?
            for j in range(len(out)):
                after = out[j][0]
                if before(b, after) and near(after, b) and (
                        j == 0 or (before(out[j - 1][0], b) and near(out[j - 1][0], b))):
                    spot = j
                    break
        out.insert(spot, (b, ln))
    return [w for _, ln in out for w in ln]


def derotate(page):
    """Toglie /Rotate senza cambiare l'aspetto: gira contenuto, riquadri, annotazioni e campi.
    Page.remove_rotation() di PyMuPDF perde il ritaglio (CropBox) e sposta i campi dei moduli."""
    doc, angle = page.parent, page.rotation
    if not angle:
        return
    page.set_rotation(0)
    nums = lambda xref, key: [float(v) for v in re.findall(r"-?\d*\.?\d+", doc.xref_get_key(xref, key)[1])]
    text = lambda values: "[" + " ".join(f"{v:.5f}" for v in values) + "]"
    turn = fitz.Matrix(*{90: (0, -1, 1, 0), 180: (-1, 0, 0, -1), 270: (0, 1, -1, 0)}[angle], 0, 0)
    crop, media = page.rect * ~page.transformation_matrix, page.mediabox
    origin = (media * turn).tl
    m = turn * fitz.Matrix(1, 0, 0, 1, -origin.x, -origin.y)
    for key in ("BleedBox", "TrimBox", "ArtBox"):
        if doc.xref_get_key(page.xref, key)[0] == "array":
            doc.xref_set_key(page.xref, key, text(fitz.Rect(nums(page.xref, key)) * m))
    annots = page.annot_xrefs()
    page.wrap_contents()
    fitz.TOOLS._insert_contents(page, ("q %.5f %.5f %.5f %.5f %.5f %.5f cm\n" % tuple(m)).encode(), False)
    fitz.TOOLS._insert_contents(page, b"\nQ\n", True)
    doc.xref_set_key(page.xref, "MediaBox", text(media * m))
    doc.xref_set_key(page.xref, "CropBox", text(crop * m))

    def spin(owner, key):
        """Gira una copia dell'aspetto: lo stesso puo' essere usato da altri campi."""
        kind, value = doc.xref_get_key(owner, key)
        if kind == "xref":
            old = int(value.split()[0])
            if not doc.xref_is_stream(old):
                for state in doc.xref_get_keys(old):
                    spin(old, state)
                return
            new = doc.get_new_xref()
            doc.update_object(new, "<<>>")
            doc.xref_copy(old, new)
            doc.xref_set_key(new, "Matrix", text(fitz.Matrix(*(nums(old, "Matrix") or (1, 0, 0, 1, 0, 0))) * turn))
            doc.xref_set_key(owner, key, f"{new} 0 R")
        elif kind == "dict":
            for state in re.findall(r"/([^\s/<>\[\]()]+)\s+\d+\s+0\s+R", value):
                spin(owner, f"{key}/{state}")

    for xref, *_ in annots:
        if not xref:
            continue
        doc.xref_set_key(xref, "Rect", text(fitz.Rect(nums(xref, "Rect")).normalize() * m))
        for key in ("QuadPoints", "InkList", "L", "Vertices", "CL"):
            kind, value = doc.xref_get_key(xref, key)
            if kind == "array":
                pts = iter(re.findall(r"-?\d*\.?\d+", value) if "[" not in value[1:] else ())
                if key == "InkList":
                    value = "[" + "".join(
                        text(c for x, y in zip(v[::2], v[1::2]) for c in fitz.Point(x, y) * m)
                        for v in ([float(n) for n in re.findall(r"-?\d*\.?\d+", s)]
                                  for s in re.findall(r"\[([^\[\]]+)\]", value))) + "]"
                else:
                    value = text(c for x, y in zip(pts, pts) for c in fitz.Point(float(x), float(y)) * m)
                doc.xref_set_key(xref, key, value)
        if not int((nums(xref, "F") or [0])[0]) & 16:  # NoRotate: l'icona resta dritta
            spin(xref, "AP/N")
        subtype = doc.xref_get_key(xref, "Subtype")[1]
        key = {"/Widget": "MK/R", "/FreeText": "Rotate"}.get(subtype)
        if key:
            doc.xref_set_key(xref, key, str(int((nums(xref, key) or [0])[0] - angle) % 360))
    doc.reload_page(page)


def atomic_write(path, data):
    """Scrive accanto e poi sostituisce: un errore a meta' non rovina l'originale."""
    path = Path(path)
    fd, tmp = tempfile.mkstemp(dir=path.parent, suffix=".tmp")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(tmp, path)
    except PermissionError:
        raise PdfError(f"Non posso scrivere «{path.name}»: è aperto in un altro programma?")
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def page_image(path, pno):
    """Una pagina di un PDF o un'immagine, come PNG, per ritagliarne la firma.
    Restituisce {"url", "count", "page"}; pno negativo conta dalla fine."""
    try:
        doc = fitz.open(path)
    except Exception:
        raise PdfError("Non riesco ad aprire questo file.")
    with doc:
        if doc.needs_pass:
            raise PdfError("Il file è protetto da password: aprilo e salvane una copia senza password.")
        pno = max(0, min(doc.page_count - 1, pno % doc.page_count))
        page = doc[pno]
        scale = min(3, 2400 / max(page.rect.width, page.rect.height))  # nitida ma non enorme
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale))
        return {"url": "data:image/png;base64," + base64.b64encode(pix.tobytes("png")).decode(),
                "count": doc.page_count, "page": pno}


def free_path(path):
    path, n = Path(path), 2
    base = path
    while path.exists():
        path = base.with_name(f"{base.stem} ({n}){base.suffix}")
        n += 1
    return path


@functools.lru_cache(1)
def windows_fonts():
    """Nome normalizzato -> file, dai font installati in Windows."""
    fonts = {}
    folder = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                        r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
        for i in range(winreg.QueryInfoKey(key)[1]):
            name, file, _ = winreg.EnumValue(key, i)
            if str(file).lower().endswith((".ttf", ".otf")):
                fonts[font_key(name.split(" (")[0])] = str(folder / file)
    return fonts


def font_key(name):
    name = name.split("+")[-1].lower()
    name = re.sub(r"(psmt|mt|ps(?=-|$))", "", name)
    return re.sub(r"regular|[^a-z0-9]", "", name)


def edit(fn):
    """Ogni modifica passa di qui: permessi, annulla e ripristino se fallisce."""
    @functools.wraps(fn)
    def wrapper(self, *args, **kwargs):
        self.need_rights()
        # ponytail: copia intera del PDF per ogni passo; journal di MuPDF se i file sono enormi
        before = self.doc.tobytes()
        self.new_xref = None
        try:
            changed = fn(self, *args, **kwargs)
        except Exception:
            self.doc = fitz.open("pdf", before)
            raise
        self._push(self._undo, before)
        self._redo.clear()
        self.dirty = True
        return self.state(changed)
    return wrapper


def stamp_image(doc, annot):
    """L'immagine disegnata da un timbro fatto solo di un'immagine (firme e immagini di
    PDF Sam), altrimenti None: i timbri di altri programmi restano come sono."""
    ap = doc.xref_get_key(annot.xref, "AP/N")
    if ap[0] != "xref":
        return None
    xobjects = doc.xref_get_key(int(ap[1].split()[0]), "Resources/XObject")
    refs = re.findall(r"(\d+) 0 R", xobjects[1]) if xobjects[0] == "dict" else []
    if len(refs) == 1 and doc.xref_get_key(int(refs[0]), "Subtype")[1] == "/Image":
        return int(refs[0])
    return None


class Engine:
    def __init__(self):
        self._reset()

    def _reset(self):
        self.doc = self.path = self.password = None
        self.name = ""
        self.crypt = None
        self.readonly = self.dirty = False
        self.new_xref = None
        self._undo, self._redo = [], []

    # ---------------------------------------------------------------- apertura
    def open(self, path, password=None):
        path = Path(path)
        try:
            data = path.read_bytes()
            if path.suffix.lower() in IMAGES | OFFICE:
                return self._adopt(self._merge([path]), path.stem + ".pdf")
            doc = fitz.open("pdf", data)
        except OSError:
            raise PdfError(f"Non riesco a leggere «{path.name}».")
        except PdfError:
            raise
        except Exception:
            raise PdfError(f"«{path.name}» non è un PDF valido o è danneggiato.")
        need = doc.needs_pass
        level = 0
        if password:
            level = doc.authenticate(password)
            if not level:
                raise NeedPassword("Password errata.")
        elif need:
            raise NeedPassword("Questo PDF è protetto da password.")
        if not doc.page_count:
            raise PdfError("Il PDF non contiene pagine.")
        perms = doc.permissions
        crypt = None
        if doc.metadata.get("encryption"):
            crypt = {"user_pw": password if need else "", "owner_pw": password or "",
                     "permissions": perms}
        readonly = not (level & 4) and not (perms & fitz.PDF_PERM_MODIFY)
        self._reset()
        self.doc, self.path, self.name = doc, str(path), path.name
        self.password, self.crypt, self.readonly = password, crypt, readonly
        self._normalize()
        return self.state()

    def _adopt(self, doc, name):
        """Un documento appena creato (unione, immagini): aperto ma non salvato."""
        self._reset()
        self.doc, self.name, self.dirty = doc, name, True
        self._normalize()
        return self.state()

    def _normalize(self):
        """Toglie /Rotate mantenendo l'aspetto: poi schermo e PDF hanno le stesse coordinate."""
        if self.readonly:
            return
        for page in self.doc:
            derotate(page)

    def need_doc(self):
        if self.doc is None:
            raise PdfError("Apri prima un PDF.")

    def need_rights(self):
        self.need_doc()
        if self.readonly:
            raise PdfError("L'autore ha bloccato le modifiche a questo PDF: "
                           "riaprilo con la password del proprietario.")

    # ------------------------------------------------------------------- stato
    def state(self, pages=None):
        """pages=None: tutto il documento; altrimenti solo le pagine cambiate."""
        self.need_doc()
        full = pages is None
        return {
            "name": self.name, "path": self.path, "dirty": self.dirty, "full": full,
            "readonly": self.readonly, "locked": bool(self.crypt), "count": self.doc.page_count,
            "signed": bool(max(self.doc.get_sigflags(), 0) & 2),
            "undo": bool(self._undo), "redo": bool(self._redo), "sel": self.new_xref,
            "pages": {i: self.pageinfo(i) for i in (range(self.doc.page_count) if full else pages)},
        }

    def pageinfo(self, pno):
        page = self.doc[pno]
        annots, words = [], None
        for a in page.annots():
            kind = a.type[1]
            if kind in ("Popup", "Link", "Widget") or a.flags & fitz.PDF_ANNOT_IS_HIDDEN:
                continue
            if self.doc.xref_get_key(a.xref, "StateModel")[0] != "null":
                continue  # "Accettato/Rifiutato" di Acrobat: non e' una nota
            colors = a.colors
            info = {"xref": a.xref, "type": kind, "rect": list(a.rect),
                    "color": hexa(colors.get("stroke")) or hexa(colors.get("fill")) or "#ffd400",
                    "note": "" if kind == "FreeText" else a.info.get("content", ""),
                    "area": kind == "Square" and bool(colors.get("fill")),
                    "quote": "", "width": a.border.get("width", 1) if a.border else 1}
            if kind in MARKS and a.vertices:
                v = a.vertices
                info["quads"] = [list(fitz.Quad(v[i:i + 4]).rect) for i in range(0, len(v) - 3, 4)]
                if words is None:
                    words = page.get_text("words")
                info["quote"] = " ".join(
                    w[4] for w in words
                    if any(q[0] <= (w[0] + w[2]) / 2 <= q[2] and q[1] <= (w[1] + w[3]) / 2 <= q[3]
                           for q in info["quads"]))
            elif kind == "FreeText":
                info["text"] = a.info.get("content", "")
                da = self.doc.xref_get_key(a.xref, "DA")[1]
                size = re.search(r"([\d.]+)\s+Tf", da)
                col = re.search(r"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg", da)
                info["size"] = float(size[1]) if size else 12
                info["color"] = hexa([float(c) for c in col.groups()]) if col else "#000000"
                info["font"] = ("Tiro" if "/Ti" in da else "Cour" if "/Co" in da else "Helv")
            annots.append(info)
        widgets = []
        for w in page.widgets():
            widgets.append({
                "xref": w.xref, "type": w.field_type_string, "rect": list(w.rect),
                "name": w.field_label or w.field_name or "", "value": w.field_value,
                "options": [o if isinstance(o, str) else o[-1] for o in (w.choice_values or [])],
                "multiline": bool(w.field_type == fitz.PDF_WIDGET_TYPE_TEXT and w.field_flags & 4096),
                "readonly": bool(w.field_flags & 1)})
        return {"w": page.rect.width, "h": page.rect.height, "annots": annots, "widgets": widgets}

    def words(self, pno):
        return [[round(v, 2) for v in w[:4]] + [w[4], w[5], w[6]]
                for w in reading_order(self.doc[pno].get_text("words"))]

    def render(self, pno, scale):
        page = self.doc[pno]
        # limite di sicurezza per pagine enormi (planimetrie): circa 40 megapixel
        area = page.rect.width * page.rect.height * scale * scale
        scale *= min(1, (40e6 / max(area, 1)) ** 0.5)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        return "data:image/png;base64," + base64.b64encode(pix.tobytes("png")).decode()

    def _target(self, dest):
        """Destinazione di link e segnalibri: [pagina, altezza, indirizzo web], o None."""
        uri = dest.get("uri") or ""
        if dest.get("kind") == fitz.LINK_URI:  # solo web e posta: mai programmi o file del PC
            return [-1, 0, uri] if re.match(r"(https?|mailto):", uri, re.I) else None
        page, to = dest.get("page"), dest.get("to")
        if dest.get("kind") not in (fitz.LINK_GOTO, fitz.LINK_NAMED) or not isinstance(page, int) \
                or not 0 <= page < self.doc.page_count:
            return None
        return [page, max(0, to.y) if isinstance(to, fitz.Point) else 0, ""]

    def links(self, pno):
        found = [(list(ln["from"]), self._target(ln)) for ln in self.doc[pno].get_links()]
        return [{"rect": r, "page": t[0], "y": t[1], "uri": t[2]} for r, t in found if t]

    def outline(self):
        out = []
        for level, title, _, dest in self.doc.get_toc(simple=False):
            page, y, uri = self._target(dest) or (-1, 0, "")
            out.append({"level": level, "title": title.strip() or "(senza titolo)", "page": page, "y": y,
                        "uri": uri, "open": not dest.get("collapse")})
        return out

    def print_data(self, notes):
        """PDF pronto da stampare, con annotazioni e firme fissate sulla pagina."""
        self.need_doc()
        if not self.doc.permissions & fitz.PDF_PERM_PRINT:
            raise PdfError("L'autore ha bloccato la stampa di questo PDF.")
        if notes:
            doc, _ = self.with_notes()
        else:
            doc = fitz.open("pdf", self.doc.tobytes())
            doc.bake()
        return base64.b64encode(doc.tobytes()).decode()

    def search(self, text):
        self.need_doc()
        hits = []
        if text.strip():
            for page in self.doc:
                for r in page.search_for(text.strip()):
                    hits.append({"page": page.number, "rect": list(r)})
        return hits

    # --------------------------------------------------------- annulla / ripeti
    def _push(self, stack, data):
        stack.append(data)
        while len(stack) > 1 and sum(map(len, stack)) > UNDO_BYTES:
            stack.pop(0)

    def _travel(self, source, target):
        self.need_doc()
        if source:
            self._push(target, self.doc.tobytes())
            self.doc = fitz.open("pdf", source.pop())
            self.dirty = True
            self.new_xref = None
        return self.state()

    def undo(self):
        return self._travel(self._undo, self._redo)

    def redo(self):
        return self._travel(self._redo, self._undo)

    def touch(self):
        """Una nota e' in corso di scrittura: chiudendo ora va chiesta conferma."""
        self.dirty = True

    # ------------------------------------------------------------- annotazioni
    def _annot(self, page, xref):
        for a in page.annots():
            if a.xref == xref:
                return a
        raise PdfError("Questo elemento non esiste più.")

    def _write_note(self, annot, note):
        # non set_info(): ignora il testo vuoto, e una nota cancellata resterebbe nel file
        self.doc.xref_set_key(annot.xref, "Contents", fitz.get_pdf_str(note))

    @edit
    def add_markup(self, pno, kind, rects, color):
        page = self.doc[pno]
        add = {"Highlight": page.add_highlight_annot, "Underline": page.add_underline_annot,
               "StrikeOut": page.add_strikeout_annot}[kind]
        a = add([fitz.Rect(r) for r in rects])
        a.set_colors(stroke=rgb(color))
        a.update()
        self.new_xref = a.xref
        return [pno]

    @edit
    def add_shape(self, pno, kind, points, color, width=2):
        page = self.doc[pno]
        self.new_xref = self._shape(page, kind, points, color, width).xref
        return [pno]

    def _shape(self, page, kind, points, color, width):
        if kind == "Ink":
            a = page.add_ink_annot([[tuple(p) for p in stroke] for stroke in points])
        elif kind in ("Line", "Arrow"):
            a = page.add_line_annot(points[0], points[1])
            if kind == "Arrow":
                a.set_line_ends(fitz.PDF_ANNOT_LE_NONE, fitz.PDF_ANNOT_LE_OPEN_ARROW)
        else:
            rect = fitz.Rect(*points[0], *points[1]).normalize()
            a = (page.add_circle_annot if kind == "Circle" else page.add_rect_annot)(rect)
        if kind == "Area":  # evidenziatore rettangolare, per le scansioni
            a.set_colors(stroke=rgb(color), fill=rgb(color))
            a.set_border(width=0)
            a.update(opacity=0.4, blend_mode="Multiply")
        else:
            a.set_colors(stroke=rgb(color))
            a.set_border(width=width)
            a.update()
        return a

    @edit
    def set_text(self, pno, xref, rect, text, size, color, font="Helv"):
        """Casella di testo nuova (xref=None) o sostituzione di una esistente."""
        page = self.doc[pno]
        if xref:
            page.delete_annot(self._annot(page, xref))
        if text.strip():
            a = page.add_freetext_annot(fitz.Rect(rect), text, fontsize=size, fontname=font,
                                        text_color=rgb(color))
            self.new_xref = a.xref
        return [pno]

    @edit
    def add_image(self, pno, rect, data_url):
        """Immagine o firma, come timbro: resta spostabile finche' non si esporta."""
        page = self.doc[pno]
        try:
            data = base64.b64decode(data_url.split(",", 1)[1], validate=True)
            fitz.Pixmap(data)
        except Exception:
            raise PdfError("Immagine non valida.")
        a = page.add_stamp_annot(fitz.Rect(rect), stamp=data)
        self._write_note(a, "")  # PyMuPDF ci scrive "Image Stamp": sembrerebbe una nota
        self.new_xref = a.xref
        return [pno]

    @edit
    def set_note(self, pno, xref, note):
        page = self.doc[pno]  # il riferimento alla pagina deve restare vivo
        self._write_note(self._annot(page, xref), note)
        return [pno]

    @edit
    def set_color(self, pno, xref, color):
        page = self.doc[pno]
        a = self._annot(page, xref)
        fill = rgb(color) if a.colors.get("fill") else None
        a.set_colors(stroke=rgb(color), fill=fill)
        a.update(opacity=a.opacity if 0 <= a.opacity < 1 else None, blend_mode=a.blendmode)
        self.new_xref = xref
        return [pno]

    @edit
    def move_annot(self, pno, xref, rect):
        page = self.doc[pno]
        a = self._annot(page, xref)
        rect = fitz.Rect(rect)
        kind = a.type[1]
        if kind in MARKS:
            raise PdfError("Le evidenziazioni seguono il testo e non si spostano.")
        if kind in ("Ink", "Line"):  # MuPDF non le sposta: si ricreano con i punti trasformati
            m = a.rect.torect(rect)
            move = lambda p: tuple(fitz.Point(p) * m)
            color, width, note = hexa(a.colors["stroke"]), a.border["width"], a.info["content"]
            if kind == "Ink":
                pts = [[move(p) for p in s] for s in a.vertices]
            else:
                pts = [move(p) for p in a.vertices]
                kind = "Arrow" if a.line_ends and a.line_ends[1] else "Line"
            page.delete_annot(a)
            a = self._shape(page, kind, pts, color, width)
            self._write_note(a, note)
        else:
            a.set_rect(rect)
            if kind == "FreeText":
                a.update()
            elif kind in ("Square", "Circle"):
                a.update(opacity=a.opacity if 0 <= a.opacity < 1 else None, blend_mode=a.blendmode)
        self.new_xref = a.xref
        return [pno]

    @edit
    def delete_annot(self, pno, xref):
        page = self.doc[pno]
        page.delete_annot(self._annot(page, xref))
        return [pno]

    @edit
    def set_widget(self, pno, xref, value):
        page = self.doc[pno]
        for w in page.widgets():
            if w.xref == xref:
                w.field_value = value
                w.update()
                # campi con lo stesso nome possono stare su altre pagine
                return [p.number for p in self.doc if p.first_widget]
        raise PdfError("Campo non trovato.")

    # ------------------------------------------------- modifica testo esistente
    def text_at(self, pno, x, y):
        """Il tratto di testo con lo stesso stile sotto il punto (x, y)."""
        for block in self.doc[pno].get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)["blocks"]:
            for line in block.get("lines", []):
                if not fitz.Rect(line["bbox"]).contains((x, y)):
                    continue
                runs = []
                for s in line["spans"]:
                    style = (s["font"], round(s["size"], 1), s["color"])
                    if runs and runs[-1]["style"] == style:
                        runs[-1]["text"] += s["text"]
                        runs[-1]["rect"] = list(fitz.Rect(runs[-1]["rect"]) | fitz.Rect(s["bbox"]))
                    else:
                        runs.append({"style": style, "text": s["text"], "rect": list(s["bbox"]),
                                     "font": s["font"], "size": s["size"], "flags": s["flags"],
                                     "color": "#%06x" % s["color"], "origin": list(s["origin"])})
                for run in runs:
                    if run["rect"][0] <= x <= run["rect"][2] and run["text"].strip():
                        if abs(line["dir"][0] - 1) > 0.01:
                            raise PdfError("Il testo ruotato non si può modificare qui.")
                        del run["style"]
                        return run
        return None

    def _font_for(self, page, run, text):
        chars = {ord(c) for c in text if not c.isspace()}
        usable = lambda f: all(f.has_glyph(c) and not f.glyph_bbox(c).is_empty for c in chars)
        file = windows_fonts().get(font_key(run["font"]))
        if file:
            f = fitz.Font(fontfile=file)
            if usable(f):
                return f
        for xref, ext, _, base, *_ in page.get_fonts():
            if base.split("+")[-1] == run["font"].split("+")[-1] and ext != "n/a":
                try:
                    f = fitz.Font(fontbuffer=self.doc.extract_font(xref)[3])
                    if usable(f):
                        return f
                except Exception:
                    pass
        flags = run["flags"]
        family = "co" if flags & 8 else "ti" if flags & 4 else "he"
        bold, italic = bool(flags & 16), bool(flags & 2)
        name = {"he": ("helv", "heit", "hebo", "hebi"), "ti": ("tiro", "tiit", "tibo", "tibi"),
                "co": ("cour", "coit", "cobo", "cobi")}[family][bold * 2 + italic]
        f = fitz.Font(name)
        return f if usable(f) else fitz.Font("cjk")

    @edit
    def replace_text(self, pno, run, text):
        page = self.doc[pno]
        x0, _, x1, _ = run["rect"]
        base, size = run["origin"][1], run["size"]
        font = self._font_for(page, run, text)  # prima: il font originale puo' sparire col testo
        # striscia sottile a meta' delle lettere: non tocca le righe vicine
        page.add_redact_annot(fitz.Rect(x0 + .4, base - size * .32, x1 - .4, base - size * .18),
                              fill=False, cross_out=False)
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                              graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        if text.strip():
            room = page.rect.width - x0 - 8
            length = font.text_length(text, size)
            if length > max(room, x1 - x0):
                size *= max(room, x1 - x0) / length
            tw = fitz.TextWriter(page.rect, color=rgb(run["color"]))
            tw.append(run["origin"], text, font=font, fontsize=size)
            tw.write_text(page)
        return [pno]

    @edit
    def redact(self, pno, rects):
        """Oscuramento vero: il contenuto sotto viene tolto dal file, non solo coperto."""
        page = self.doc[pno]
        rects = [fitz.Rect(r).normalize() for r in rects]
        hit = lambda r: any(r.intersects(q) for q in rects)
        mid = lambda r: any(q.contains((r.tl + r.br) / 2) for q in rects)
        for a in list(page.annots()):
            if (a.type[1] in ("FreeText", "Stamp", "FileAttachment") and hit(a.rect)) or mid(a.rect):
                page.delete_annot(a)
        for w in list(page.widgets()):
            if hit(w.rect):
                page.delete_widget(w)
        for r in rects:
            page.add_redact_annot(r, fill=(0, 0, 0), cross_out=False)
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS,
                              graphics=fitz.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED)
        return [pno]

    # ------------------------------------------------------------------ pagine
    @edit
    def arrange(self, order):
        """Nuovo ordine delle pagine; quelle non elencate vengono eliminate."""
        if not order:
            raise PdfError("Il PDF deve avere almeno una pagina.")
        self.doc.select(order)

    @edit
    def rotate(self, pages, angle):
        for i in pages:
            page = self.doc[i]
            page.set_rotation(angle % 360)
            derotate(page)
        return pages

    @edit
    def insert_files(self, paths, at):
        src = self._merge(paths)
        self.doc.insert_pdf(src, start_at=at)

    @edit
    def insert_blank(self, at):
        ref = self.doc[max(0, at - 1)].rect
        self.doc.new_page(at, width=ref.width, height=ref.height)

    def _images_pdf(self, paths):
        out = fitz.open()
        for p in paths:
            try:
                with fitz.open(p) as img:
                    out.insert_pdf(fitz.open("pdf", img.convert_to_pdf()))
            except Exception:
                raise PdfError(f"Non riesco a leggere l'immagine «{Path(p).name}».")
        return out

    def _office_pdf(self, path):
        """Word, Excel e PowerPoint li converte PDF Sam da solo (office.py), senza altri programmi.
        I vecchi formati (.doc, .xls, .ppt) e OpenDocument passano da LibreOffice, se c'è."""
        if path.suffix.lower() in OOXML:
            import office
            try:
                return office.to_pdf(path.read_bytes(), path.suffix, DATA / "caratteri.json")
            except Exception:
                raise PdfError(f"Non riesco a convertire «{path.name}»: forse è danneggiato o protetto da password.")
        soffice = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice/program/soffice.exe"
        if not soffice.exists():
            modern = {".doc": ".docx", ".rtf": ".docx", ".odt": ".docx", ".xls": ".xlsx", ".ods": ".xlsx",
                      ".ppt": ".pptx", ".odp": ".pptx"}.get(path.suffix.lower(), ".docx")
            raise PdfError(f"«{path.name}» è in un formato vecchio o di LibreOffice. Aprilo e salvalo come "
                           f"{modern}: quello PDF Sam lo converte da solo.")
        profile = DATA / "libreoffice"  # profilo a parte: funziona anche con LibreOffice aperto
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
            src = Path(tmp) / ("documento" + path.suffix.lower())
            shutil.copyfile(path, src)
            try:
                subprocess.run([str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless",
                                "--norestore", "--convert-to", "pdf", "--outdir", tmp, str(src)],
                               timeout=300, stdin=subprocess.DEVNULL, capture_output=True,
                               creationflags=subprocess.CREATE_NO_WINDOW)
                return fitz.open("pdf", src.with_suffix(".pdf").read_bytes())
            except Exception:
                raise PdfError(f"LibreOffice non è riuscito a convertire «{path.name}»: "
                               "forse è danneggiato o protetto da password.")

    def _merge(self, paths):
        out, toc = fitz.open(), []

        def add(src):
            first = out.page_count
            out.insert_pdf(src)
            for level, title, page, *_ in src.get_toc():  # insert_pdf non copia i segnalibri
                toc.append([level, title, page + first if page > 0 else -1])

        for p in map(Path, paths):
            if p.suffix.lower() in OFFICE:
                add(self._office_pdf(p))
                continue
            if p.suffix.lower() in IMAGES:
                out.insert_pdf(self._images_pdf([p]))
                continue
            try:
                src = fitz.open("pdf", p.read_bytes())
                locked = src.needs_pass
            except Exception:
                raise PdfError(f"Non riesco a leggere «{p.name}».")
            if locked or not src.permissions & fitz.PDF_PERM_MODIFY:
                raise PdfError(f"«{p.name}» è protetto: aprilo e rimuovi la password, poi riprova.")
            for page in src:
                derotate(page)
            add(src)
        if toc:
            out.set_toc(toc)
        return out

    def merge(self, paths):
        if len(paths) < 2:
            raise PdfError("Scegli almeno due file da unire.")
        return self._adopt(self._merge(paths), "unito.pdf")

    def images_to_pdf(self, paths):
        return self._adopt(self._images_pdf(paths), "immagini.pdf")

    def extract(self, pages, out):
        self.need_rights()
        new = self._copy()
        new.select(pages)
        self._write(out, new.tobytes(garbage=4, deflate=True))
        return str(out)

    def split(self, mode, spec, folder):
        self.need_rights()
        n = self.doc.page_count
        if mode == "ranges":
            groups = parse_ranges(spec, n)
        else:
            if not str(spec).strip().isdigit() or int(spec) < 1:
                raise PdfError("Indica ogni quante pagine dividere (1 o più).")
            step = int(spec)
            groups = [list(range(i, min(i + step, n))) for i in range(0, n, step)]
        stem = Path(self.name).stem
        for g in groups:
            label = f"{g[0] + 1}" if len(g) == 1 else f"{g[0] + 1}-{g[-1] + 1}"
            self.extract(g, free_path(Path(folder) / f"{stem} p{label}.pdf"))
        return {"folder": str(folder), "count": len(groups)}

    # --------------------------------------------------------------- finiture
    @edit
    def watermark(self, text, color, opacity, size, angle):
        if not text.strip():
            raise PdfError("Scrivi il testo della filigrana.")
        font = fitz.Font("hebo")
        for page in self.doc:
            center = (page.rect.tl + page.rect.br) / 2
            fs = min(size, size * page.rect.width * 1.1 / max(font.text_length(text, size), 1))
            tw = fitz.TextWriter(page.rect, opacity=opacity, color=rgb(color))
            tw.append((center.x - font.text_length(text, fs) / 2, center.y + fs * .35), text,
                      font=font, fontsize=fs)
            tw.write_text(page, morph=(center, fitz.Matrix(angle)))

    @edit
    def page_numbers(self, position, start, total, skip_first):
        font, n = fitz.Font("helv"), self.doc.page_count
        for i, page in enumerate(self.doc):
            if skip_first and i == 0:
                continue
            text = f"{i + start} / {n + start - 1}" if total else str(i + start)
            fs = 10 * max(1, page.rect.height / 1200)
            w, (v, h) = font.text_length(text, fs), position.split("-")
            x = {"left": 36, "center": (page.rect.width - w) / 2, "right": page.rect.width - 36 - w}[h]
            y = 30 if v == "top" else page.rect.height - 22
            tw = fitz.TextWriter(page.rect)
            tw.append((x, y), text, font=font, fontsize=fs)
            tw.write_text(page)

    def ocr_page(self, pno, first):
        """Testo invisibile e selezionabile sopra una scansione. Una pagina per volta,
        cosi' l'interfaccia mostra l'avanzamento; un solo passo di annulla per tutte."""
        self.need_rights()
        page = self.doc[pno]
        if len(page.get_text("words")) >= 15:
            return {"skipped": True}
        if first or not self._undo:
            self._push(self._undo, self.doc.tobytes())
            self._redo.clear()
        dpi = min(300, int(72 * 6000 / max(page.rect.width, page.rect.height)))
        pix = page.get_pixmap(dpi=max(dpi, 72), alpha=False, annots=False)
        try:
            layer = fitz.open("pdf", pix.pdfocr_tobytes(language="ita+eng", tessdata=TESSDATA))
        except Exception as e:
            raise PdfError(f"Riconoscimento del testo non riuscito: {e}")
        for img in layer[0].get_images():
            layer[0].delete_image(img[0])  # resta solo il testo, l'immagine originale e' intatta
        found = len(layer[0].get_text("words"))
        if found:
            page.show_pdf_page(page.rect, layer, 0, keep_proportion=False)
            self.dirty = True
        self.new_xref = None
        return {"skipped": False, "words": found, "state": self.state([pno])}

    # ------------------------------------------------------------- salvataggi
    def _write(self, out, data):
        """Le copie non possono sostituire il PDF aperto, che e' la versione modificabile."""
        if self.path and os.path.exists(out) and os.path.samefile(out, self.path):
            raise PdfError("Questo è il PDF aperto: scegli un nome diverso per la copia.")
        atomic_write(out, data)

    def _copy(self):
        """Copia per i file in uscita. Firme e immagini entrano nel contenuto della pagina:
        come timbri le ignorano molti lettori (l'anteprima di Android, Word). Nel documento
        aperto restano timbri, spostabili finche' non lo si chiude."""
        doc = fitz.open("pdf", self.doc.tobytes())
        for page in doc:
            for a in list(page.annots(types=[fitz.PDF_ANNOT_STAMP])):
                image = stamp_image(doc, a)
                if image and not a.info.get("content", "").strip():  # con una nota resta timbro
                    page.insert_image(a.rect, xref=image, keep_proportion=False)
                    page.delete_annot(a)
        return doc

    def _bytes(self, garbage=3, **extra):
        # su una copia: la pulizia rinumera gli oggetti e le note a schermo perderebbero il legame
        return self._copy().tobytes(garbage=garbage, deflate=True, **extra)

    def save(self, path=None):
        self.need_rights()
        path = path or self.path
        crypt = dict(self.crypt, encryption=fitz.PDF_ENCRYPT_AES_256) if self.crypt else {}
        atomic_write(path, self._bytes(**crypt))
        self.path, self.name, self.dirty = str(path), Path(path).name, False
        self.new_xref = None
        return self.state([])

    def export_notes(self, out):
        """Copia con evidenziazioni e note stampate in modo permanente sulla pagina."""
        self.need_rights()
        doc, count = self.with_notes()
        self._write(out, doc.tobytes(garbage=4, deflate=True))
        return {"path": str(out), "notes": count}

    def with_notes(self):
        doc = fitz.open("pdf", self.doc.tobytes())
        todo = []
        for i in range(doc.page_count):
            notes = [a for a in self.pageinfo(i)["annots"] if a["note"].strip()]
            todo.append(sorted(notes, key=lambda a: (int(a["rect"][1]), a["rect"][0])))
        doc.bake()
        shift = number = 0
        for i, notes in enumerate(todo):
            if not notes:
                continue
            for a in notes:
                number += 1
                a["n"] = number
            shift += self._margin(doc, i + shift, notes)
        return doc, number

    @staticmethod
    def _note_html(a, quote=False):
        body = html.escape(a["note"].strip()).replace("\n", "<br>")
        head = ""
        if quote:
            q = a["quote"] if len(a["quote"]) < 160 else a["quote"][:157] + "..."
            head = f"<i>«{html.escape(q)}»</i><br>" if q else ""
        return f"<p><b>{a['n']}.</b> {head}{body}</p>"

    def _margin(self, doc, pno, notes):
        """Allarga la pagina e scrive le note a lato. Restituisce le pagine aggiunte."""
        page = doc[pno]
        page.wrap_contents()
        W, H = page.rect.width, page.rect.height
        s = max(.6, min(6, max(W, H) / 842))  # le pagine grandi vogliono caratteri grandi
        M, pad, gap = 190 * s, 5 * s, 6 * s
        left, box_w = W + 16 * s, M - 24 * s
        css = lambda fs: f"* {{font-family: sans-serif; font-size: {fs}px; line-height: 1.25;}} body, p {{margin: 0;}}"

        def height(a, fs):
            story = fitz.Story(self._note_html(a), user_css=css(fs))
            return story.place(fitz.Rect(0, 0, box_w - 2 * pad, 1e6))[1][3] + 2 * pad + 1

        room = H - 20 * s
        for fs in (9 * s, 8 * s, 7 * s):
            heights = [height(a, fs) for a in notes]
            if sum(heights) + gap * (len(notes) - 1) <= room:
                break
        fit = len(notes)
        if sum(heights) + gap * (fit - 1) > room:  # il resto va su una pagina dedicata
            room -= 14 * s
            while fit and sum(heights[:fit]) + gap * (fit - 1) > room:
                fit -= 1

        # posizione: accanto al testo, spinte in basso se si toccano, poi in alto se sforano
        top, ys = 10 * s, []
        anchors = []
        for a in notes:
            q = (a.get("quads") or [a["rect"]])[0]  # la linea parte sotto il testo, o a meta' dell'area
            anchors.append((min(q[2], W), q[1], q[3] if a.get("quads") else (q[1] + q[3]) / 2))
        for k in range(fit):
            y = max(anchors[k][1] - pad, top)
            ys.append(y)
            top = y + heights[k] + gap
        low = 10 * s + room
        for k in reversed(range(fit)):
            ys[k] = min(ys[k], low - heights[k])
            low = ys[k] - gap

        # allarga a destra senza rifare la pagina: link, segnalibri e testo restano vivi
        # (riquadri scritti a mano: set_cropbox rifiuta i PDF la cui origine non e' zero)
        crop = fitz.Rect(0, 0, W + M, H) * ~page.transformation_matrix
        for key, r in (("MediaBox", crop | page.mediabox), ("CropBox", crop)):
            doc.xref_set_key(page.xref, key, "[%g %g %g %g]" % tuple(r))
        page = doc.reload_page(page)
        page.draw_rect(fitz.Rect(W, 0, W + M, H), color=None, fill=(.975, .975, .97))
        page.draw_line((W, 0), (W, H), color=(.8, .8, .8), width=.5 * s)
        for k, a in enumerate(notes):
            col = rgb(a["color"])
            lum = .3 * col[0] + .59 * col[1] + .11 * col[2]
            dark = tuple(c * min(1, .42 / max(lum, .01)) for c in col)
            x, y0, y1 = anchors[k]
            if k < fit:
                box = fitz.Rect(left, ys[k], left + box_w, ys[k] + heights[k])
                y_in = box.y0 + min(heights[k] / 2, 9 * s)
                page.draw_polyline([(x, y1), (W + 4 * s, y1), (left, y_in)], color=dark,
                                   width=.6 * s, stroke_opacity=.75)
                page.draw_rect(box, color=dark, fill=(1, 1, 1), width=.6 * s)
                page.draw_line(box.tl, box.bl, color=dark, width=2.4 * s)
                page.insert_htmlbox(box + (pad, pad, -pad, 0), self._note_html(a), css=css(fs))
            r = (3.6 if a["n"] < 100 else 4.8) * s
            c = fitz.Point(min(x + r * .6, W - r), max(y0, r))
            page.draw_circle(c, r, color=None, fill=dark)
            t, tf = str(a["n"]), 5.4 * s
            page.insert_text((c.x - fitz.get_text_length(t, "hebo", tf) / 2, c.y + tf * .36), t,
                             fontname="hebo", fontsize=tf, color=(1, 1, 1))
        if fit == len(notes):
            return 0
        page.insert_text((left, H - 8 * s), "Altre note alla pagina seguente", fontname="heit",
                         fontsize=7 * s, color=(.35, .35, .35))
        head = "<h3>Note (segue)</h3>"
        body = "".join(self._note_html(a, True) for a in notes[fit:])
        story = fitz.Story(head + body, user_css=css(10 * s) + f"p {{margin-bottom: {8 * s}px;}}"
                           f"h3 {{font-size: {13 * s}px; margin-bottom: {8 * s}px;}}")
        buf = io.BytesIO()
        writer, more = fitz.DocumentWriter(buf), True
        while more:
            dev = writer.begin_page(fitz.Rect(0, 0, W, H))
            more, _ = story.place(fitz.Rect(45 * s, 45 * s, W - 45 * s, H - 45 * s))
            story.draw(dev)
            writer.end_page()
        writer.close()
        extra = fitz.open("pdf", buf.getvalue())
        doc.insert_pdf(extra, start_at=pno + 1)
        return extra.page_count

    def compress(self, level, out):
        self.need_rights()
        before = len(self._bytes())
        doc = self._copy()
        target, quality = {"low": (200, 85), "medium": (150, 72), "high": (96, 50)}[level]
        doc.rewrite_images(dpi_threshold=target + 20, dpi_target=target, quality=quality)
        try:
            doc.subset_fonts()
        except Exception:
            pass  # solo un guadagno in meno
        data = min(doc.tobytes(garbage=4, deflate=True, use_objstms=1),
                   self._bytes(garbage=4, use_objstms=1), key=len)
        self._write(out, data)
        original = os.path.getsize(self.path) if self.path and os.path.exists(self.path) else before
        return {"path": str(out), "before": original, "after": len(data)}

    def to_images(self, folder, dpi):
        self.need_doc()
        out = free_path(Path(folder) / f"{Path(self.name).stem} immagini")
        out.mkdir()
        for page in self.doc:
            page.get_pixmap(dpi=int(dpi)).save(str(out / f"pagina {page.number + 1:03d}.jpg"),
                                               jpg_quality=90)
        return {"folder": str(out), "count": self.doc.page_count}

    def to_docx(self, out):
        self.need_rights()
        from pdf2docx import Converter
        with tempfile.TemporaryDirectory() as tmp:
            conv = Converter(stream=self._copy().tobytes())
            try:
                target = Path(tmp) / "out.docx"
                conv.convert(str(target))
            except Exception as e:
                raise PdfError(f"Conversione in Word non riuscita: {e}")
            finally:
                conv.close()
            atomic_write(out, target.read_bytes())
        return {"path": str(out)}

    def protect(self, out, password):
        self.need_rights()
        if not password:
            raise PdfError("Scrivi una password.")
        self._write(out, self._bytes(encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=password,
                                      owner_pw=password))
        return {"path": str(out)}

    def unlock(self, out):
        self.need_rights()
        if not self.crypt:
            raise PdfError("Questo PDF non è protetto da password.")
        self._write(out, self._bytes())
        return {"path": str(out)}
