"""Controllo del motore: .venv\\Scripts\\python.exe test_engine.py [cartella per i PDF di prova]"""
import base64
import sys
import tempfile
from pathlib import Path

import pymupdf as fitz

from engine import Engine, NeedPassword, PdfError, parse_ranges

out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp())
out.mkdir(exist_ok=True)


def fails(fn, *args, exc=PdfError):
    try:
        fn(*args)
    except exc:
        return True
    raise AssertionError(f"{fn.__name__} doveva fallire")


def sample(path, pages=3, rotation=0, crop=False, origin=False):
    d = fitz.open()
    for n in range(pages):
        p = d.new_page()
        p.insert_text((72, 80), f"Contratto di prova, pagina {n + 1}", fontsize=18, fontname="hebo")
        for k in range(12):
            p.insert_text((72, 120 + k * 22), f"Riga {k + 1}: il pagamento avviene entro trenta giorni.",
                          fontsize=12, fontname="tiro")
        if crop:
            p.set_cropbox(fitz.Rect(30, 40, 560, 800))
        if origin:  # fogli con origine diversa da zero, come escono da certi programmi di grafica
            d.xref_set_key(p.xref, "MediaBox", "[-21.5 -33.25 610 870]")
            d.xref_set_key(p.xref, "CropBox", "[-10.5 12.25 590.125 850]")
        p.set_rotation(rotation)
    d.save(path)
    return str(path)


def line(e, pno, start):
    ws = [w for w in e.words(pno)]
    i = next(i for i, w in enumerate(ws) if w[4] == start)
    same = [w for w in ws if w[5:7] == ws[i][5:7]]
    return [min(w[0] for w in same), same[0][1], max(w[2] for w in same), same[0][3]]


# intervalli
assert parse_ranges("1-3, 5, 8-", 9) == [[0, 1, 2], [4], [7, 8]]
for bad in ("", "0-2", "4-99", "a", "3-1"):
    fails(parse_ranges, bad, 9)

# evidenzia + nota, riapri, annulla
e = Engine()
fails(e.undo)
src = sample(out / "a.pdf")
e.open(src)
r = line(e, 0, "Riga")
st = e.add_markup(0, "Highlight", [[r[0], r[1], r[0] + 120, r[3]]], "#ffd400")
x = st["sel"]
st = e.set_note(0, x, "Verificare: però <b>non</b> è chiaro – 30 o 60 giorni?\nCosto 100 €")
a = st["pages"][0]["annots"][0]
assert a["quote"].startswith("Riga 1:"), a
assert a["note"].endswith("100 €")
e.save(out / "a_note.pdf")
e2 = Engine()
assert e2.open(out / "a_note.pdf")["pages"][0]["annots"][0]["note"] == a["note"]
e.undo(); e.undo()
assert not e.pageinfo(0)["annots"]
e.redo(); st = e.redo()
assert st["pages"][0]["annots"][0]["note"] == a["note"]

assert e.set_note(0, x, "")["pages"][0]["annots"][0]["note"] == ""  # svuotare una nota la toglie

# copia con note visibili: pagina piu' larga, nota leggibile come testo, originale intatto
for kw in ({}, {"rotation": 90}, {"crop": True}, {"origin": True}, {"origin": True, "rotation": 270}):
    e = Engine()
    e.open(sample(out / "v.pdf", **kw))
    page0 = e.pageinfo(0)
    r = line(e, 0, "Riga")
    x = e.add_markup(0, "Highlight", [r], "#7ee787")["sel"]
    e.set_note(0, x, "Nota perché <così> €")
    got = e.pageinfo(0)["annots"][0]
    assert abs(got["quads"][0][0] - r[0]) < 2 and abs(got["quads"][0][1] - r[1]) < 3, (kw, got, r)
    e.export_notes(out / f"note_{'_'.join(kw) or 'base'}.pdf")
    d = fitz.open(out / f"note_{'_'.join(kw) or 'base'}.pdf")
    assert d.page_count == 3 and not list(d[0].annots())
    assert d[0].rect.width > page0["w"] + 100 and abs(d[0].rect.height - page0["h"]) < .1
    assert d[1].rect.width == page0["w"]
    hit = d[0].search_for("Nota perché <così> €")
    assert hit and hit[0].x0 > page0["w"], (kw, hit)

# raddrizzare una pagina ruotata non deve cambiare un pixel, neppure di campi e annotazioni
for angle in (90, 180, 270):
    for kw in ({}, {"crop": True}, {"origin": True}):
        d = fitz.open(sample(out / f"base{angle}{''.join(kw)}.pdf", 1, **kw))
        p = d[0]
        p.add_highlight_annot(p.search_for("Riga 3"))
        p.add_ink_annot([[(100, 500), (150, 560), (200, 500)], [(100, 600), (200, 600)]])
        p.add_line_annot((250, 500), (300, 600))
        p.add_freetext_annot(fitz.Rect(300, 400, 420, 430), "Casella", fontsize=14)
        for kind, name, y in ((fitz.PDF_WIDGET_TYPE_TEXT, "nome", 450), (fitz.PDF_WIDGET_TYPE_CHECKBOX, "si", 480)):
            w = fitz.Widget()
            w.field_type, w.field_name, w.rect = kind, name, fitz.Rect(330, y, 330 + (120 if kind == 7 else 20), y + 20)
            w.field_value = "Mario" if kind == fitz.PDF_WIDGET_TYPE_TEXT else True
            p.add_widget(w)
        p.set_rotation(angle)
        name = out / f"r{angle}{''.join(kw)}.pdf"
        d.save(name)
        want = fitz.open(name)[0].get_pixmap(dpi=72, alpha=False)
        e = Engine()
        st = e.open(name)
        got = e.doc[0].get_pixmap(dpi=72, alpha=False)
        assert (want.w, want.h) == (got.w, got.h), (angle, kw, want, got)
        diff = sum(abs(a - b) > 90 for a, b in zip(want.samples, got.samples)) / len(want.samples)
        assert diff < .004, (angle, kw, diff)
        assert "Riga 3" in st["pages"][0]["annots"][0]["quote"], st["pages"][0]["annots"][0]

# tantissime note: nessuna va persa
e = Engine()
e.open(sample(out / "b.pdf"))
for k in range(12):
    ws = [w for w in e.words(0) if w[4] == "pagamento"][k]
    x = e.add_markup(0, "Highlight", [ws[:4]], "#ff9ecb")["sel"]
    e.set_note(0, x, f"INIZIO{k} " + "testo lungo della nota " * 25 + f"FINE{k}")
e.export_notes(out / "note_tante.pdf")
d = fitz.open(out / "note_tante.pdf")
text = "".join(p.get_text() for p in d)
assert d.page_count > 3 and all(f"INIZIO{k}" in text and f"FINE{k}" in text for k in range(12))
assert "pagina 2" in d[d.page_count - 2].get_text()

# forme, testo, immagine: aggiungi, sposta, elimina
e = Engine()
e.open(src)
pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 40, 20), True)
pix.clear_with(90)
png = "data:image/png;base64," + base64.b64encode(pix.tobytes("png")).decode()
added = [e.add_shape(1, k, [[100, 400], [200, 460]], "#d1242f", 3)["sel"]
         for k in ("Square", "Circle", "Line", "Arrow", "Area")]
added.append(e.add_shape(1, "Ink", [[[100, 500], [130, 520], [160, 500]]], "#0969da", 2)["sel"])
added.append(e.set_text(1, None, [300, 400, 500, 430], "Perché no? €", 14, "#0969da")["sel"])
added.append(e.add_image(1, [300, 500, 380, 540], png)["sel"])
for x in added:
    before = next(a for a in e.pageinfo(1)["annots"] if a["xref"] == x)
    r = [v + 30 for v in before["rect"]]
    st = e.move_annot(1, x, r)
    after = next(a for a in st["pages"][1]["annots"] if a["xref"] == st["sel"])
    assert all(abs(p - q) < 4 for p, q in zip(after["rect"], r)), (before, after)
    assert before["color"] == after["color"], (before, after)
assert len(e.pageinfo(1)["annots"]) == len(added)
assert not any(a["note"] for a in e.pageinfo(1)["annots"])
e.save(out / "forme.pdf")
# firme e immagini salvate dentro la pagina: le vedono anche i lettori che ignorano le annotazioni
d = fitz.open(out / "forme.pdf")
assert not list(d[1].annots(types=[fitz.PDF_ANNOT_STAMP])) and len(d[1].get_images()) == 1
assert len(list(d[1].annots())) == len(added) - 1
assert any(a["type"] == "Stamp" for a in e.pageinfo(1)["annots"])  # nel PDF aperto resta spostabile
fails(e.add_image, 1, [0, 0, 10, 10], "data:image/png;base64,AAAA")
assert len(e.pageinfo(1)["annots"]) == len(added)

# modifica del testo: cambia solo quella riga
e.open(src)
w = [w for w in e.words(0) if w[4] == "pagamento"][3]
run = e.text_at(0, (w[0] + w[2]) / 2, (w[1] + w[3]) / 2)
assert run["text"].startswith("Riga 4"), run
e.replace_text(0, run, "Riga 4: il saldo è dovuto entro 60 giorni.")
t = e.doc[0].get_text()
assert "Riga 4: il saldo è dovuto entro 60 giorni." in t and t.count("pagamento") == 11, t
assert "Riga 3: il pagamento" in t and "Riga 5: il pagamento" in t
seq = " ".join(w[4] for w in e.words(0))
assert "giorni. Riga 4: il saldo è dovuto entro 60 giorni. Riga 5:" in seq, seq
e.save(out / "testo.pdf")
d = fitz.open()  # due colonne: l'ordine resta colonna per colonna
p = d.new_page()
for x, name in ((60, "sinistra"), (320, "destra")):
    p.insert_textbox((x, 60, x + 200, 700), f"{name} prima seconda terza quarta quinta " * 12, fontsize=11)
before = p.get_text("words")
from engine import reading_order
assert reading_order(before) == before

# oscuramento: il testo sparisce davvero dal file salvato
w = [w for w in e.words(0) if w[4] == "pagamento"][0]
e.set_text(0, None, [w[0], w[1], w[0] + 80, w[3]], "SEGRETO", 10, "#000000")
e.redact(0, [w[:4]])
e.save(out / "oscurato.pdf")
t = fitz.open(out / "oscurato.pdf")[0].get_text()
assert t.count("pagamento") == 10 and "SEGRETO" not in t

# pagine
e.open(src)
e.arrange([2, 0])
assert "pagina 3" in e.doc[0].get_text() and e.doc.page_count == 2
e.rotate([0], 90)
assert e.pageinfo(0)["w"] > e.pageinfo(0)["h"]
e.insert_files([src], 1)
assert e.doc.page_count == 5 and "pagina 1" in e.doc[1].get_text()
fails(e.arrange, [])
assert e.doc.page_count == 5
e.open(src)
assert e.split("every", "2", out)["count"] == 2
e.merge([src, src])
assert e.doc.page_count == 6 and e.path is None
e.watermark("BOZZA", "#888888", .3, 90, 45)
e.page_numbers("bottom-center", 1, True, False)
assert "6 / 6" in e.doc[5].get_text() and "BOZZA" in e.doc[5].get_text()
e.save(out / "finiture.pdf")

# link e segnalibri: destinazioni giuste, niente programmi, sopravvivono a riordino e unione
d = fitz.open(src)
for y, ln in ((100, {"kind": fitz.LINK_GOTO, "page": 2, "to": fitz.Point(72, 300)}),
              (140, {"kind": fitz.LINK_URI, "uri": "https://example.com/a"}),
              (180, {"kind": fitz.LINK_URI, "uri": "file:///C:/Windows/notepad.exe"})):
    d[0].insert_link({**ln, "from": fitz.Rect(70, y, 200, y + 20)})
d.set_toc([[1, "Uno", 1], [2, "Uno A", 2], [1, "Due", 3]])
d.save(out / "link.pdf")
e.open(out / "link.pdf")
found = e.links(0)
assert [(x["page"], round(x["y"]), x["uri"]) for x in found] == [(2, 300, ""), (-1, 0, "https://example.com/a")], found
assert [(b["level"], b["title"], b["page"]) for b in e.outline()] == [(1, "Uno", 0), (2, "Uno A", 1), (1, "Due", 2)]
e.arrange([2, 0, 1])
assert e.links(1)[0]["page"] == 0 and [b["page"] for b in e.outline() if b["title"] == "Due"] == [0]
e.merge([src, out / "link.pdf"])
assert [b["page"] for b in e.outline()] == [3, 4, 5]
e.open(src)
x = e.add_markup(0, "Highlight", [line(e, 0, "Riga")], "#ffe14a")["sel"]
e.set_note(0, x, "da stampare")
for notes in (True, False):
    p = fitz.open("pdf", base64.b64decode(e.print_data(notes)))
    assert bool(p[0].search_for("da stampare")) == notes and not list(p[0].annots())
assert e.pageinfo(0)["annots"][0]["note"] == "da stampare"

# password: la protezione resta dopo il salvataggio, si toglie solo con Sblocca
e.open(src)
e.protect(out / "pw.pdf", "segreta")
fails(e.open, out / "pw.pdf", exc=NeedPassword)
fails(e.open, out / "pw.pdf", "sbagliata", exc=NeedPassword)
e.open(out / "pw.pdf", "segreta")
e.rotate([0], 90)
e.save()
assert fitz.open(out / "pw.pdf").needs_pass
e.unlock(out / "libero.pdf")
fails(e.unlock, out / "pw.pdf")  # mai sopra il file aperto
assert not fitz.open(out / "libero.pdf").needs_pass
d = fitz.open(src)
d.save(out / "bloccato.pdf", encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="capo", user_pw="",
       permissions=fitz.PDF_PERM_PRINT)
assert e.open(out / "bloccato.pdf")["readonly"]
fails(e.rotate, [0], 90)
fails(e.unlock, out / "no.pdf")
assert not e.open(out / "bloccato.pdf", "capo")["readonly"]

# moduli
d = fitz.open()
p = d.new_page()
for kind, name, y in ((fitz.PDF_WIDGET_TYPE_TEXT, "nome", 100), (fitz.PDF_WIDGET_TYPE_CHECKBOX, "ok", 140)):
    w = fitz.Widget()
    w.field_type, w.field_name, w.rect = kind, name, fitz.Rect(100, y, 220, y + 20)
    p.add_widget(w)
d.save(out / "modulo.pdf")
st = e.open(out / "modulo.pdf")
ws = st["pages"][0]["widgets"]
e.set_widget(0, ws[0]["xref"], "Samuèl")
e.set_widget(0, ws[1]["xref"], True)
e.save(out / "modulo_pieno.pdf")
vals = [w["value"] for w in e.open(out / "modulo_pieno.pdf")["pages"][0]["widgets"]]
assert vals[0] == "Samuèl" and vals[1] not in (False, "Off", ""), vals

# scansione: OCR, evidenziazione sul testo riconosciuto, compressione, conversioni
pix = fitz.open(src)[0].get_pixmap(dpi=250)
pix.save(str(out / "scan.png"))
e.images_to_pdf([out / "scan.png"])
assert not e.words(0)
res = e.ocr_page(0, True)
words = [w[4] for w in e.words(0)]
assert res["words"] > 50 and "pagamento" in words and "giorni." in words, words
r = line(e, 0, "Riga")
ref = fitz.open(src)[0].search_for("Riga 1:")[0]
k = e.doc[0].rect.width / fitz.open(src)[0].rect.width
assert abs(r[0] - ref.x0 * k) < 4 * k and abs(r[1] - ref.y0 * k) < 6 * k, (r, ref, k)
assert e.ocr_page(0, True)["skipped"]
e.save(out / "ocr.pdf")
c = e.compress("high", out / "compresso.pdf")
assert c["after"] < c["before"] and "pagamento" in fitz.open(out / "compresso.pdf")[0].get_text()
e.undo()
assert not e.words(0)
e.open(src)
assert len(list(Path(e.to_images(out, 100)["folder"]).glob("*.jpg"))) == 3
e.to_docx(out / "a.docx")
from docx import Document
assert "trenta giorni" in "\n".join(p.text for p in Document(out / "a.docx").paragraphs)
st = e.open(out / "a.docx")  # giro completo Word -> PDF, senza programmi esterni
assert "trenta giorni" in e.doc[0].get_text() and st["name"] == "a.pdf" and st["dirty"] and not st["path"]
e.merge([src, out / "a.docx", out / "scan.png"])
assert e.doc.page_count >= 7
import office  # Excel e PowerPoint senza LibreOffice: celle, formati italiani, diapositive
import io, zipfile


def pack(parts):  # un file Office minimo, fatto di pochi XML
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, xml in parts.items():
            z.writestr(name, xml)
    return buf.getvalue()


R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
REL = lambda t, kind: ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
                       'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s" Target="%s"/></Relationships>' % (kind, t))
xl = office.to_pdf(pack({
    "xl/workbook.xml": '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" %s><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>' % R,
    "xl/_rels/workbook.xml.rels": REL("worksheets/sheet1.xml", "worksheet"),
    "xl/worksheets/sheet1.xml": '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'
                                '<c r="A1" t="inlineStr"><is><t>Affitto</t></is></c><c r="B1"><v>1300.5</v></c></row></sheetData></worksheet>'}),
    ".xlsx", out / "caratteri.json")
assert "Affitto" in xl[0].get_text() and "1300,5" in xl[0].get_text()
pp = office.to_pdf(pack({
    "ppt/presentation.xml": '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" %s><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>'
                            '<p:sldSz cx="9144000" cy="6858000"/></p:presentation>' % R,
    "ppt/_rels/presentation.xml.rels": REL("slides/slide1.xml", "slide"),
    "ppt/slides/slide1.xml": '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                             '<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/>'
                             '<a:ext cx="9144000" cy="1000000"/></a:xfrm><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/>'
                             '<a:p><a:r><a:t>Diapositiva di prova</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'}),
    ".pptx", out / "caratteri.json")
assert pp.page_count == 1 and round(pp[0].rect.width) == 720 and "Diapositiva di prova" in pp[0].get_text()
assert pp[0].get_pixmap(clip=fitz.Rect(700, 70, 710, 75)).pixel(0, 0) == (255, 0, 0)  # la forma rossa c'è
assert office.format_value(1234.5, '#,##0.00 "€"') == "1.234,50 €" and office.format_value(46023, "d mmmm yyyy") == "1 gennaio 2026"
assert office.format_value(0.256, "0.0%") == "25,6%" and office.format_value(-5, "#,##0;[Red](#,##0)") == "(5)"
(out / "rotto.docx").write_bytes(b"PK\x03\x04 non un documento")
fails(e.open, out / "rotto.docx")
(out / "rotto.xlsx").write_bytes(b"PK\x03\x04 non un foglio")
fails(e.open, out / "rotto.xlsx")
assert e.doc.page_count >= 7  # il documento aperto resta
print("OK, file di prova in", out)
