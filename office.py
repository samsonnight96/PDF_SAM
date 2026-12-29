"""Word (.docx) in PDF senza programmi esterni.

Come fa Office: si legge il file Word (uno zip di XML), si ricostruiscono pagine, stili,
elenchi, tabelle, immagini, intestazioni e piè di pagina, e MuPDF impagina il risultato.
ponytail: niente note a piè di pagina, caselle di testo mobili, colonne e grafici;
le immagini ancorate finiscono in linea con il testo. Si aggiungono quando servono.
"""
import html
import io
import json
import os
import posixpath
import re
import zipfile
from pathlib import Path, PurePosixPath

import pymupdf as fitz
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W,
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
      "v": "urn:schemas-microsoft-com:vml",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}
REL = "{%s}id" % NS["r"]
PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
HIGHLIGHT = {"yellow": "#ffff00", "green": "#00ff00", "cyan": "#00ffff", "magenta": "#ff00ff", "blue": "#0000ff",
             "red": "#ff0000", "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
             "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000", "darkGray": "#808080",
             "lightGray": "#c0c0c0", "black": "#000000", "white": "#ffffff"}
BULLETS = {"\uf0b7": "•", "\uf0a7": "▪", "\uf0d8": "➢", "\uf0fc": "✓", "\uf076": "❖", "\uf0a8": "•", "§": "▪", "": "•"}
SIMILAR = {"dejavu sans": "Verdana", "bitstream vera sans": "Verdana", "liberation sans": "Arial", "arimo": "Arial",
           "liberation serif": "Times New Roman", "tinos": "Times New Roman", "liberation mono": "Courier New",
           "carlito": "Calibri", "caladea": "Cambria", "aptos": "Calibri", "aptos display": "Calibri Light",
           "helvetica": "Arial", "noto sans": "Segoe UI", "open sans": "Segoe UI", "roboto": "Segoe UI"}
IMAGES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}  # ponytail: EMF/WMF non si disegnano


def q(tag):
    return "{%s}%s" % (W, tag)


def attr(el, name="val"):
    return None if el is None else el.get(q(name))


def twip(v, default=0.0):
    try:
        return int(float(v)) / 20
    except (TypeError, ValueError):
        return default


def on(el):
    return el is not None and attr(el) not in ("0", "false", "off", "none")


def roman(n):
    out = ""
    for v, s in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                 (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        while n >= v:
            out, n = out + s, n - v
    return out


def letter(n):
    return chr(96 + (n - 1) % 26 + 1) * ((n - 1) // 26 + 1)


def fonts_on_pc(cache):
    """Famiglia -> file di Windows per normale/grassetto/corsivo; letti una volta e ricordati."""
    if cache.exists():
        return json.loads(cache.read_text("utf8"))
    from fontTools.ttLib import TTCollection, TTFont
    found = {}
    dirs = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"]
    for f in (f for d in dirs if d.is_dir() for f in d.iterdir()):
        if f.suffix.lower() not in (".ttf", ".otf", ".ttc"):
            continue
        try:
            font = TTCollection(str(f), lazy=True).fonts[0] if f.suffix.lower() == ".ttc" else TTFont(str(f), lazy=True)
            names = font["name"]
            family = str(names.getName(1, 3, 1, 1033) or names.getName(1, 1, 0, 0) or "")
            style = str(names.getName(2, 3, 1, 1033) or names.getName(2, 1, 0, 0) or "").lower()
        except Exception:
            continue
        key = ("b" if "bold" in style else "") + ("i" if "italic" in style or "oblique" in style else "")
        if family and style.replace("bold", "").replace("italic", "").replace("oblique", "").strip() in ("", "regular"):
            found.setdefault(family.lower(), {}).setdefault(key or "r", str(f))
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_text(json.dumps(found), "utf8")
    return found


class Base:
    """Quello che serve a Word, Excel e PowerPoint: lo zip, le immagini, i caratteri del PC."""

    def __init__(self, data, font_cache):
        self.zip = zipfile.ZipFile(io.BytesIO(data))
        self.archive = fitz.Archive()
        self.used_fonts, self.images, self.added = set(), 0, set()
        self.cache = font_cache
        self.fonts = fonts_on_pc(font_cache)

    def xml(self, name):
        try:
            return etree.fromstring(self.zip.read(name), PARSER)
        except KeyError:
            return None

    def rels(self, part):
        p = PurePosixPath(part)
        root = self.xml(str(p.parent / "_rels" / (p.name + ".rels")))
        out = {}
        for r in ([] if root is None else root):
            target = r.get("Target", "")
            out[r.get("Id")] = target if r.get("TargetMode") == "External" else \
                posixpath.normpath(str(p.parent / target)).lstrip("/")
        return out

    def font_css(self, name):
        if "r" not in self.fonts.get(name.lower(), {}):  # carattere che il PC non ha (o solo in grassetto): uno simile
            name = SIMILAR.get(name.lower(), name)
        if "r" not in self.fonts.get(name.lower(), {}):
            serif = any(s in name.lower() for s in ("times", "cambria", "georgia", "garamond", "book", "serif"))
            name = "Times New Roman" if serif else ("Calibri" if "calibri" in self.fonts else "Arial")
        self.used_fonts.add(name)  # stesso nome, maiuscole comprese, nel css dei caratteri
        return "font-family:'%s'" % name

    def css(self):
        faces = []
        for fam in sorted(self.used_fonts):
            for key, (weight, style) in {"r": ("normal", "normal"), "b": ("bold", "normal"),
                                         "i": ("normal", "italic"), "bi": ("bold", "italic")}.items():
                path = self.fonts.get(fam.lower(), {}).get(key)
                if path:
                    name = "f%d_%s%s" % (abs(hash(path)), key, Path(path).suffix.lower())
                    if name not in self.added:
                        self.added.add(name)
                        self.archive.add((self.clean_font(path), name))
                    faces.append("@font-face{font-family:'%s';src:url(%s);font-weight:%s;font-style:%s}"
                                 % (fam, name, weight, style))
        return "".join(faces) + "body{margin:0} p{margin:0} table{margin:0}"

    def clean_font(self, path):
        """Il carattere senza lettere unite (fi, tt, ti di Calibri) e senza spazio speciale:
        altrimenti copiando o cercando nel PDF escono simboli strani. Fatto una volta e ricordato."""
        out = self.cache.parent / "caratteri" / (Path(path).stem + ".ttf")
        if not out.exists():
            from fontTools.ttLib import TTFont
            font = TTFont(path, fontNumber=0)
            if "GSUB" in font:
                del font["GSUB"]
            for t in font["cmap"].tables:
                t.cmap.pop(0xA0, None)
            out.parent.mkdir(parents=True, exist_ok=True)
            font.save(str(out))
        return out.read_bytes()

    def add_image(self, data, ext):
        self.images += 1
        name = "img%d%s" % (self.images, ext)
        self.archive.add((data, name))
        return name


class Docx(Base):
    def __init__(self, data, font_cache):
        super().__init__(data, font_cache)
        self.theme = self._theme()
        self.styles, self.default_style = self._styles()
        self.abstract, self.nums = self._numbering()
        self.counters, self.cell = {}, []

    # ------------------------------------------------------------- parti dello zip

    def _theme(self):
        t, out = self.xml("word/theme/theme1.xml"), {}
        if t is not None:
            for kind in ("major", "minor"):
                face = t.find(".//a:%sFont/a:latin" % kind, NS)
                if face is not None:
                    for k in ("HAnsi", "Ascii", "Bidi", "EastAsia"):
                        out[kind + k] = face.get("typeface")
        return out

    def _styles(self):
        root, styles, default = self.xml("word/styles.xml"), {}, None
        if root is None:
            return {}, None
        defaults = root.find("w:docDefaults", NS)
        self.doc_ppr = defaults.find("w:pPrDefault/w:pPr", NS) if defaults is not None else None
        self.doc_rpr = defaults.find("w:rPrDefault/w:rPr", NS) if defaults is not None else None
        for s in root.findall("w:style", NS):
            sid = s.get(q("styleId"))
            styles[sid] = s
            if s.get(q("type")) == "paragraph" and s.get(q("default")) in ("1", "true"):
                default = sid
        return styles, default

    def chain(self, sid):
        out, seen = [], set()
        while sid in self.styles and sid not in seen:
            seen.add(sid)
            out.insert(0, self.styles[sid])
            sid = attr(self.styles[sid].find("w:basedOn", NS))
        return out

    def _numbering(self):
        root, abstract, nums = self.xml("word/numbering.xml"), {}, {}
        if root is None:
            return abstract, nums
        for a in root.findall("w:abstractNum", NS):
            abstract[a.get(q("abstractNumId"))] = {l.get(q("ilvl")): l for l in a.findall("w:lvl", NS)}
        for n in root.findall("w:num", NS):
            levels = dict(abstract.get(attr(n.find("w:abstractNumId", NS)), {}))
            for o in n.findall("w:lvlOverride", NS):  # un elenco può ripartire da un altro numero
                lvl = o.find("w:lvl", NS)
                if lvl is not None:
                    levels[o.get(q("ilvl"))] = lvl
                start = attr(o.find("w:startOverride", NS))
                if start and o.get(q("ilvl")) in levels:
                    levels[o.get(q("ilvl"))] = (levels[o.get(q("ilvl"))], int(start))
            nums[n.get(q("numId"))] = levels
        return abstract, nums

    # ------------------------------------------------------------- proprietà
    def rprops(self, rp, d):
        if rp is None:
            return d
        for tag, key in (("b", "b"), ("i", "i"), ("strike", "s"), ("dstrike", "s"), ("caps", "caps"), ("vanish", "hide")):
            e = rp.find(q(tag))
            if e is not None:
                d[key] = on(e)
        u = rp.find(q("u"))
        if u is not None:
            d["u"] = attr(u) not in (None, "none") or attr(u) is None
        color = attr(rp.find(q("color")))
        if color and color != "auto":
            d["color"] = "#" + color
        size = attr(rp.find(q("sz")))
        if size:
            d["size"] = int(size) / 2
        f = rp.find(q("rFonts"))
        if f is not None:
            name = attr(f, "ascii") or attr(f, "hAnsi") or self.theme.get(attr(f, "asciiTheme") or attr(f, "hAnsiTheme") or "")
            if name:
                d["font"] = name
        hl = attr(rp.find(q("highlight")))
        if hl in HIGHLIGHT:
            d["bg"] = HIGHLIGHT[hl]
        fill = attr(rp.find(q("shd")), "fill")
        if fill and fill != "auto":
            d["bg"] = "#" + fill
        va = attr(rp.find(q("vertAlign")))
        if va in ("superscript", "subscript"):
            d["va"] = va
        return d

    def pprops(self, pp, d):
        if pp is None:
            return d
        jc = attr(pp.find(q("jc")))
        if jc:
            d["align"] = {"center": "center", "right": "right", "end": "right", "both": "justify",
                          "distribute": "justify"}.get(jc, "left")
        ind = pp.find(q("ind"))
        if ind is not None:
            for key, names in (("left", ("left", "start")), ("right", ("right", "end"))):
                for n in names:
                    if attr(ind, n) is not None:
                        d[key] = twip(attr(ind, n))
            if attr(ind, "firstLine") is not None:
                d["first"] = twip(attr(ind, "firstLine"))
            if attr(ind, "hanging") is not None:
                d["first"] = -twip(attr(ind, "hanging"))
        sp = pp.find(q("spacing"))
        if sp is not None:
            for key in ("before", "after"):
                if attr(sp, key) is not None:
                    d[key] = twip(attr(sp, key))
            if attr(sp, "line") is not None:
                rule, line = attr(sp, "lineRule") or "auto", int(attr(sp, "line"))
                d["line"] = "%.2f" % (line / 240 * 1.2) if rule == "auto" else "%gpt" % (line / 20)  # ponytail: 1,2 = interlinea singola media
        if pp.find(q("contextualSpacing")) is not None:
            d["ctx"] = on(pp.find(q("contextualSpacing")))
        num = pp.find(q("numPr"))
        if num is not None:
            d["num"] = (attr(num.find(q("numId"))), attr(num.find(q("ilvl"))) or "0")
        if pp.find(q("pageBreakBefore")) is not None and on(pp.find(q("pageBreakBefore"))):
            d["break"] = True
        fill = attr(pp.find(q("shd")), "fill")
        if fill and fill != "auto":
            d["bg"] = "#" + fill
        for b in pp.findall("w:pBdr/*", NS):  # linee sopra o sotto il paragrafo, come sotto il Titolo
            if attr(b) not in (None, "nil", "none"):
                color = attr(b, "color")
                d["border-" + etree.QName(b).localname] = "%gpt solid %s;padding-%s:%gpt" % (
                    max(0.5, int(attr(b, "sz") or 4) / 8), "#" + color if color and color != "auto" else "#000",
                    etree.QName(b).localname, int(attr(b, "space") or 0))
        return d

    def para_style(self, p):
        sid = attr(p.find("w:pPr/w:pStyle", NS)) or self.default_style
        pd, rd = self.pprops(self.doc_ppr, {}), self.rprops(self.doc_rpr, {})
        for s in (self.cell[-1] if self.cell else []) + self.chain(sid):  # stile della tabella, poi del paragrafo
            self.pprops(s.find("w:pPr", NS), pd)
            self.rprops(s.find("w:rPr", NS), rd)
        direct = p.find("w:pPr", NS)
        num = self.pprops(direct, {}).get("num") or pd.get("num")
        marker, mrpr = "", None
        if num and num[0] not in (None, "0"):
            lvl = self.nums.get(num[0], {}).get(num[1])
            if lvl is not None:
                self.pprops(lvl[0].find("w:pPr", NS) if isinstance(lvl, tuple) else lvl.find("w:pPr", NS), pd)
                marker, mrpr = self.marker(num[0], num[1])
        self.pprops(direct, pd)
        return pd, rd, marker, mrpr

    def marker(self, num_id, ilvl):
        levels = self.nums[num_id]
        lvl, start = levels[ilvl] if isinstance(levels[ilvl], tuple) else (levels[ilvl], None)
        fmt = attr(lvl.find("w:numFmt", NS)) or "decimal"
        text = attr(lvl.find("w:lvlText", NS)) or ""
        rpr = lvl.find("w:rPr", NS)
        if fmt == "none":
            return "", rpr
        if fmt == "bullet":
            return BULLETS.get(text, text), rpr
        count = self.counters.setdefault(num_id, {})
        first = start or int(attr(lvl.find("w:start", NS)) or 1)
        count[ilvl] = count[ilvl] + 1 if ilvl in count else first
        for deeper in [k for k in count if int(k) > int(ilvl)]:
            del count[deeper]

        def fmt_level(m):
            k = str(int(m.group(1)) - 1)
            n = count.get(k, 1)
            other = levels.get(k)
            f = attr((other[0] if isinstance(other, tuple) else other).find("w:numFmt", NS)) if other is not None else "decimal"
            return {"lowerLetter": letter(n), "upperLetter": letter(n).upper(), "lowerRoman": roman(n),
                    "upperRoman": roman(n).upper(), "decimalZero": "%02d" % n}.get(f, str(n))
        return re.sub(r"%(\d)", fmt_level, text), rpr

    def run_css(self, d):
        css = []
        if d.get("font"):
            css.append(self.font_css(d["font"]))
        if d.get("size"):
            css.append("font-size:%gpt" % (d["size"] * (0.7 if d.get("va") else 1)))
        css.append("font-weight:%s" % ("bold" if d.get("b") else "normal"))
        css.append("font-style:%s" % ("italic" if d.get("i") else "normal"))
        deco = " ".join(k for k, on_ in (("underline", d.get("u")), ("line-through", d.get("s"))) if on_)
        if deco:
            css.append("text-decoration:" + deco)
        if d.get("color"):
            css.append("color:" + d["color"])
        if d.get("bg"):
            css.append("background-color:" + d["bg"])
        if d.get("caps"):
            css.append("text-transform:uppercase")
        if d.get("va"):
            css.append("vertical-align:%s" % ("super" if d["va"] == "superscript" else "sub"))
        return ";".join(css)

    # ------------------------------------------------------------- contenuto
    def image(self, el, rels):
        blip = el.find(".//a:blip", NS)
        rid = blip.get("{%s}embed" % NS["r"]) if blip is not None else None
        if rid is None:
            data = el.find(".//v:imagedata", NS)
            rid = data.get(REL) if data is not None else None
        target = rels.get(rid or "")
        if not target or PurePosixPath(target).suffix.lower() not in IMAGES:
            return ""
        try:
            data = self.zip.read(target)
        except KeyError:
            return ""
        ext = el.find(".//wp:extent", NS)
        self.images += 1
        name = "img%d%s" % (self.images, PurePosixPath(target).suffix.lower())
        self.archive.add((data, name))
        size = ""
        if ext is not None:
            size = ' style="width:%gpt;height:%gpt"' % (int(ext.get("cx")) / 12700, int(ext.get("cy")) / 12700)
        return '<img src="%s"%s/>' % (name, size)

    def runs(self, parent, rd, rels, out, field):
        """Testo dei run in ordine; i campi PAGINA e PAGINE diventano segnaposto."""
        for el in parent:
            tag = etree.QName(el).localname if isinstance(el.tag, str) else ""
            if tag in ("hyperlink", "ins", "smartTag", "sdt", "sdtContent", "customXml", "fldSimple", "moveTo"):
                instr = (el.get(q("instr")) or "").split()
                if tag == "fldSimple" and instr and instr[0] in ("PAGE", "NUMPAGES"):
                    out.append("{{%s}}" % instr[0])
                    continue
                self.runs(el, rd, rels, out, field)
            elif tag == "AlternateContent":
                choice = el.find("mc:Choice", NS)
                self.runs(choice if choice is not None else el, rd, rels, out, field)
            elif tag == "r":
                d = dict(rd)
                for s in self.chain(attr(el.find("w:rPr/w:rStyle", NS))):
                    self.rprops(s.find("w:rPr", NS), d)
                self.rprops(el.find("w:rPr", NS), d)
                if d.get("hide"):
                    continue
                text = []
                for c in _expand(el):
                    t = etree.QName(c).localname if isinstance(c.tag, str) else ""
                    if t == "fldChar":
                        kind = attr(c, "fldCharType")
                        if kind == "begin":
                            field[:] = ["", False]
                        elif kind == "separate" and field:
                            field[1] = True
                            if field[0].split()[:1] in (["PAGE"], ["NUMPAGES"]):
                                text.append("{{%s}}" % field[0].split()[0])
                        elif kind == "end":
                            field[:] = []
                    elif t == "instrText" and field:
                        field[0] += c.text or ""
                    elif field and (not field[1] or field[0].split()[:1] in (["PAGE"], ["NUMPAGES"])):
                        continue  # codice del campo, o il numero di pagina vecchio salvato nel file
                    elif t == "t":
                        text.append(html.escape(c.text or ""))
                    elif t == "tab":
                        text.append("&#160;" * 6)
                    elif t in ("br", "cr"):
                        text.append("\f" if attr(c, "type") == "page" else "<br/>")
                    elif t == "noBreakHyphen":
                        text.append("-")
                    elif t == "sym":
                        text.append(BULLETS.get(chr(int(attr(c, "char"), 16)), "•"))
                    elif t in ("drawing", "pict", "object"):
                        text.append(self.image(c, rels))
                        for box in c.iter(q("txbxContent")):  # testo nelle caselle: in linea
                            text.append(" ".join("".join(t.text or "" for t in p.iter(q("t"))) for p in box.iter(q("p"))))
                if text:
                    out.append('<span style="%s">%s</span>' % (self.run_css(d), "".join(text)))

    def paragraph(self, p, rels, sect=None):
        pd, rd, marker, mrpr = self.para_style(p)
        parts, field = [], []
        if marker:
            md = self.rprops(mrpr, dict(rd))
            if md.get("font", "").startswith(("Symbol", "Wingdings")):  # il pallino è già un carattere normale
                del md["font"]
            parts.append('<span style="%s">%s</span>&#160;&#160;&#160;' % (self.run_css(md), html.escape(marker)))
        self.runs(p, rd, rels, parts, field)
        body = "".join(parts)
        # Word somma lo spazio dopo e quello prima: padding, che non si fonde come i margini
        css = ["padding-top:@@T@@;padding-bottom:@@B@@;margin:0 %gpt 0 %gpt" % (pd.get("right", 0), pd.get("left", 0))]
        self.pinfo = [attr(p.find("w:pPr/w:pStyle", NS)) or self.default_style, pd.get("ctx"), pd.get("before", 0), pd.get("after", 0)]
        if pd.get("first"):
            css.append("text-indent:%gpt" % pd["first"])
        css.append("text-align:" + pd.get("align", "left"))
        if pd.get("line"):
            css.append("line-height:" + pd["line"])
        if pd.get("bg"):
            css.append("background-color:" + pd["bg"])
        css += ["%s:%s" % (k, v) for k, v in pd.items() if k.startswith("border-")]
        css.append(self.run_css(rd))  # altezza della riga vuota
        style = ";".join(css)
        chunks = body.split("\f")
        out = "\f".join('<p style="%s">%s</p>' % (style, c or "&#160;") for c in chunks)
        return ("\f" if pd.get("break") else "") + out

    def table(self, tbl, rels):
        grid = [twip(attr(g, "w")) for g in tbl.findall("w:tblGrid/w:gridCol", NS)]
        tpr = tbl.find("w:tblPr", NS)
        chain = self.chain(attr(tbl.find("w:tblPr/w:tblStyle", NS)))
        conds = {}  # formattazione speciale dello stile: riga d'intestazione, prima colonna, righe alterne
        for st in chain:
            for c in st.findall("w:tblStylePr", NS):
                conds.setdefault(c.get(q("type")), []).append(c)
        look = tbl.find("w:tblPr/w:tblLook", NS)
        bits = int(attr(look) or "4A0", 16) if look is not None else 0x4A0
        flag = lambda name, bit: (attr(look, name) in ("1", "true")) if look is not None and attr(look, name) is not None else bool(bits & bit)
        use = {"firstRow": flag("firstRow", 0x20), "lastRow": flag("lastRow", 0x40), "firstCol": flag("firstColumn", 0x80),
               "lastCol": flag("lastColumn", 0x100), "band1Horz": not flag("noHBand", 0x200), "band1Vert": not flag("noVBand", 0x400)}
        all_rows = tbl.findall("w:tr", NS)
        borders = tpr.find("w:tblBorders", NS) if tpr is not None else None
        if borders is None:
            for s in reversed(self.chain(attr(tbl.find("w:tblPr/w:tblStyle", NS)))):
                borders = s.find("w:tblPr/w:tblBorders", NS)
                if borders is not None:
                    break
        line = ""
        if borders is not None:
            b = next((e for e in borders if attr(e) not in (None, "nil", "none")), None)
            if b is not None:
                color = attr(b, "color")
                line = "border:%gpt solid %s;" % (max(0.5, int(attr(b, "sz") or 4) / 8),
                                                  "#" + color if color and color != "auto" else "#000")
        rows, spans = [], {}  # spans: colonna -> [riga, cella] per le celle unite in verticale
        for r, tr in enumerate(all_rows):
            cells, col = [], 0
            for tc in tr.findall("w:tc", NS):
                pr = tc.find("w:tcPr", NS)
                body_r = r - (1 if use["firstRow"] else 0)
                kinds = [k for k, yes in (("band1Vert", use["band1Vert"] and col % 2 == 0), ("band1Horz", use["band1Horz"] and body_r >= 0 and body_r % 2 == 0),
                                          ("firstCol", use["firstCol"] and col == 0), ("lastCol", use["lastCol"] and col + 1 >= len(grid)),
                                          ("firstRow", use["firstRow"] and r == 0), ("lastRow", use["lastRow"] and r == len(all_rows) - 1)) if yes]
                extra = [c for k in kinds for c in conds.get(k, [])]
                self.cell.append(chain + extra)
                fill = next((attr(c.find("w:tcPr/w:shd", NS), "fill") for c in reversed(extra) if c.find("w:tcPr/w:shd", NS) is not None), None)
                span = int(attr(pr.find("w:gridSpan", NS)) or 1) if pr is not None else 1
                vm = pr.find("w:vMerge", NS) if pr is not None else None
                if vm is not None and attr(vm) != "restart":
                    self.cell.pop()
                    if col in spans:
                        spans[col][1]["rows"] += 1
                    col += span
                    continue
                cell = {"span": span, "rows": 1, "w": sum(grid[col:col + span]),
                        "bg": (attr(pr.find("w:shd", NS), "fill") if pr is not None else None) or fill,
                        "va": attr(pr.find("w:vAlign", NS)) if pr is not None else None,
                        "html": self.blocks(tc, rels).replace("\f", "")}
                self.cell.pop()
                if vm is not None:
                    spans[col] = [r, cell]
                else:
                    spans.pop(col, None)
                cells.append(cell)
                col += span
            rows.append(cells)
        # come Word: il testo delle celle resta allineato al margine, il bordo sporge di poco
        out = ['<table style="border-collapse:collapse;width:%gpt;margin-left:-5.4pt">' % sum(grid)]
        for cells in rows:
            out.append("<tr>")
            for c in cells:
                css = "%spadding:0 5.4pt;width:%gpt;vertical-align:%s;" % (
                    line, max(1, c["w"] - 10.8), {"center": "middle", "bottom": "bottom"}.get(c["va"], "top"))
                if c["bg"] and c["bg"] != "auto":
                    css += "background-color:#%s;" % c["bg"]
                out.append('<td colspan="%d" rowspan="%d" style="%s">%s</td>' % (c["span"], c["rows"], css, c["html"]))
            out.append("</tr>")
        return "".join(out) + "</table>"

    def blocks(self, parent, rels, sections=None):
        """Paragrafi e tabelle; con `sections` divide il documento dove cambia la sezione."""
        out, prev = [], None

        def spaced(item):  # il paragrafo con i suoi spazi definitivi
            return item[0].replace("@@T@@", "%gpt" % item[3]).replace("@@B@@", "%gpt" % item[4])
        for el in parent:
            tag = etree.QName(el).localname if isinstance(el.tag, str) else ""
            if tag != "p" and prev:
                out[-1], prev = spaced(prev), None
            if tag == "p":
                cur = [self.paragraph(el, rels)] + self.pinfo  # html, stile, contextual, prima, dopo
                if prev and prev[1] == cur[1]:  # "non aggiungere spazio tra paragrafi dello stesso stile"
                    if prev[2]:
                        prev[4] = 0
                    if cur[2]:
                        cur[3] = 0
                if prev:
                    out[-1] = spaced(prev)
                out.append(cur[0])
                prev = cur
                sect = el.find("w:pPr/w:sectPr", NS)
                if sections is not None and sect is not None:
                    out[-1], prev = spaced(prev), None
                    sections.append(("".join(out), sect))
                    out = []
            elif tag == "tbl":
                out.append(self.table(el, rels))
            elif tag in ("sdt", "sdtContent", "customXml"):
                out.append(self.blocks(el, rels, sections))
        if prev:
            out[-1] = spaced(prev)
        if sections is not None and parent.find("w:sectPr", NS) is not None:
            sections.append(("".join(out), parent.find("w:sectPr", NS)))
            return ""
        return "".join(out)

    def part_html(self, sect, kind, first):
        """Intestazione o piè di pagina della sezione."""
        refs = {attr(r, "type"): r.get(REL) for r in sect.findall("w:%sReference" % kind, NS)}
        if not refs:
            return None  # la sezione usa quelli della precedente
        rid = refs.get("first") if first and sect.find("w:titlePg", NS) is not None and on(sect.find("w:titlePg", NS)) else refs.get("default")
        target = self.rels("word/document.xml").get(rid or "")
        root = self.xml(target) if target else None
        if root is None:
            return ""
        return self.blocks(root, self.rels(target)).replace("\f", "")

    def pdf(self):
        rels = self.rels("word/document.xml")
        body = self.xml("word/document.xml").find("w:body", NS)
        sections = []
        self.blocks(body, rels, sections)
        if not sections:
            raise ValueError("documento vuoto")
        # le sezioni "continue" non cambiano pagina: si uniscono alla successiva
        merged = []
        for text, sect in sections:
            if merged and attr(sect.find("w:type", NS)) == "continuous":
                merged[-1] = (merged[-1][0] + text, sect)
            else:
                merged.append((text, sect))
        pages, buf = [], io.BytesIO()
        heads = []
        for text, sect in merged:
            size, mar = sect.find("w:pgSz", NS), sect.find("w:pgMar", NS)
            w, h = twip(attr(size, "w"), 595.3), twip(attr(size, "h"), 841.9)
            m = {k: twip(attr(mar, k), 72) for k in ("top", "bottom", "left", "right", "header", "footer")}
            heads.append([sect, w, h, m])
            for chunk in text.split("\f"):
                pages.append([len(heads) - 1, chunk])
        css = None
        writer = fitz.DocumentWriter(buf)
        layout = []  # per ogni pagina: indice sezione, prima pagina della sezione
        stories = []
        for idx, chunk in pages:
            stories.append((idx, chunk))
        # intestazioni prima del css, così i loro caratteri finiscono nell'archivio
        parts = [(self.part_html(s, "header", True), self.part_html(s, "header", False),
                  self.part_html(s, "footer", True), self.part_html(s, "footer", False)) for s, *_ in heads]
        for i in range(1, len(parts)):
            parts[i] = tuple(parts[i - 1][k] if parts[i][k] is None else parts[i][k] for k in range(4))
        parts = [tuple(x or "" for x in pt) for pt in parts]
        css = self.css()
        seen = set()
        for idx, chunk in stories:
            _, w, h, m = heads[idx]
            story = fitz.Story("<body>%s</body>" % chunk, user_css=css, archive=self.archive)
            more = 1
            while more:
                dev = writer.begin_page(fitz.Rect(0, 0, w, h))
                more, _ = story.place(fitz.Rect(m["left"], abs(m["top"]), w - m["right"], h - abs(m["bottom"])))
                story.draw(dev)
                writer.end_page()
                layout.append((idx, idx not in seen))
                seen.add(idx)
        writer.close()
        doc = fitz.open("pdf", buf.getvalue())
        for n, (page, (idx, first)) in enumerate(zip(doc, layout)):
            _, w, h, m = heads[idx]
            hf, hd, ff, fd = parts[idx]
            # se l'intestazione è più alta del margine, si allarga (ponytail: in Word sposterebbe in giù il testo)
            top = fitz.Rect(m["left"], m["header"], w - m["right"], max(abs(m["top"]), m["header"] + 24))
            bottom = fitz.Rect(m["left"], min(h - abs(m["bottom"]), h - m["footer"] - 24), w - m["right"], h - m["footer"])
            for text, rect in (((hf if first else hd) or hd, top), ((ff if first else fd) or fd, bottom)):
                if text.strip():
                    text = text.replace("{{PAGE}}", str(n + 1)).replace("{{NUMPAGES}}", str(doc.page_count))
                    page.insert_htmlbox(rect, "<body>%s</body>" % text, css=css, archive=self.archive)
        return doc


def _expand(run):
    """Figli di un run; dei contenuti alternativi (mc:AlternateContent) si tiene la prima scelta."""
    for c in run:
        if isinstance(c.tag, str) and etree.QName(c).localname == "AlternateContent":
            choice = c.find("mc:Choice", NS)
            yield from (choice if choice is not None else [])
        else:
            yield c


# ===================================================================== colori DrawingML
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = NS["a"]
PNS = {"p": P, "a": A, "r": NS["r"]}
COLOR_TAGS = {"srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"}
PRESET = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
          "yellow": "FFFF00", "gray": "808080", "grey": "808080", "orange": "FFA500", "darkGray": "A9A9A9"}


def local(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def theme_colors(root):
    """Colori del tema: dk1, lt1, accent1... come esadecimali."""
    out = {}
    scheme = root.find(".//a:clrScheme", NS) if root is not None else None
    for c in ([] if scheme is None else scheme):
        v = c[0] if len(c) else None
        if v is not None:
            out[local(c)] = v.get("lastClr") if local(v) == "sysClr" else v.get("val")
    return out


def dml_color(el, scheme, clrmap=None):
    """Colore DrawingML con le sue variazioni (più chiaro, più scuro) -> ((r, g, b), opacità)."""
    if el is None:
        return None
    c = el if local(el) in COLOR_TAGS else next((x for x in el if local(x) in COLOR_TAGS), None)
    if c is None:
        return None
    tag, v = local(c), c.get("val")
    if tag == "srgbClr":
        rgb = v
    elif tag == "schemeClr":
        rgb = scheme.get((clrmap or {}).get(v, v)) or scheme.get({"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}.get(v, v))
    elif tag == "sysClr":
        rgb = c.get("lastClr") or ("000000" if v == "windowText" else "FFFFFF")
    elif tag == "prstClr":
        rgb = PRESET.get(v, "000000")
    elif tag == "scrgbClr":
        rgb = "%02X%02X%02X" % tuple(int(int(c.get(k, 0)) / 100000 * 255) for k in "rgb")
    else:
        rgb = None
    if not rgb or len(rgb) != 6:
        return None
    r, g, b = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    alpha = 1.0
    import colorsys
    for m in c:
        n, val = local(m), int(m.get("val", "0")) / 100000
        if n in ("lumMod", "lumOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            l = min(1, l * val) if n == "lumMod" else min(1, l + val)
            r, g, b = colorsys.hls_to_rgb(h, l, s)
        elif n == "tint":
            r, g, b = (x + (1 - x) * (1 - val) for x in (r, g, b))
        elif n == "shade":
            r, g, b = (x * val for x in (r, g, b))
        elif n == "alpha":
            alpha = val
    return (r, g, b), alpha


WINGDINGS = {0x6C: "●", 0x6E: "■", 0x71: "❑", 0x75: "◆", 0x76: "❖", 0xA7: "▪", 0xA8: "◻", 0xD8: "➢", 0xFC: "✓", 0xF0: "⇨"}


def symbol_char(ch, font):
    """I pallini scritti con Wingdings o Symbol: il carattere normale che si vede."""
    code = ord(ch[0])
    if 0xF000 <= code <= 0xF0FF:
        code -= 0xF000
    elif font not in ("Wingdings", "Symbol"):
        return BULLETS.get(ch, ch)
    if font and font.startswith("Wingdings"):
        return WINGDINGS.get(code, "•")
    return {0xB7: "•", 0x2D: "−", 0xA8: "♦", 0xAE: "→", 0xD8: "¬"}.get(code, chr(code) if 0x21 <= code < 0x7F else "•")


def hexcolor(c):
    return "#%02x%02x%02x" % tuple(int(x * 255) for x in c[0])


# ===================================================================== PowerPoint
EMU = 12700  # EMU per punto
SHAPES = {  # forme predefinite più comuni, come punti in un quadrato 0..1
    "triangle": [(.5, 0), (1, 1), (0, 1)], "rtTriangle": [(0, 0), (1, 1), (0, 1)],
    "diamond": [(.5, 0), (1, .5), (.5, 1), (0, .5)], "parallelogram": [(.25, 0), (1, 0), (.75, 1), (0, 1)],
    "trapezoid": [(.25, 0), (.75, 0), (1, 1), (0, 1)], "hexagon": [(.25, 0), (.75, 0), (1, .5), (.75, 1), (.25, 1), (0, .5)],
    "pentagon": [(.5, 0), (1, .38), (.81, 1), (.19, 1), (0, .38)], "homePlate": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1)],
    "chevron": [(0, 0), (.8, 0), (1, .5), (.8, 1), (0, 1), (.2, .5)],
    "rightArrow": [(0, .25), (.7, .25), (.7, 0), (1, .5), (.7, 1), (.7, .75), (0, .75)],
    "leftArrow": [(1, .25), (.3, .25), (.3, 0), (0, .5), (.3, 1), (.3, .75), (1, .75)],
}


class Pptx(Base):
    """Ogni diapositiva diventa una pagina: sfondo, forme, immagini, tabelle e testi."""

    def __init__(self, data, font_cache):
        super().__init__(data, font_cache)
        pres = self.xml("ppt/presentation.xml")
        size = pres.find("p:sldSz", PNS)
        self.w, self.h = int(size.get("cx")) / EMU, int(size.get("cy")) / EMU
        rels = self.rels("ppt/presentation.xml")
        self.slides = [rels[s.get(REL)] for s in pres.findall("p:sldIdLst/p:sldId", PNS)]

    def part(self, name, rel_type):
        """La parte collegata (layout di una diapositiva, master di un layout, tema di un master)."""
        p = PurePosixPath(name)
        root = self.xml(str(p.parent / "_rels" / (p.name + ".rels")))
        for r in ([] if root is None else root):
            if r.get("Type", "").endswith("/" + rel_type):
                return posixpath.normpath(str(p.parent / r.get("Target")))
        return None

    # ------------------------------------------------------------- testo
    def level_props(self, sources, lvl):
        """Proprietà del paragrafo di livello lvl, dalla più generale alla più specifica."""
        pp, rp, bullet = {}, {}, {}
        for src in sources:
            if src is None:
                continue
            el = src.find("a:lvl%dpPr" % (lvl + 1), NS) if local(src) != "pPr" else src
            if el is None:
                continue
            for k in ("marL", "indent", "algn"):
                if el.get(k) is not None:
                    pp[k] = el.get(k)
            for k in ("spcBef", "spcAft", "lnSpc"):
                x = el.find("a:%s/*" % k, NS)
                if x is not None:
                    pp[k] = (local(x), int(x.get("val")))
            for b in el:
                n = local(b)
                if n in ("buNone", "buChar", "buAutoNum"):
                    bullet.update(kind=n, char=b.get("char"), type=b.get("type"))
                elif n == "buFont":
                    bullet["font"] = b.get("typeface")
                elif n == "buSzPct":
                    bullet["size"] = int(b.get("val")) / 100000
                elif n == "buClr":
                    bullet["color"] = dml_color(b, self.scheme, self.clrmap)
                elif n == "defRPr":
                    self.run_props(b, rp)
        return pp, rp, bullet

    def run_props(self, el, d):
        if el is None:
            return d
        for k in ("sz", "b", "i", "u", "strike", "baseline"):
            if el.get(k) is not None:
                d[k] = el.get(k)
        fill = el.find("a:solidFill", NS)
        if fill is not None:
            d["color"] = dml_color(fill, self.scheme, self.clrmap)
        latin = el.find("a:latin", NS)
        if latin is not None and latin.get("typeface"):
            t = latin.get("typeface")
            d["font"] = self.major if t.startswith("+mj") else self.minor if t.startswith("+mn") else t
        return d

    def run_html(self, d, text):
        css = []
        if d.get("font"):
            css.append(self.font_css(d["font"]))
        size = int(d.get("sz", 1800)) / 100 * self.scale
        css.append("font-size:%gpt" % size)
        css.append("font-weight:%s" % ("bold" if d.get("b") in ("1", "true") else "normal"))
        css.append("font-style:%s" % ("italic" if d.get("i") in ("1", "true") else "normal"))
        if d.get("u") not in (None, "none"):
            css.append("text-decoration:underline")
        elif d.get("strike") not in (None, "noStrike"):
            css.append("text-decoration:line-through")
        if d.get("color"):
            css.append("color:" + hexcolor(d["color"]))
        if d.get("baseline") not in (None, "0"):
            css.append("vertical-align:%s" % ("super" if int(d["baseline"]) > 0 else "sub"))
        return '<span style="%s">%s</span>' % (";".join(css), text)

    def text_html(self, body, sources, num):
        """Testo di una forma; `sources` sono gli stili ereditati (master, layout, forma)."""
        out, counters = [], {}
        lst = body.find("a:lstStyle", NS)
        for p in body.findall("a:p", NS):
            ppr = p.find("a:pPr", NS)
            lvl = int(ppr.get("lvl", 0)) if ppr is not None else 0
            pp, rp, bullet = self.level_props(sources + [lst, ppr], lvl)
            runs = []
            for r in p:
                n = local(r)
                if n in ("r", "fld"):
                    d = self.run_props(r.find("a:rPr", NS), dict(rp))
                    t = r.findtext("a:t", "", NS)
                    if n == "fld" and (r.get("type") or "").startswith("slidenum"):
                        t = str(num)
                    runs.append(self.run_html(d, html.escape(t)))
                elif n == "br":
                    runs.append("<br/>")
            end = self.run_props(p.find("a:endParaRPr", NS), dict(rp))
            if not runs:
                runs.append(self.run_html(end, "&#160;"))
            marker = ""
            if runs and p.find("a:r", NS) is not None and bullet.get("kind") in ("buChar", "buAutoNum"):
                if bullet["kind"] == "buChar":
                    sym = symbol_char(bullet.get("char") or "•", bullet.get("font"))
                else:
                    counters[lvl] = counters.get(lvl, 0) + 1
                    for k in [k for k in counters if k > lvl]:
                        del counters[k]
                    n_ = counters[lvl]
                    kind = bullet.get("type") or "arabicPeriod"
                    sym = {"alphaLc": letter(n_), "alphaUc": letter(n_).upper(), "romanLc": roman(n_),
                           "romanUc": roman(n_).upper()}.get(re.match(r"[a-z]+[A-Z][a-z]", kind).group(0) if re.match(r"[a-z]+[A-Z][a-z]", kind) else "", str(n_))
                    sym += ")" if "Paren" in kind else "."
                md = dict(rp)
                md.pop("font", None)
                if bullet.get("color"):
                    md["color"] = bullet["color"]
                if bullet.get("size"):
                    md["sz"] = str(int(int(md.get("sz", 1800)) * bullet["size"]))
                marker = self.run_html(md, html.escape(sym) + "&#160;")
            css = ["margin:0 0 0 %gpt" % (int(pp.get("marL", 0)) / EMU),
                   "text-indent:%gpt" % (int(pp.get("indent", 0)) / EMU),
                   "text-align:%s" % {"ctr": "center", "r": "right", "just": "justify"}.get(pp.get("algn"), "left")]
            size = int(end.get("sz", rp.get("sz", 1800))) / 100 * self.scale
            for k, side in (("spcBef", "top"), ("spcAft", "bottom")):
                if k in pp:
                    kind, val = pp[k]
                    css.append("padding-%s:%gpt" % (side, val / 100 * self.scale if kind == "spcPts" else size * val / 100000 * 1.2))
            if "lnSpc" in pp:
                kind, val = pp["lnSpc"]
                css.append("line-height:%s" % ("%.2f" % (val / 100000 * 1.2) if kind == "spcPct" else "%gpt" % (val / 100 * self.scale)))
            out.append('<p style="%s">%s%s</p>' % (";".join(css), marker, "".join(runs)))
        return "".join(out)

    # ------------------------------------------------------------- forme
    def placeholder(self, ph, part_root):
        """La forma segnaposto corrispondente nel layout o nel master."""
        if part_root is None or ph is None:
            return None
        kind, idx = ph.get("type") or "body", ph.get("idx")
        group = lambda t: "title" if t in ("title", "ctrTitle") else t if t in ("dt", "ftr", "sldNum", "pic", "chart", "tbl") else "body"
        best = None
        for sp in part_root.iter("{%s}sp" % P):
            other = sp.find("p:nvSpPr/p:nvPr/p:ph", PNS)
            if other is None:
                continue
            if idx is not None and other.get("idx") == idx:
                return sp
            if best is None and group(other.get("type") or "body") == group(kind):
                best = sp
        return best

    def fill_of(self, sp_pr, style):
        if sp_pr is not None:
            for f in sp_pr:
                n = local(f)
                if n == "noFill":
                    return None
                if n == "solidFill":
                    return dml_color(f, self.scheme, self.clrmap)
                if n == "gradFill":  # ponytail: una sfumatura diventa il suo colore medio
                    stops = [dml_color(g, self.scheme, self.clrmap) for g in f.findall("a:gsLst/a:gs", NS)]
                    stops = [s for s in stops if s]
                    if stops:
                        return tuple(sum(s[0][i] for s in stops) / len(stops) for i in range(3)), stops[0][1]
                if n == "pattFill":  # trama fitta: da lontano si vede la media dei due colori
                    fg, bg = (dml_color(f.find("a:%sClr" % k, NS), self.scheme, self.clrmap) for k in ("fg", "bg"))
                    if fg and bg:
                        return tuple((a + b) / 2 for a, b in zip(fg[0], bg[0])), fg[1]
                    return fg or bg
                if n == "blipFill":
                    return "image", f
        ref = style.find("a:fillRef", NS) if style is not None else None
        if ref is not None and ref.get("idx") not in (None, "0"):
            return dml_color(ref, self.scheme, self.clrmap)
        return None

    def line_of(self, sp_pr, style):
        ln = sp_pr.find("a:ln", NS) if sp_pr is not None else None
        if ln is not None:
            if ln.find("a:noFill", NS) is not None:
                return None
            color = dml_color(ln.find("a:solidFill", NS), self.scheme, self.clrmap)
            if color:
                return color, int(ln.get("w", 12700)) / EMU
        ref = style.find("a:lnRef", NS) if style is not None else None
        if ref is not None and ref.get("idx") not in (None, "0"):
            color = dml_color(ref, self.scheme, self.clrmap)
            if color:
                return color, int(ln.get("w", 9525)) / EMU if ln is not None else 0.75
        return None

    def draw_geometry(self, page, sp_pr, rect, flip, fill, line):
        if fill is None and line is None:
            return
        if isinstance(fill, tuple) and fill and fill[0] == "image":
            self.picture(page, fill[1], rect, self.cur_rels)
            fill = None
        shape = page.new_shape()
        x0, y0, w, h = rect.x0, rect.y0, rect.width, rect.height
        fx, fy = flip

        def pt(u, v):  # coordinate 0..1 dentro la forma, con i ribaltamenti
            return fitz.Point(x0 + (1 - u if fx else u) * w, y0 + (1 - v if fy else v) * h)
        geom = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
        cust = sp_pr.find("a:custGeom", NS) if sp_pr is not None else None
        closed = True
        if cust is not None:
            for path in cust.findall("a:pathLst/a:path", NS):
                pw, ph_ = int(path.get("w", 0)) or 1, int(path.get("h", 0)) or 1
                cur, start = None, None
                for cmd in path:
                    n, pts = local(cmd), [pt(int(p.get("x")) / pw, int(p.get("y")) / ph_) for p in cmd.findall("a:pt", NS)]
                    if n == "moveTo":
                        cur = start = pts[0]
                    elif n == "lnTo" and cur is not None:
                        shape.draw_line(cur, pts[0])
                        cur = pts[0]
                    elif n == "cubicBezTo" and cur is not None:
                        shape.draw_bezier(cur, pts[0], pts[1], pts[2])
                        cur = pts[2]
                    elif n == "quadBezTo" and cur is not None:
                        shape.draw_bezier(cur, cur + (pts[0] - cur) * 2 / 3, pts[1] + (pts[0] - pts[1]) * 2 / 3, pts[1])
                        cur = pts[1]
                    elif n == "arcTo" and cur is not None:
                        import math
                        wr, hr = int(cmd.get("wR")) / pw * w, int(cmd.get("hR")) / ph_ * h
                        st, sw = math.radians(int(cmd.get("stAng")) / 60000), math.radians(int(cmd.get("swAng")) / 60000)
                        cx, cy = cur.x - wr * math.cos(st), cur.y - hr * math.sin(st)
                        for k in range(1, 13):
                            a = st + sw * k / 12
                            nxt = fitz.Point(cx + wr * math.cos(a), cy + hr * math.sin(a))
                            shape.draw_line(cur, nxt)
                            cur = nxt
                    elif n == "close" and cur is not None and start is not None and cur != start:
                        shape.draw_line(cur, start)
                        cur = start
                closed = path.get("fill") != "none"
        else:
            kind = geom.get("prst") if geom is not None else "rect"
            if kind in ("line", "straightConnector1", "bentConnector3", "curvedConnector3"):
                shape.draw_line(pt(0, 0), pt(1, 1))
                closed, fill = False, None
            elif kind in ("ellipse", "flowChartConnector"):
                shape.draw_oval(rect)
            elif kind == "roundRect":
                shape.draw_rect(rect, radius=0.16667 if min(w, h) else None)
            elif kind in SHAPES:
                shape.draw_polyline([pt(u, v) for u, v in SHAPES[kind]] + [pt(*SHAPES[kind][0])])
            else:  # ponytail: le altre forme predefinite diventano rettangoli
                shape.draw_rect(rect)
        shape.finish(fill=fill[0] if fill else None, fill_opacity=fill[1] if fill else 1,
                     color=line[0][0] if line else None, width=line[1] if line else 0,
                     stroke_opacity=line[0][1] if line else 1, closePath=closed, even_odd=False)
        shape.commit()

    def picture(self, page, blip_fill, rect, rels):
        blip = blip_fill.find("a:blip", NS) if blip_fill is not None else None
        target = rels.get(blip.get("{%s}embed" % NS["r"]) if blip is not None else "")
        if not target or PurePosixPath(target).suffix.lower() not in IMAGES | {".svg"}:
            return
        try:
            page.insert_image(rect, stream=self.zip.read(target), keep_proportion=False, overlay=True)
        except Exception:
            pass  # immagine che MuPDF non sa leggere: si salta

    def shapes(self, page, tree, tf, layer, num, layouts):
        """Disegna le forme di un albero (diapositiva, layout o master). tf: EMU -> punti della pagina."""
        for el in tree:
            n = local(el)
            if n in ("sp", "pic", "cxnSp", "graphicFrame", "grpSp"):
                nv = el.find("*/p:nvPr", PNS)
                ph = nv.find("p:ph", PNS) if nv is not None else None
                if ph is not None and layer != "slide":
                    continue  # i segnaposto vuoti di layout e master non si stampano
                sp_pr = el.find("p:spPr", PNS) if n != "grpSp" else el.find("p:grpSpPr", PNS)
                xfrm = el.find("p:xfrm", PNS) if n == "graphicFrame" else (sp_pr.find("a:xfrm", NS) if sp_pr is not None else None)
                inherited = [self.placeholder(ph, root) for root in layouts] if ph is not None else []
                if xfrm is None or xfrm.find("a:off", NS) is None:
                    for other in inherited:
                        x = other.find("p:spPr/a:xfrm", PNS) if other is not None else None
                        if x is not None and x.find("a:off", NS) is not None:
                            xfrm = x
                            break
                if xfrm is None or xfrm.find("a:off", NS) is None:
                    continue
                off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
                x, y, cx, cy = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
                rect = fitz.Rect(tf(x, y), tf(x + cx, y + cy))
                rect.normalize()
                flip = (xfrm.get("flipH") == "1", xfrm.get("flipV") == "1")
                if n == "grpSp":
                    ch_off, ch_ext = xfrm.find("a:chOff", NS), xfrm.find("a:chExt", NS)
                    ox, oy = int(ch_off.get("x")), int(ch_off.get("y"))
                    sx = cx / (int(ch_ext.get("cx")) or 1)
                    sy = cy / (int(ch_ext.get("cy")) or 1)
                    self.shapes(page, el, lambda a, b, tf=tf: tf(x + (a - ox) * sx, y + (b - oy) * sy), layer, num, layouts)
                    continue
                style = el.find("p:style", PNS)
                if n == "pic":
                    self.picture(page, el.find("p:blipFill", PNS), rect, self.cur_rels)
                elif n == "graphicFrame":
                    tbl = el.find(".//a:tbl", NS)
                    if tbl is not None:
                        self.table(page, tbl, rect)
                else:
                    fill = self.fill_of(sp_pr, style)
                    if fill is None:
                        for other in inherited:
                            if other is not None and self.fill_of(other.find("p:spPr", PNS), None) is not None:
                                fill = self.fill_of(other.find("p:spPr", PNS), None)
                                break
                    self.draw_geometry(page, sp_pr, rect, flip, fill, self.line_of(sp_pr, style))
                    body = el.find("p:txBody", PNS)
                    if body is not None and "".join(body.itertext()).strip():
                        kind = (ph.get("type") or "body") if ph is not None else None
                        base = self.master_styles.get("title" if kind in ("title", "ctrTitle") else "body" if kind else "other")
                        sources = [base] + [o.find("p:txBody/a:lstStyle", PNS) for o in reversed(inherited) if o is not None]
                        color = style.find("a:fontRef", NS) if style is not None else None
                        self.text(page, body, rect, sources, num, [o.find("p:txBody/a:bodyPr", PNS) for o in reversed(inherited) if o is not None],
                                  dml_color(color, self.scheme, self.clrmap) if color is not None else None)

    def text(self, page, body, rect, sources, num, bodies, color):
        pr = {}
        for b in bodies + [body.find("a:bodyPr", NS)]:
            if b is not None:
                pr.update(b.attrib)
                if any(local(c) in ("normAutofit", "spAutoFit", "noAutofit") for c in b):
                    for k in ("normAutofit", "spAutoFit", "noAutofit"):
                        pr.pop(k, None)
                for c in b:
                    pr[local(c)] = c
        ins = [int(pr.get(k, d)) / EMU for k, d in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720))]
        box = fitz.Rect(rect.x0 + ins[0], rect.y0 + ins[1], rect.x1 - ins[2], rect.y1 - ins[3])
        if box.is_empty:
            return
        self.scale = 1.0
        auto = pr.get("normAutofit")
        if auto is not None and auto.get("fontScale"):
            self.scale = int(auto.get("fontScale")) / 100000
        markup = self.text_html(body, sources, num)
        base = "color:%s" % hexcolor(color) if color else "color:%s" % ("#" + (self.scheme.get(self.clrmap.get("tx1", "dk1")) or "000000"))
        doc_html = '<body style="%s">%s</body>' % (base, markup)
        # come PowerPoint il testo non si rimpicciolisce (la riduzione salvata nel file è già applicata):
        # si misura su una pagina altissima, poi si allinea in alto, al centro o in basso
        css = self.css()
        tall = fitz.Rect(box.x0, 0, box.x1, 20000)
        spare, _ = fitz.open().new_page(width=page.rect.width, height=20000).insert_htmlbox(
            tall, doc_html, css=css, archive=self.archive, scale_low=1)
        used = 20000 - spare if spare >= 0 else box.height
        anchor = pr.get("anchor", "t")
        y0 = box.y0 + {"ctr": (box.height - used) / 2, "b": box.height - used}.get(anchor, 0)
        page.insert_htmlbox(fitz.Rect(box.x0, y0, box.x1, y0 + used + 2), doc_html, css=css, archive=self.archive, scale_low=1)

    def table(self, page, tbl, rect):
        """Tabelle nelle diapositive: righe e colonne con i loro colori; senza colori, stile classico."""
        widths = [int(g.get("w")) / EMU for g in tbl.findall("a:tblGrid/a:gridCol", NS)]
        tpr = tbl.find("a:tblPr", NS)
        first = tpr is not None and tpr.get("firstRow") == "1"
        band = tpr is not None and tpr.get("bandRow") == "1"
        accent = "#" + (self.scheme.get("accent1") or "4472C4")
        rows = []
        for r, tr in enumerate(tbl.findall("a:tr", NS)):
            cells, col = [], 0
            for tc in tr.findall("a:tc", NS):
                if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
                    col += 1
                    continue
                span = int(tc.get("gridSpan", 1))
                rspan = int(tc.get("rowSpan", 1))
                tcpr = tc.find("a:tcPr", NS)
                fill = self.fill_of(tcpr, None) if tcpr is not None else None
                bg = hexcolor(fill) if fill and fill[0] != "image" else (accent if first and r == 0 else ("#dae3f3" if band and r % 2 else "#eef2f9") if tpr is not None and tpr.find("a:tableStyleId", NS) is not None else None)
                color = "#ffffff" if first and r == 0 and not fill else None
                body = tc.find("a:txBody", NS)
                inner = self.text_html(body, [self.master_styles.get("other")], 0) if body is not None else ""
                css = "border:0.75pt solid #ffffff;padding:3.6pt 7.2pt;width:%gpt;%s%s" % (
                    sum(widths[col:col + span]) - 14.4, "background-color:%s;" % bg if bg else "",
                    "color:%s;font-weight:bold;" % color if color else "")
                cells.append('<td colspan="%d" rowspan="%d" style="%s">%s</td>' % (span, rspan, css, inner))
                col += span
            rows.append("<tr>%s</tr>" % "".join(cells))
        markup = '<body><table style="border-collapse:collapse;width:%gpt">%s</table></body>' % (sum(widths), "".join(rows))
        page.insert_htmlbox(fitz.Rect(rect.x0, rect.y0, rect.x0 + max(rect.width, sum(widths)), page.rect.height), markup,
                            css=self.css(), archive=self.archive)

    def background(self, page, roots):
        for root in roots:
            bg = root.find("p:cSld/p:bg", PNS) if root is not None else None
            if bg is None:
                continue
            pr = bg.find("p:bgPr", PNS)
            fill = self.fill_of(pr, None) if pr is not None else dml_color(bg.find("p:bgRef", PNS), self.scheme, self.clrmap)
            if fill:
                self.draw_geometry(page, None, page.rect, (False, False), fill, None)
            return

    def pdf(self):
        doc = fitz.open()
        for num, slide in enumerate(self.slides, 1):
            root = self.xml(slide)
            if root is None or root.get("show") == "0":
                continue  # come PowerPoint: le diapositive nascoste non si stampano
            layout = self.part(slide, "slideLayout")
            master = self.part(layout, "slideMaster") if layout else None
            lroot, mroot = self.xml(layout) if layout else None, self.xml(master) if master else None
            theme = self.xml(self.part(master, "theme")) if master else None
            self.scheme = theme_colors(theme)
            self.major = self.minor = "Arial"
            if theme is not None:
                major, minor = theme.find(".//a:majorFont/a:latin", NS), theme.find(".//a:minorFont/a:latin", NS)
                self.major = major.get("typeface") if major is not None else "Arial"
                self.minor = minor.get("typeface") if minor is not None else "Arial"
            cmap = mroot.find("p:clrMap", PNS) if mroot is not None else None
            self.clrmap = dict(cmap.attrib) if cmap is not None else {}
            tx = mroot.find("p:txStyles", PNS) if mroot is not None else None
            self.master_styles = {"title": tx.find("p:titleStyle", PNS), "body": tx.find("p:bodyStyle", PNS),
                                  "other": tx.find("p:otherStyle", PNS)} if tx is not None else {}
            self.scale = 1.0
            page = doc.new_page(width=self.w, height=self.h)
            self.background(page, [root, lroot, mroot])
            tf = lambda a, b: fitz.Point(a / EMU, b / EMU)
            show = lambda r: r is None or r.get("showMasterSp") != "0"
            if mroot is not None and show(root) and show(lroot):
                self.cur_rels = self.rels(master)
                self.shapes(page, mroot.find("p:cSld/p:spTree", PNS), tf, "master", num, [])
            if lroot is not None and show(root):
                self.cur_rels = self.rels(layout)
                self.shapes(page, lroot.find("p:cSld/p:spTree", PNS), tf, "layout", num, [])
            self.cur_rels = self.rels(slide)
            self.shapes(page, root.find("p:cSld/p:spTree", PNS), tf, "slide", num, [lroot, mroot])
        if not doc.page_count:
            raise ValueError("presentazione vuota")
        return doc


# ===================================================================== Excel
X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
XNS = {"x": X, "r": NS["r"]}
BUILTIN = {0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
           12: "# ?/?", 13: "# ??/??", 14: "dd/mm/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
           19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "dd/mm/yyyy h:mm", 37: "#,##0 ;(#,##0)",
           38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
           44: '_-* #,##0.00 "€"_-;-* #,##0.00 "€"_-;_-* "-"?? "€"_-;_-@_-', 45: "mm:ss", 46: "[h]:mm:ss",
           47: "mm:ss.0", 48: "##0.0E+0", 49: "@"}
MONTHS = ["gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto", "settembre", "ottobre",
          "novembre", "dicembre"]
DAYS = ["lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica"]
INDEXED = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF"] * 2 + [
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC",
    "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000",
    "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF",
    "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300",
    "993300", "993366", "333399", "333333"]
BORDERS = {"thin": "0.5pt solid", "hair": "0.25pt solid", "medium": "1pt solid", "thick": "1.5pt solid",
           "double": "1.5pt double", "dashed": "0.5pt dashed", "dotted": "0.5pt dotted", "mediumDashed": "1pt dashed",
           "dashDot": "0.5pt dashed", "mediumDashDot": "1pt dashed", "dashDotDot": "0.5pt dotted", "slantDashDot": "1pt dashed"}


def col_index(ref):
    """'BC12' -> (54, 11): colonna e riga contate da 0."""
    m = re.match(r"\$?([A-Z]+)\$?(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col - 1, int(m.group(2)) - 1


def italian(n, decimals, thousands):
    """Numero con la virgola per i decimali e il punto per le migliaia, come Excel in italiano."""
    s = "%.*f" % (decimals, abs(n))
    whole, _, frac = s.partition(".")
    if thousands:
        whole = "{:,}".format(int(whole)).replace(",", ".")
    return ("-" if n < 0 and float(s) else "") + whole + ("," + frac if frac else "")


def general(v):
    if float(v).is_integer() and abs(v) < 1e11:
        return str(int(v))
    if abs(v) >= 1e11 or abs(v) < 1e-9:
        return ("%.5E" % v).replace(".", ",")
    s = ("%.10g" % v)
    return s.replace(".", ",")


def format_value(v, code, date1904=False):
    """Un numero scritto come lo mostra Excel con quel formato."""
    import datetime
    if code in (None, "General", "@") or not code:
        return general(v)
    sections = code.split(";")
    part = sections[0]
    if v < 0 and len(sections) > 1 and sections[1]:
        part, v = sections[1], -v
    elif v == 0 and len(sections) > 2 and sections[2]:
        part = sections[2]
    part = re.sub(r"\[\$([^\]-]*)[^\]]*\]", r'"\1"', part)  # [$€-410] -> "€"
    part = re.sub(r"\[(Red|Black|Blue|Green|Cyan|Magenta|Yellow|White|Color\s*\d+|[<>=][^\]]*)\]", "", part, flags=re.I)
    part = re.sub(r"_.", " ", part).replace("\\", "")
    part = re.sub(r"\*.", "", part)
    bare = re.sub(r'"[^"]*"', "", part)
    if re.search(r"[dyhs]|(?<![#0])m", bare, re.I) and not re.search(r"[#0]", bare):
        base = datetime.datetime(1904, 1, 1) if date1904 else datetime.datetime(1899, 12, 30)
        t = base + datetime.timedelta(days=v)
        tokens = re.findall(r'"[^"]*"|\[h+\]|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM/PM|A/P|\.0+|.', part, re.I)
        out, ampm = [], any(x.upper() in ("AM/PM", "A/P") for x in tokens)
        for i, tok in enumerate(tokens):
            low = tok.lower()
            prev = next((x.lower() for x in reversed(tokens[:i]) if re.match(r"[a-z]", x, re.I)), "")
            nxt = next((x.lower() for x in tokens[i + 1:] if re.match(r"[a-z]", x, re.I)), "")
            minute = low in ("m", "mm") and (prev.startswith("h") or nxt.startswith("s"))
            if tok.startswith('"'):
                out.append(tok[1:-1])
            elif low.startswith("[h"):
                out.append(str(int(v * 24)))
            elif low == "yyyy":
                out.append("%04d" % t.year)
            elif low == "yy":
                out.append("%02d" % (t.year % 100))
            elif low == "mmmmm":
                out.append(MONTHS[t.month - 1][0].upper())
            elif low == "mmmm":
                out.append(MONTHS[t.month - 1])
            elif low == "mmm":
                out.append(MONTHS[t.month - 1][:3])
            elif low in ("mm", "m"):
                val = t.minute if minute else t.month
                out.append("%02d" % val if low == "mm" else str(val))
            elif low == "dddd":
                out.append(DAYS[t.weekday()])
            elif low == "ddd":
                out.append(DAYS[t.weekday()][:3])
            elif low in ("dd", "d"):
                out.append("%02d" % t.day if low == "dd" else str(t.day))
            elif low in ("hh", "h"):
                hour = t.hour % 12 or 12 if ampm else t.hour
                out.append("%02d" % hour if low == "hh" else str(hour))
            elif low in ("ss", "s"):
                out.append("%02d" % t.second if low == "ss" else str(t.second))
            elif low in ("am/pm", "a/p"):
                out.append("AM" if t.hour < 12 else "PM")
            elif low.startswith(".0"):
                out.append("," + ("%06d" % t.microsecond)[:len(tok) - 1])
            else:
                out.append(tok)
        return "".join(out)
    m = re.search(r"[#0?][#0?,. ]*(%|E[+-]0+)?", bare)
    if not m:
        return part.replace('"', "")
    num = m.group(0).rstrip(" ")
    percent = "%" in part
    value = v * 100 if percent else v
    if "E" in num.upper():
        dec = len(re.search(r"\.([0#]*)", num).group(1)) if "." in num else 0
        return ("%.*E" % (dec, value)).replace(".", ",")
    dec = len(re.search(r"\.([0#?]*)", num).group(1)) if "." in num else 0
    scale_k = len(re.search(r",*$", num.split(".")[0]).group(0)) if not re.search(r"[0#],[0#]", num) else 0
    value /= 1000 ** scale_k
    text = italian(value, dec, bool(re.search(r"[0#],[0#]", num)))
    # le cifre "#" opzionali dopo la virgola non mostrano gli zeri finali
    opt = len(re.search(r"\.[0?]*(#*)", num).group(1)) if "." in num else 0
    if opt and "," in text:
        text = re.sub(",?0{1,%d}$" % opt, "", text) if text.endswith("0") else text
    start, end = part.find(num) if num in part else 0, 0
    pieces = re.split(re.escape(num), part, maxsplit=1) if num in part else ["", ""]
    lit = lambda s: re.sub(r'"([^"]*)"', r"\1", s).replace("%", "")
    return (lit(pieces[0]) + text + lit(pieces[1]) + ("%" if percent else "")).strip()


class Xlsx(Base):
    """Ogni foglio diventa una o più pagine, come la stampa di Excel."""

    def __init__(self, data, font_cache):
        super().__init__(data, font_cache)
        self.scheme = theme_colors(self.xml("xl/theme/theme1.xml"))
        order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
        self.theme_list = [self.scheme.get(k) for k in order]
        sst = self.xml("xl/sharedStrings.xml")
        self.strings = ["".join(t.text or "" for t in si.iter("{%s}t" % X) if local(t.getparent()) != "rPh")
                        for si in (sst.findall("x:si", XNS) if sst is not None else [])]
        self._styles()
        wb = self.xml("xl/workbook.xml")
        pr = wb.find("x:workbookPr", XNS)
        self.date1904 = pr is not None and pr.get("date1904") in ("1", "true")
        rels = self.rels("xl/workbook.xml")
        self.sheets = [(s.get("name"), rels.get(s.get(REL)), s.get("state")) for s in wb.findall("x:sheets/x:sheet", XNS)]
        self.print_areas = {}
        for d in wb.findall("x:definedNames/x:definedName", XNS):
            if d.get("name") == "_xlnm.Print_Area" and d.get("localSheetId") is not None and d.text:
                refs = re.findall(r"\$?([A-Z]+\$?\d+):\$?([A-Z]+\$?\d+)", d.text.split(",")[0])
                if refs:
                    self.print_areas[int(d.get("localSheetId"))] = refs[0]

    def color(self, el):
        if el is None or el.get("auto") in ("1", "true"):
            return None
        if el.get("rgb"):
            rgb = el.get("rgb")[-6:]
        elif el.get("theme") is not None and int(el.get("theme")) < len(self.theme_list):
            rgb = self.theme_list[int(el.get("theme"))]
        elif el.get("indexed") is not None and int(el.get("indexed")) < len(INDEXED):
            rgb = INDEXED[int(el.get("indexed"))]
        else:
            return None
        if not rgb:
            return None
        tint = float(el.get("tint", 0))
        if tint:
            import colorsys
            h, l, s = colorsys.rgb_to_hls(*(int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4)))
            l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
            rgb = "%02X%02X%02X" % tuple(int(x * 255) for x in colorsys.hls_to_rgb(h, l, s))
        return "#" + rgb

    def _styles(self):
        st = self.xml("xl/styles.xml")
        f = lambda path: st.findall(path, XNS) if st is not None else []
        self.formats = {int(n.get("numFmtId")): n.get("formatCode") for n in f("x:numFmts/x:numFmt")}
        self.fonts_x = []
        for font in f("x:fonts/x:font"):
            d = {}
            for c in font:
                n, v = local(c), c.get("val")
                if n in ("b", "i", "strike"):
                    d[n] = v not in ("0", "false")
                elif n == "u":
                    d["u"] = v != "none"
                elif n == "sz":
                    d["sz"] = float(v)
                elif n == "name":
                    d["name"] = v
                elif n == "color":
                    d["color"] = self.color(c)
                elif n == "vertAlign":
                    d["va"] = v
            self.fonts_x.append(d)
        self.fills = []
        for fill in f("x:fills/x:fill"):
            p = fill.find("x:patternFill", XNS)
            g = fill.find("x:gradientFill/x:stop/x:color", XNS)
            if p is not None and p.get("patternType") not in (None, "none"):
                self.fills.append(self.color(p.find("x:fgColor", XNS)) or self.color(p.find("x:bgColor", XNS)))
            else:
                self.fills.append(self.color(g) if g is not None else None)
        self.borders = []
        for b in f("x:borders/x:border"):
            d = {}
            for side in ("left", "right", "top", "bottom"):
                e = b.find("x:%s" % side, XNS)
                if e is not None and e.get("style") in BORDERS:
                    d[side] = "%s %s" % (BORDERS[e.get("style")], self.color(e.find("x:color", XNS)) or "#000000")
            self.borders.append(d)
        self.xfs = []
        for xf in f("x:cellXfs/x:xf"):
            al = xf.find("x:alignment", XNS)
            self.xfs.append({"num": int(xf.get("numFmtId", 0)), "font": int(xf.get("fontId", 0)),
                             "fill": int(xf.get("fillId", 0)), "border": int(xf.get("borderId", 0)),
                             "h": al.get("horizontal") if al is not None else None,
                             "v": al.get("vertical") if al is not None else None,
                             "wrap": al is not None and al.get("wrapText") in ("1", "true"),
                             "indent": int(al.get("indent", 0)) if al is not None else 0})
        default = self.fonts_x[0] if self.fonts_x else {}
        self.base_font, self.base_size = default.get("name", "Calibri"), default.get("sz", 11)

    def cell_text(self, c):
        """Testo mostrato nella cella e se è un numero (per l'allineamento)."""
        t, v = c.get("t"), c.findtext("x:v", None, XNS)
        xf = self.xfs[int(c.get("s", 0))] if self.xfs and int(c.get("s", 0)) < len(self.xfs) else {"num": 0}
        if t == "s" and v is not None:
            return self.strings[int(v)] if int(v) < len(self.strings) else "", "text"
        if t == "inlineStr":
            return "".join(x.text or "" for x in c.iter("{%s}t" % X)), "text"
        if t in ("str", "e"):
            return v or "", "text" if t == "str" else "center"
        if t == "b":
            return ("VERO" if v == "1" else "FALSO"), "center"
        if v is None:
            return "", "text"
        try:
            num = float(v)
        except ValueError:
            return v, "text"
        code = self.formats.get(xf["num"], BUILTIN.get(xf["num"], "General"))
        try:
            return format_value(num, code, self.date1904), "number"
        except Exception:
            return general(num), "number"

    def sheet_html(self, root, area):
        fmt = root.find("x:sheetFormatPr", XNS)
        default_w = float(fmt.get("defaultColWidth") or (float(fmt.get("baseColWidth", 8)) + 0.71)) if fmt is not None else 8.43
        default_h = float(fmt.get("defaultRowHeight", 15)) if fmt is not None else 15
        widths, hidden_cols = {}, set()
        for col in root.findall("x:cols/x:col", XNS):
            for i in range(int(col.get("min")) - 1, int(col.get("max"))):
                if col.get("hidden") in ("1", "true"):
                    hidden_cols.add(i)
                widths[i] = float(col.get("width", default_w))
        cells, heights, hidden_rows = {}, {}, set()
        for row in root.findall("x:sheetData/x:row", XNS):
            r = int(row.get("r")) - 1
            if row.get("hidden") in ("1", "true"):
                hidden_rows.add(r)
            if row.get("ht"):
                heights[r] = float(row.get("ht"))
            for k, c in enumerate(row.findall("x:c", XNS)):
                col, rr = col_index(c.get("r")) if c.get("r") else (k, r)
                text, kind = self.cell_text(c)
                xf = self.xfs[int(c.get("s", 0))] if int(c.get("s", 0)) < len(self.xfs) else {}
                if text or (xf and (self.fills[xf["fill"]] if xf["fill"] < len(self.fills) else None)) or \
                        (xf and xf["border"] < len(self.borders) and self.borders[xf["border"]]):
                    cells[rr, col] = (text, kind, xf)
        merges = {}
        for m in root.findall("x:mergeCells/x:mergeCell", XNS):
            a, b = m.get("ref").split(":") if ":" in m.get("ref") else (m.get("ref"),) * 2
            (c0, r0), (c1, r1) = col_index(a), col_index(b)
            merges[r0, c0] = (r1 - r0 + 1, c1 - c0 + 1)
        covered = {(r, c) for (r0, c0), (rs, cs) in merges.items() for r in range(r0, r0 + rs) for c in range(c0, c0 + cs)} - set(merges)
        if not cells:
            return None
        if area:
            (c0, r0), (c1, r1) = col_index(area[0]), col_index(area[1])
        else:
            r0, c0 = 0, 0
            r1 = max(r + merges.get((r, c), (1, 1))[0] - 1 for r, c in cells)
            c1 = max(c + merges.get((r, c), (1, 1))[1] - 1 for r, c in cells)
        grid = root.find("x:printOptions", XNS)
        gridlines = grid is not None and grid.get("gridLines") in ("1", "true")
        cols = [c for c in range(c0, c1 + 1) if c not in hidden_cols]
        col_pt = {c: (widths.get(c, default_w) * 7 + 5) * 0.75 for c in cols}  # larghezza Excel -> punti
        def build(cols):  # tabella HTML con solo queste colonne
            used = set()
            rows_html = []
            for r in range(r0, r1 + 1):
                if r in hidden_rows:
                    continue
                tds = []
                for i, c in enumerate(cols):
                    if (r, c) in covered or (r, c) in used:
                        continue
                    text, kind, xf = cells.get((r, c), ("", "text", self.xfs[0] if self.xfs else {}))
                    rs, cs = merges.get((r, c), (1, 1))
                    font = self.fonts_x[xf.get("font", 0)] if xf.get("font", 0) < len(self.fonts_x) else {}
                    size = font.get("sz", self.base_size)
                    css = [self.font_css(font.get("name", self.base_font)), "font-size:%gpt" % size,
                           "font-weight:%s" % ("bold" if font.get("b") else "normal"),
                           "font-style:%s" % ("italic" if font.get("i") else "normal")]
                    if font.get("u") or font.get("strike"):
                        css.append("text-decoration:%s" % ("underline" if font.get("u") else "line-through"))
                    if font.get("color"):
                        css.append("color:" + font["color"])
                    fill = self.fills[xf["fill"]] if xf.get("fill", 0) < len(self.fills) else None
                    if fill:
                        css.append("background-color:" + fill)
                    bd = self.borders[xf["border"]] if xf.get("border", 0) < len(self.borders) else {}
                    for side in ("left", "right", "top", "bottom"):
                        if side in bd:
                            css.append("border-%s:%s" % (side, bd[side]))
                        elif gridlines:
                            css.append("border-%s:0.25pt solid #c0c0c0" % side)
                    h = xf.get("h") or {"number": "right", "center": "center"}.get(kind, "left")
                    css.append("text-align:%s" % {"centerContinuous": "center", "fill": "left", "distributed": "justify",
                                                  "general": {"number": "right", "center": "center"}.get(kind, "left")}.get(h, h))
                    css.append("vertical-align:%s" % {"center": "middle", "top": "top"}.get(xf.get("v"), "bottom"))
                    if xf.get("indent"):
                        css.append("padding-left:%gpt" % (xf["indent"] * 9))
                    # come Excel, un testo lungo invade le celle vuote accanto, se non va a capo
                    width = sum(col_pt[x] for x in cols[i:i + cs])
                    if text and not xf.get("wrap") and kind == "text" and (r, c) not in merges:
                        need = fitz.get_text_length(text, fontname="helv", fontsize=size) + 4
                        while width < need and i + cs < len(cols):
                            nxt = cols[i + cs]
                            if (r, nxt) in cells and cells[r, nxt][0] or (r, nxt) in merges or (r, nxt) in covered:
                                break
                            used.add((r, nxt))
                            width += col_pt[nxt]
                            cs += 1
                    if not xf.get("wrap"):
                        css.append("white-space:nowrap")
                        text_html = html.escape(text)
                    else:
                        text_html = html.escape(text).replace("\n", "<br/>")
                    css.append("padding:0 2pt;width:%gpt;height:%gpt;overflow:hidden" % (max(1, width - 4), heights.get(r, default_h)))
                    tds.append('<td colspan="%d" rowspan="%d" style="%s">%s</td>' % (cs, rs, ";".join(css), text_html or "&#160;"))
                rows_html.append("<tr>%s</tr>" % "".join(tds))
            total = sum(col_pt.values())
            return '<table style="border-collapse:collapse;width:%gpt">%s</table>' % (total, "".join(rows_html)), total

        return build, cols, col_pt

    def pdf(self):
        doc = fitz.open()
        for idx, (name, part, state) in enumerate(self.sheets):
            if state in ("hidden", "veryHidden") or not part:
                continue
            root = self.xml(part)
            if root is None or local(root) != "worksheet":
                continue  # i fogli grafico non si stampano (ponytail)
            made = self.sheet_html(root, self.print_areas.get(idx))
            if not made:
                continue
            build, cols, col_pt = made
            width = sum(col_pt.values())
            setup = root.find("x:pageSetup", XNS)
            margins = root.find("x:pageMargins", XNS)
            m = [float(margins.get(k, d)) * 72 if margins is not None else d * 72
                 for k, d in (("left", 0.7), ("top", 0.75), ("right", 0.7), ("bottom", 0.75))]
            paper = setup.get("paperSize", "9") if setup is not None else "9"
            pw, ph = (612, 792) if paper == "1" else (595.3, 841.9)
            land = setup is not None and setup.get("orientation") == "landscape"
            if setup is None or setup.get("orientation") is None:
                land = width > pw - m[0] - m[2] and width <= ph - m[0] - m[2] * 1.5  # va meglio in orizzontale
            if land:
                pw, ph = ph, pw
            fit = root.find("x:sheetPr/x:pageSetUpPr", XNS)
            fit = fit is not None and fit.get("fitToPage") in ("1", "true")
            scale = int(setup.get("scale", 100)) / 100 if setup is not None and setup.get("scale") else 1
            avail = pw - m[0] - m[2]
            if fit:  # "adatta alla pagina": si riduce
                scale = min(scale, avail / width)
            # come Excel, le colonne che non stanno nella pagina vanno su altre pagine: prima in giù, poi a destra
            groups, cur, used_w = [], [], 0
            for c in cols:
                if cur and used_w + col_pt[c] > avail / scale:
                    groups.append(cur)
                    cur, used_w = [], 0
                cur.append(c)
                used_w += col_pt[c]
            groups.append(cur)
            vw, vh = pw / scale, ph / scale  # pagina "virtuale" grande, poi rimpicciolita
            buf = io.BytesIO()
            writer = fitz.DocumentWriter(buf)
            for group in groups:
                table, _ = build(group)
                story = fitz.Story("<body>%s</body>" % table, user_css=self.css(), archive=self.archive)
                more = 1
                while more:
                    dev = writer.begin_page(fitz.Rect(0, 0, vw, vh))
                    more, _ = story.place(fitz.Rect(m[0] / scale, m[1] / scale, vw - m[2] / scale, vh - m[3] / scale))
                    story.draw(dev)
                    writer.end_page()
            writer.close()
            src = fitz.open("pdf", buf.getvalue())
            for page in src:
                doc.new_page(width=pw, height=ph).show_pdf_page(fitz.Rect(0, 0, pw, ph), src, page.number)
        if not doc.page_count:
            raise ValueError("cartella di lavoro vuota")
        return doc


def docx_to_pdf(data, font_cache):
    """Byte di un file Word -> documento PDF di MuPDF."""
    return Docx(data, Path(font_cache)).pdf()


def to_pdf(data, suffix, font_cache):
    """Byte di un file Office -> documento PDF di MuPDF, secondo l'estensione."""
    kind = {".docx": Docx, ".docm": Docx, ".dotx": Docx, ".dotm": Docx,
            ".pptx": Pptx, ".pptm": Pptx, ".ppsx": Pptx, ".potx": Pptx,
            ".xlsx": Xlsx, ".xlsm": Xlsx, ".xltx": Xlsx, ".xltm": Xlsx}[suffix.lower()]
    return kind(data, Path(font_cache)).pdf()


if __name__ == "__main__":  # prova: python office.py file.docx -> file.pdf accanto
    import sys
    src = Path(sys.argv[1])
    to_pdf(src.read_bytes(), src.suffix, Path(os.environ.get("TEMP", ".")) / "pdfsam_fonts.json").save(src.with_suffix(".pdf"))
    print("ok", src.with_suffix(".pdf"))
