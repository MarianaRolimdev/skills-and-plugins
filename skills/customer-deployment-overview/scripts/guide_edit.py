"""Surgical, byte-preserving Word (OOXML) editing helpers for the customer deployment guide.

Why: merge-customer-guide.ps1 appends/merges chapters but cannot restructure existing tables or fill placeholders in
place. This module splits <w:body> into top-level children with exact byte offsets, so only the children you replace
are rewritten (everything else stays byte-identical), and it generates formatted tables and hyperlinks.

No customer data lives here. Usage pattern (see references/automation.md, "Surgical fill of an existing guide"):

    d = GuideDoc(path)                       # read-only snapshot of the package
    links = Links(
        d.parts["word/_rels/document.xml.rels"].decode("utf-8"),
        work_item_url_template="https://dev.azure.com/example/_workitems/edit/{number}",
        pull_request_url_template="https://github.com/{repository}/pull/{number}",
    )
    repl = {index: new_xml_or_list_of_xml}   # child index -> replacement ("" removes the child)
    xml = d.replace(repl)
    d.save(xml, out_path, {"word/_rels/document.xml.rels": links.finish().encode("utf-8")})

Cell markup accepted by deployment_table(): plain text, "\\n" = line break, {wi:N} = work-item link,
{pr:KEY:N} = "#N" pull-request link, {prl:KEY:N:BRANCH} = "#N -> BRANCH" link (arrow U+2192),
and {url:https://...} = URL link.
KEY is looked up in REPOS (customer key -> owner/repository); pass your own mapping via set_repos().
The templates above are examples. Supply verified HTTPS templates for the actual organization before creating links.
"""
import re
import sys
import zipfile
import xml.parsers.expat as expat
from urllib.parse import quote, urlsplit

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REPOS = {}


def set_repos(mapping):
    REPOS.clear()
    REPOS.update(mapping)


# ------------------------------------------------------------------ text helpers
def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def unesc(s):
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


TR_RE = re.compile(r"<w:tr[ >].*?</w:tr>", re.S)
TC_RE = re.compile(r"<w:tc>.*?</w:tc>", re.S)
P_RE = re.compile(r"<w:p[ >].*?</w:p>|<w:p/>", re.S)


def para_text(p):
    out = []
    for m in re.finditer(r"<w:t(?: [^>]*)?>(.*?)</w:t>|<w:br[^>]*/>|<w:tab/>", p, re.S):
        s = m.group(0)
        out.append(unesc(m.group(1)) if s.startswith("<w:t") else ("\n" if s.startswith("<w:br") else "\t"))
    return "".join(out)


def rows(tbl):
    return [(m.start(), m.end()) for m in TR_RE.finditer(tbl)]


def cells(tr):
    return [(m.start(), m.end()) for m in TC_RE.finditer(tr)]


def paras(tc):
    return [(m.start(), m.end()) for m in P_RE.finditer(tc)]


def describe(tbl, maxlen=110):
    """Readable 'R00 C0 P0 | text' listing of a table (use it to locate the cell/paragraph to edit)."""
    res = []
    for ri, (rs, re_) in enumerate(rows(tbl)):
        tr = tbl[rs:re_]
        for ci, (cs, ce) in enumerate(cells(tr)):
            tc = tr[cs:ce]
            for pi, (ps, pe) in enumerate(paras(tc)):
                res.append("R%02d C%d P%d | %s" % (ri, ci, pi, para_text(tc[ps:pe]).replace("\n", " / ")[:maxlen]))
    return res


def p_open(p):
    m = re.match(r"<w:p(?: [^>]*)?>", p)
    return m.group(0) if m else "<w:p>"


def ppr(p):
    m = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
    return m.group(0) if m else ""


def first_run_rpr(p):
    m = re.search(r"<w:r(?: [^>]*)?>\s*(<w:rPr>.*?</w:rPr>)", p, re.S)
    return m.group(1) if m else ""


# ------------------------------------------------------------------ package / body children
class GuideDoc:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.infos = z.infolist()
        self.parts = {i.filename: z.read(i.filename) for i in self.infos}
        z.close()
        self.xml = self.parts["word/document.xml"]
        self.children = self._scan()

    def _scan(self):
        data = self.xml
        stack, out = [], []
        p = expat.ParserCreate(namespace_separator=" ")

        def tag_end(s):
            """Index just after the '>' that closes the start tag beginning at s (quote-aware)."""
            quote, i = None, s
            while True:
                ch = data[i:i + 1]
                if quote:
                    if ch == quote:
                        quote = None
                elif ch in (b'"', b"'"):
                    quote = ch
                elif ch == b">":
                    return i + 1
                i += 1

        def start(name, attrs):
            stack.append((name, p.CurrentByteIndex))

        def end(name):
            idx = p.CurrentByteIndex
            n, s = stack.pop()
            if len(stack) == 2 and stack[1][0] == W_NS + " body":
                te = tag_end(s)
                if data[te - 2:te - 1] == b"/":      # self-closing element, e.g. <w:p .../>
                    e = te
                else:                                  # find the '>' of the matching end tag
                    e = data.index(b">", idx) + 1
                out.append({"tag": n.split(" ")[1], "start": s, "end": e})

        p.StartElementHandler = start
        p.EndElementHandler = end
        p.Parse(data, True)
        return out

    def text(self, i):
        c = self.children[i]
        return self.xml[c["start"]:c["end"]].decode("utf-8")

    def outline(self, width=70):
        for i, c in enumerate(self.children):
            print(i, c["tag"], re.sub(r"<[^>]+>", "", self.text(i))[:width].replace("\n", " "))

    def replace(self, repl):
        """repl: {child index: str | list[str]}; returns new document.xml bytes. Untouched children stay byte-identical."""
        events = []
        for k, v in repl.items():
            c = self.children[k]
            nb = v.encode("utf-8") if isinstance(v, str) else b"".join(x.encode("utf-8") for x in v)
            events.append((c["start"], c["end"], nb))
        events.sort()
        out, pos = [], 0
        for s, e, nb in events:
            out.append(self.xml[pos:s])
            out.append(nb)
            pos = e
        out.append(self.xml[pos:])
        return b"".join(out)

    def save(self, newxml, outpath, extra_parts=None):
        extra_parts = extra_parts or {}
        zout = zipfile.ZipFile(outpath, "w", zipfile.ZIP_DEFLATED)
        for info in self.infos:
            data = self.parts[info.filename]
            if info.filename == "word/document.xml":
                data = newxml
            if info.filename in extra_parts:
                data = extra_parts[info.filename]
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)
        zout.close()


# ------------------------------------------------------------------ hyperlinks
class Links:
    """Registers external hyperlink relationships (reuses existing ones, allocates new ids >= 900)."""

    def __init__(self, rels_xml, start=900, *, work_item_url_template=None, pull_request_url_template=None):
        self.rels = rels_xml
        self.work_item_url_template = work_item_url_template
        self.pull_request_url_template = pull_request_url_template
        used = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels_xml)] or [0]
        self.next = max(max(used) + 1, start)
        self.map = {}
        for m in re.finditer(r'<Relationship Id="(rId\d+)" Type="[^"]*/hyperlink" Target="([^"]*)" TargetMode="External"/>', rels_xml):
            self.map.setdefault(unesc(m.group(2)), m.group(1))
        self.new = []

    def rid(self, url):
        if url in self.map:
            return self.map[url]
        rid = "rId%d" % self.next
        self.next += 1
        self.map[url] = rid
        self.new.append('<Relationship Id="%s" Type="%s" Target="%s" TargetMode="External"/>' % (rid, REL_TYPE, esc(url).replace('"', "&quot;")))
        return rid

    def finish(self):
        return self.rels.replace("</Relationships>", "".join(self.new) + "</Relationships>") if self.new else self.rels


TOKEN = re.compile(r"\{(wi|pr|prl|url):([^}]*)\}|(\n)")


def configured_url(template, **values):
    """Resolve an explicitly supplied HTTPS link template; never fall back to another organization."""
    if not isinstance(template, str) or not template:
        raise ValueError("A verified link URL template must be configured before generating this link.")
    for key, value in values.items():
        if key == "number" and not re.fullmatch(r"[1-9][0-9]*", str(value)):
            raise ValueError("Work-item and pull-request numbers must be positive integers.")
        placeholder = "{" + key + "}"
        if placeholder not in template:
            raise ValueError("The link URL template is missing " + placeholder + ".")
        template = template.replace(placeholder, quote(str(value), safe="/" if key == "repository" else ""))
    if "{" in template or "}" in template:
        raise ValueError("The link URL template contains an unknown placeholder.")
    parsed = urlsplit(template)
    if (parsed.scheme != "https" or not parsed.hostname or parsed.username is not None
            or parsed.password is not None or parsed.query or parsed.fragment):
        raise ValueError("The link URL template must resolve to an HTTPS URL without credentials, query or fragment.")
    return template


def run_xml(text, rpr=""):
    return "" if text == "" else '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, esc(text))


def link_xml(links, url, text, rpr_extra=""):
    return ('<w:hyperlink r:id="%s" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/>%s</w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:hyperlink>') % (links.rid(url), rpr_extra, esc(text))


def runs_from_markup(markup, links, rpr="", rpr_inner=""):
    out, pos = [], 0
    for m in TOKEN.finditer(markup):
        if m.start() > pos:
            out.append(run_xml(markup[pos:m.start()], rpr))
        if m.group(3):
            out.append("<w:r>%s<w:br/></w:r>" % rpr)
        else:
            kind, arg = m.group(1), m.group(2)
            if kind == "wi":
                url = configured_url(links.work_item_url_template, number=arg)
                out.append(link_xml(links, url, arg, rpr_inner))
            elif kind in ("pr", "prl"):
                parts = arg.split(":")
                if len(parts) != (3 if kind == "prl" else 2) or any(not part for part in parts):
                    raise ValueError("A pull-request link requires a repository key, number and, for prl, a verified target branch.")
                key, num = parts[:2]
                url = configured_url(links.pull_request_url_template, repository=REPOS[key], number=num)
                label = "#%s" % num if kind == "pr" else "#%s \u2192 %s" % (num, parts[2])
                out.append(link_xml(links, url, label, rpr_inner))
            else:
                out.append(link_xml(links, arg, arg, rpr_inner))
        pos = m.end()
    if pos < len(markup):
        out.append(run_xml(markup[pos:], rpr))
    return "".join(out)


# ------------------------------------------------------------------ formatted tables
_BS, _BN = '<w:%s w:val="single" w:sz="8" w:space="0" w:color="auto"/>', '<w:%s w:val="nil"/>'
_MAR = ('<w:tcMar><w:top w:w="85" w:type="dxa"/><w:left w:w="85" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>'
        '<w:right w:w="85" w:type="dxa"/></w:tcMar>')
_LANG = '<w:rPr><w:lang w:val="en-US"/></w:rPr>'


def _header_cell(text, width, first):
    left = _BS % "left" if first else _BN % "left"
    b = "<w:tcBorders>%s%s%s%s</w:tcBorders>" % (_BS % "top", left, _BS % "bottom", _BS % "right")
    return ('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s<w:shd w:val="clear" w:color="auto" w:fill="595959"/>%s<w:vAlign w:val="center"/></w:tcPr>'
            '<w:p><w:pPr><w:spacing w:after="120"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/>'
            '<w:color w:val="FFFFFF" w:themeColor="background1"/></w:rPr><w:t>%s</w:t></w:r></w:p></w:tc>') % (width, b, _MAR, esc(text))


def _data_cell(markup, width, first, links):
    left = _BS % "left" if first else _BN % "left"
    b = "<w:tcBorders>%s%s%s%s</w:tcBorders>" % (_BN % "top", left, _BS % "bottom", _BS % "right")
    body = runs_from_markup(markup, links, rpr=_LANG, rpr_inner='<w:lang w:val="en-US"/>')
    return ('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s%s</w:tcPr><w:p><w:pPr><w:spacing w:after="120"/>'
            '<w:rPr><w:lang w:val="en-US"/></w:rPr></w:pPr>%s</w:p></w:tc>') % (width, b, _MAR, body)


def deployment_table(headers, widths, data_rows, links):
    """Table with a dark repeating header, single borders and rows that do not split across pages.
    Solutions table headers: Solution Name | Version and Type | Current environment | Deployed on | Publisher | Reference.
    PR table headers: Pull Request | Title | Status | Author | Work item | Solution(s) affected.
    Keep 'Current environment' >= 1600 dxa and 'Publisher' >= 1250 dxa so header words do not break; example totals are 9272 or 10160 dxa."""
    n = len(widths)
    tblpr = ('<w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblInd w:w="-10" w:type="dxa"/><w:tblBorders>'
             '<w:top w:val="outset" w:sz="6" w:space="0" w:color="auto"/><w:left w:val="outset" w:sz="6" w:space="0" w:color="auto"/>'
             '<w:bottom w:val="outset" w:sz="6" w:space="0" w:color="auto"/><w:right w:val="outset" w:sz="6" w:space="0" w:color="auto"/>'
             '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
             '</w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
             '</w:tblPr>') % sum(widths)
    grid = "<w:tblGrid>%s</w:tblGrid>" % "".join('<w:gridCol w:w="%d"/>' % w for w in widths)
    hdr = '<w:tr><w:trPr><w:trHeight w:val="506"/><w:tblHeader/></w:trPr>%s</w:tr>' % "".join(
        _header_cell(h, widths[i], i == 0) for i, h in enumerate(headers))
    body = []
    for r in data_rows:
        assert len(r) == n, "row has %d cells, expected %d: %r" % (len(r), n, r[:1])
        body.append("<w:tr><w:trPr><w:cantSplit/></w:trPr>%s</w:tr>" % "".join(_data_cell(c, widths[i], i == 0, links) for i, c in enumerate(r)))
    return "<w:tbl>%s%s%s%s</w:tbl>" % (tblpr, grid, hdr, "".join(body))


# ------------------------------------------------------------------ paragraph editing
def _lang_inner(rpr):
    m = re.search(r"<w:lang [^>]*/>", rpr)
    return m.group(0) if m else ""


def rewrite_paragraph(p_xml, markup, links):
    """Keep the paragraph's open tag and pPr; replace its runs using the first run's rPr."""
    rpr = first_run_rpr(p_xml)
    return "%s%s%s</w:p>" % (p_open(p_xml), ppr(p_xml), runs_from_markup(markup, links, rpr=rpr, rpr_inner=_lang_inner(rpr)))


def new_paragraph_like(p_xml, markup, links):
    """Fresh paragraph (no ids) cloning pPr + first-run rPr of an existing one, e.g. a small note or a numbered heading."""
    rpr = first_run_rpr(p_xml)
    return "<w:p>%s%s</w:p>" % (ppr(p_xml), runs_from_markup(markup, links, rpr=rpr, rpr_inner=_lang_inner(rpr)))


def replace_t(xml, old, new, count=1):
    """Replace text that lives inside a single <w:t>; asserts it exists (fail closed)."""
    o = esc(old)
    assert o in xml, "text not found: %r" % old
    return xml.replace(o, esc(new), count)


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "outline":
        GuideDoc(sys.argv[2]).outline()
    elif len(sys.argv) >= 4 and sys.argv[1] == "table":
        d = GuideDoc(sys.argv[2])
        for line in describe(d.text(int(sys.argv[3]))):
            print(line)
    else:
        print("usage: guide_edit.py outline <docx> | table <docx> <child-index>")
