#!/usr/bin/env python3
"""Rebuild assets/profile/Jingxuan_Fan_CV.pdf from Jingxuan_Fan_CV.docx.

    python3 tools/build_cv.py                 # docx -> PDF, in place
    python3 tools/build_cv.py --theme palatino --keep-html

Edit the .docx, run this, done. The .docx stays the single source of truth.

Why not just "export to PDF" from Word: the .docx encodes meaning in run-level
formatting that a generic export flattens or that LibreOffice/pandoc restyle --
underline marks Jingxuan's own name, bold marks venues, italic marks dates, and
tab stops make the "left item ....... right date" rows. This walks the XML and
rebuilds those as real two-column rows, then prints via headless Chrome.

Requires python-docx. On this machine it lives in the `2pbehavior` conda env:
    /Users/jingxuanfan/anaconda3/envs/2pbehavior/bin/python3 tools/build_cv.py
or install it anywhere with:  python3 -m pip install python-docx
"""
import argparse, html, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path

try:
    import docx
    from docx.oxml.ns import qn
except ModuleNotFoundError:
    sys.exit(__doc__.strip().split("Requires python-docx.")[-1].strip()
             + "\n\nerror: python-docx not found for " + sys.executable)

REPO = Path(__file__).resolve().parent.parent
SRC = REPO / "assets/profile/Jingxuan_Fan_CV.docx"
PDF = REPO / "assets/profile/Jingxuan_Fan_CV.pdf"

CHROMES = [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    shutil.which("google-chrome") or "",
    shutil.which("chromium") or "",
]

THEMES = {
    "charter": ('Charter, "Bitstream Charter", Georgia, serif',
                'Charter, "Bitstream Charter", Georgia, serif', ".2px", "22pt", "9.3pt"),
    "palatino": ('Palatino, "Palatino Linotype", "Book Antiqua", Georgia, serif',
                 'Palatino, "Palatino Linotype", Georgia, serif', ".2px", "22pt", "9.2pt"),
    "helvetica": ('"Helvetica Neue", Helvetica, Arial, sans-serif',
                  '"Helvetica Neue", Helvetica, Arial, sans-serif', "-.2px", "21pt", "9.1pt"),
}

W, HL = qn("w:r"), qn("w:hyperlink")
URL_RE = re.compile(r"(https?://[^\s)<>]+|[\w.+-]+@[\w-]+\.[\w.]+|"
                    r"(?:[\w-]+\.)+(?:com|org|net|io|edu|gov|ai)(?:/[^\s)<>]*)?)")
LOCATION = re.compile(r"^[A-Z][A-Za-z .]+,\s*[A-Z]{2}$")


def esc(t):
    return html.escape(t, quote=False)


def wrap(t, b, i, u):
    out = esc(t)
    for flag, tag in ((b, "b"), (i, "i"), (u, "u")):
        if flag:
            out = f"<{tag}>{out}</{tag}>"
    return out


def run_parts(r):
    """Text of a run plus its bold/italic/underline flags; w:tab -> \\t."""
    t = ""
    for n in r:
        if n.tag == qn("w:t"):
            t += n.text or ""
        elif n.tag == qn("w:tab"):
            t += "\t"
    pr = r.find(qn("w:rPr"))
    b = i = u = False
    if pr is not None:
        be, ie, ue = pr.find(qn("w:b")), pr.find(qn("w:i")), pr.find(qn("w:u"))
        # w:val="0" means explicitly OFF, not merely present
        b = be is not None and be.get(qn("w:val")) != "0"
        i = ie is not None and ie.get(qn("w:val")) != "0"
        u = ue is not None and ue.get(qn("w:val")) not in ("none", None)
    return t, b, i, u


def para_pieces(p, rels):
    """(html, text) pairs in document order.

    Walks the XML rather than using paragraph.runs, which silently drops text
    inside w:hyperlink -- that would lose the email in the contact line.
    """
    out = []
    for child in p._p:
        if child.tag == W:
            t, b, i, u = run_parts(child)
            if t:
                out.append((wrap(t, b, i, u), t))
        elif child.tag == HL:
            rid = child.get(qn("r:id"))
            href = rels[rid].target_ref if rid in rels else None
            inner, txt = [], ""
            for r in child.findall(W):
                t, b, i, u = run_parts(r)
                if t:
                    inner.append(wrap(t, b, i, u))
                    txt += t
            if not txt:
                continue
            body = "".join(inner)
            if href:
                body = f'<a href="{html.escape(href, quote=True)}">{body}</a>'
            out.append((body, txt))
    return out


def join(pieces):
    return "".join(h for h, _ in pieces), "".join(t for _, t in pieces)


def linkify(pieces):
    """Turn bare URLs/emails into anchors, skipping real anchors."""
    out = []
    for h, t in pieces:
        if "<a " in h or not URL_RE.search(t):
            out.append((h, t))
            continue

        def sub(m):
            u = m.group(0)
            href = (u if u.startswith("http") else
                    "mailto:" + u if "@" in u else "https://" + u)
            return f'<a href="{html.escape(href, quote=True)}">{esc(u)}</a>'

        inner = URL_RE.sub(sub, esc(t))
        for tag in ("b", "i", "u"):
            if h.startswith(f"<{tag}>"):
                inner = f"<{tag}>{inner}</{tag}>"
        out.append((inner, t))
    return out


def split_right(pieces):
    """Split "Org<tab or 3+ spaces>Date" into (left, right), at run granularity."""
    full = "".join(t for _, t in pieces)
    m = re.search(r"\t\s*|\s{3,}", full)
    if not m:
        return None
    start, end = m.span()
    left, right, pos = [], [], 0
    for h, t in pieces:
        a, b = pos, pos + len(t)
        pos = b
        if b <= start:
            left.append((h, t))
        elif a >= end:
            right.append((h, t))
        else:  # this run straddles the separator: cut it, keep its styling
            lt, rt = t[: max(0, start - a)], t[max(0, end - a):]
            tag = re.match(r"((?:<[biu]>)*)", h).group(1)
            close = "".join(f"</{c}>" for c in reversed(re.findall(r"<([biu])>", tag)))
            if lt.strip():
                left.append((tag + esc(lt) + close, lt))
            if rt.strip():
                right.append((tag + esc(rt) + close, rt))
    if not right or not "".join(t for _, t in right).strip():
        return None
    return ("".join(h for h, _ in left).rstrip(),
            "".join(h for h, _ in right).strip(),
            "".join(t for _, t in right).strip())


def is_section(p, plain):
    t = plain.strip()
    return (p.style.name.startswith("Heading") and t and t == t.upper()
            and len(t) < 60 and "\t" not in t)


def has_bullet(p):
    pPr = p._p.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:numPr")) is not None


def bold_lead(lh):
    """Bold an entry header the source left unbolded; leave italic role lines."""
    if "<b>" in lh or lh.lstrip().startswith("<i>"):
        return lh
    m = re.match(r"((?:<[iu]>)?)([^<,]+)(,?)", lh)
    if not m or not m.group(2).strip():
        return f"<b>{lh}</b>"
    pre, name, comma = m.groups()
    return f"{pre}<b>{name}{comma}</b>" + lh[m.end():]


def build_html(theme):
    doc = docx.Document(str(SRC))
    rels = doc.part.rels

    raw = []
    for i, p in enumerate(doc.paragraphs):
        pieces = para_pieces(p, rels)
        _, plain = join(pieces)
        if plain.strip():
            raw.append((i, p, pieces, plain))

    blocks, section = [], ""
    for n, (i, p, pieces, plain) in enumerate(raw):
        if i == 0:                                   # name; drop any pronouns
            nm = re.sub(r"\s*\((?:[Ss]he|[Hh]e|[Tt]hey)[^)]*\)", "", plain).strip()
            blocks.append(["name", esc(nm), None, section])
        elif i == 1:                                 # contact line
            txt = re.sub(r"\s*·\s*", " · ", plain).strip()
            txt = re.sub(r"(\d)\s+(?=[\w-]+\.(?:com|io|org|net))", r"\1 · ", txt)
            blocks.append(["contact", join(linkify([(esc(txt), txt)]))[0], None, section])
        elif is_section(p, plain):
            section = plain.strip()
            blocks.append(["section", join(pieces)[0], None, section])
        elif has_bullet(p):
            blocks.append(["bullet", join(linkify(pieces))[0], None, section])
        else:
            sp = split_right(linkify(pieces))
            if sp:
                lh, rh, rtext = sp
                nxt = raw[n + 1] if n + 1 < len(raw) else None
                if LOCATION.match(rtext) or (nxt and has_bullet(nxt[1])):
                    lh = bold_lead(lh)
                blocks.append(["row", lh, re.sub(r"</?b>", "", rh), section])
            else:
                blocks.append(["line", join(linkify(pieces))[0], None, section])

    out, in_ul = [], False
    for kind, a, b, sec in blocks:
        if kind == "bullet":
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            out.append(f"<li>{a}</li>")
            continue
        if in_ul:
            out.append("</ul>")
            in_ul = False
        if kind == "name":
            out.append(f"<h1>{a}</h1>")
        elif kind == "contact":
            out.append(f'<p class="contact">{a}</p>')
        elif kind == "section":
            out.append(f"<h2>{a}</h2>")
        elif kind == "row":
            out.append(f'<div class="row"><span class="l">{a}</span>'
                       f'<span class="r">{b}</span></div>')
        else:
            out.append(f'<p class="{"pub" if "PUBLICATION" in sec else "line"}">{a}</p>')
    if in_ul:
        out.append("</ul>")

    BODY_F, DISP_F, NLS, NSZ, BSZ = THEMES[theme]
    css = f"""
@page {{ size:A4; margin:13mm 14mm 12mm 14mm; }}
*{{box-sizing:border-box}} html,body{{margin:0;padding:0}}
body{{font-family:{BODY_F};font-size:{BSZ};line-height:1.30;color:#15181c;
     -webkit-font-smoothing:antialiased}}
a{{color:#7a1420;text-decoration:none}}
h1{{font-family:{DISP_F};font-size:{NSZ};font-weight:600;letter-spacing:{NLS};
   text-align:center;margin:0 0 3pt}}
.contact{{text-align:center;font-size:8.6pt;color:#454b52;margin:0 0 11pt}}
.contact a{{color:#454b52}}
h2{{font-family:{DISP_F};font-size:9.2pt;font-weight:700;letter-spacing:1.5px;
   text-transform:uppercase;color:#7a1420;margin:12pt 0 5pt;padding-bottom:2.5pt;
   border-bottom:.9pt solid #c9ccd1;break-after:avoid;page-break-after:avoid}}
h2:first-of-type{{margin-top:4pt}}
.row{{display:flex;justify-content:space-between;align-items:baseline;gap:10pt;
     margin-top:4.5pt}}
.row .l{{flex:1 1 auto}}
.row .r{{flex:0 0 auto;white-space:nowrap;color:#454b52;font-size:8.7pt}}
.line{{margin:1.5pt 0 0}}
.pub{{margin:1.4pt 0 0;padding-left:11pt;text-indent:-11pt}}
ul{{margin:2.5pt 0 0;padding-left:12.5pt}}
li{{margin:1.2pt 0}}
li::marker{{color:#9aa0a6}}
b{{font-weight:700}}
u{{text-decoration:none;font-weight:700}}   /* her own name: bold, not underlined */
.row,li,.pub{{break-inside:avoid;page-break-inside:avoid}}
.row:has(+ ul){{break-after:avoid;page-break-after:avoid}}
"""
    return ('<!doctype html>\n<html lang="en"><head><meta charset="utf-8">\n'
            f'<title>Jingxuan Fan CV</title>\n<style>{css}</style>\n'
            "</head><body>\n" + "\n".join(out) + "\n</body></html>"), len(blocks)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--theme", default="charter", choices=sorted(THEMES))
    ap.add_argument("--keep-html", action="store_true",
                    help="also write the intermediate HTML next to the PDF")
    ap.add_argument("-o", "--out", type=Path, default=PDF)
    args = ap.parse_args()

    if not SRC.exists():
        sys.exit(f"error: {SRC} not found")
    chrome = next((c for c in CHROMES if c and os.path.exists(c)), None)
    if not chrome:
        sys.exit("error: Chrome/Chromium not found (needed to print the PDF)")

    page, nblocks = build_html(args.theme)
    html_path = (args.out.with_suffix(".html") if args.keep_html
                 else Path(tempfile.mkdtemp()) / "cv.html")
    html_path.write_text(page, encoding="utf-8")

    subprocess.run([chrome, "--headless", "--disable-gpu", "--no-sandbox",
                    "--no-pdf-header-footer", "--virtual-time-budget=12000",
                    f"--print-to-pdf={args.out}", html_path.as_uri()],
                   check=True, capture_output=True)
    kb = args.out.stat().st_size / 1024
    print(f"{args.out.relative_to(REPO)}  ({nblocks} blocks, {kb:.0f} KB, theme={args.theme})")
    if args.keep_html:
        print(f"{html_path.relative_to(REPO)}")


if __name__ == "__main__":
    main()
