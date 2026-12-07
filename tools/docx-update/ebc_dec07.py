#!/usr/bin/env python3
"""December 7 edit: name the EBC briefings in the sidebar.

Usage: ebc_dec07.py in.docx out.docx

- Removes the stray blank paragraph between "Enterprise Class Continuous
  Delivery" and the Cloud Identity Summit entry (the other entries have none).
- Adds one plain line under "Multiple-time Executive Briefing Center (EBC)
  Presenter" listing the companies briefed, formatted like the Cloud Identity
  Summit description line.

Every other zip entry is copied unchanged.
"""
import re
import sys
import zipfile

EBC_LINE = ("Experian, Progressive, Lowe’s, Sysco, Virtustream, Dell EMC, "
            "Samsung, and Paycom (2016–2020)")
NEW_PARA_ID = "5EBC0D07"


def para_id(p):
    m = re.search(r'w14:paraId="([0-9A-F]{8})"', p)
    return m.group(1) if m else None


def text(p):
    return re.sub(r"<[^>]+>", "", p)


def main(src, dst):
    with zipfile.ZipFile(src) as z:
        xml = z.read("word/document.xml").decode("utf-8")

    assert f'w14:paraId="{NEW_PARA_ID}"' not in xml, "new paraId already in use"

    body = xml.find("<w:body>")
    paras = [m for m in re.finditer(r"<w:p[ >].*?</w:p>", xml[body:], re.S)]

    def find(pid):
        hits = [m for m in paras if para_id(m.group(0)) == pid]
        assert len(hits) == 1, f"paragraph {pid}: {len(hits)} matches"
        return hits[0]

    blank = find("1BAB63CF")
    assert text(blank.group(0)) == "", "expected the stray blank paragraph"
    template = find("05A922D7").group(0)
    assert text(template).startswith("“Who Says Elephant"), "template moved"
    heading = find("7F5ABBEE")
    assert text(heading.group(0)).startswith("Multiple-time Executive Briefing"), "heading moved"
    spacer = find("310626FE")
    assert text(spacer.group(0)) == "" and spacer.start() == heading.end(), \
        "expected the empty spacer right after the EBC heading"

    # New paragraph: the template's paragraph attributes and pPr, one run with
    # the template's first run properties.
    open_tag = re.match(r"<w:p [^>]*>", template).group(0)
    open_tag = re.sub(r'w14:paraId="[0-9A-F]{8}"', f'w14:paraId="{NEW_PARA_ID}"', open_tag)
    ppr = re.search(r"<w:pPr>.*?</w:pPr>", template, re.S).group(0)
    rpr = re.search(r"<w:r[ >].*?(<w:rPr>.*?</w:rPr>)", template, re.S).group(1)
    new_para = (f'{open_tag}{ppr}<w:r>{rpr}'
                f'<w:t xml:space="preserve">{EBC_LINE}</w:t></w:r></w:p>')

    # Apply from the end of the document backwards so offsets stay valid.
    at = body + heading.end()
    xml = xml[:at] + new_para + xml[at:]
    xml = xml[:body + blank.start()] + xml[body + blank.end():]

    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = xml.encode("utf-8") if item.filename == "word/document.xml" else zin.read(item.filename)
            zout.writestr(item, data)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
