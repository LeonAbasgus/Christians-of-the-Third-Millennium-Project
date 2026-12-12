from pathlib import Path
from copy import deepcopy
import re, subprocess, unicodedata, tempfile
from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

langs = ("ru","en","de","fr","el","sr")
def norm(s):
    return " ".join(unicodedata.normalize("NFC",s).split())
def compact(s):
    return re.sub(r"[\s\u00ad\u200b\-]+","",unicodedata.normalize("NFC",s)).casefold()
def insert_after(p, text):
    el=OxmlElement("w:p")
    p._p.addnext(el)
    if p._p.pPr is not None:
        el.append(deepcopy(p._p.pPr))
    new=Paragraph(el,p._parent)
    run=new.add_run(text)
    if p.runs and p.runs[0]._r.rPr is not None:
        run._r.insert(0,deepcopy(p.runs[0]._r.rPr))
    return new

out=Path("docs/exposition/downloads")
for lang in langs:
    src=Path(f"exposition/analysis.{lang}.md").read_text(encoding="utf-8")
    blocks=src.split("\n\n")
    date=blocks[2]
    h=next(i for i,s in enumerate(blocks) if s.startswith("## "))
    first,new,faith=blocks[h+1:h+4]
    assert len(new)>300 and "2026" in date,(lang,date,new)
    path=out/f"CTM_analysis_{lang}.docx"
    doc=Document(path)
    matches=[p for p in doc.paragraphs if norm(p.text)==norm(first)]
    assert len(matches)==1,(lang,"first introduction paragraph mismatch",[p.text[:120] for p in doc.paragraphs[:18]])
    anchor=matches[0]
    before=[p.text for p in doc.paragraphs]
    assert sum(norm(s)==norm(new) for s in before)==0,(lang,"already present")
    date_matches=[p for p in doc.paragraphs[:15] if re.search(r"2026",p.text) and (re.search(r"^(Редакция|Edition|Fassung|Édition|Έκδοση|Издање)",p.text.strip()))]
    assert len(date_matches)==1,(lang,"date mismatch",[p.text for p in doc.paragraphs[:12]])
    date_p=date_matches[0]
    old_date=date_p.text
    if old_date!=date:
        assert date_p.runs
        date_p.runs[0].text=date
        for r in date_p.runs[1:]: r.text=""
    added=insert_after(anchor,new)
    has_faith=sum(norm(s)==norm(faith) for s in before)
    assert has_faith<=1,(lang,"duplicate faith")
    if not has_faith: insert_after(added,faith)
    doc.save(path)
    reloaded=Document(path)
    actual=[p.text for p in reloaded.paragraphs]
    expected=before[:]
    expected[expected.index(old_date)]=date
    i=expected.index(anchor.text)+1
    expected[i:i]=[new]+([] if has_faith else [faith])
    assert actual==expected,(lang,"unexpected changes")
    assert norm(actual[i+1])==norm(faith),(lang,"faith paragraph not immediately after")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["libreoffice","-env:UserInstallation=file:///tmp/ctm-exposition-lo","--headless","--convert-to","pdf","--outdir",tmp,str(path)],check=True)
        p=Path(tmp)/path.with_suffix(".pdf").name
        assert p.stat().st_size>10000
        text=subprocess.check_output(["pdftotext","-enc","UTF-8",str(p),"-"],text=True)
        assert compact(new) in compact(text),(lang,"new paragraph PDF text mismatch")
        assert compact(faith) in compact(text),(lang,"faith PDF text mismatch")
        info=subprocess.check_output(["pdfinfo",str(p)],text=True)
        pages=int(re.search(r"Pages:\s+(\d+)",info).group(1))
        assert pages>=5
        (out/p.name).write_bytes(p.read_bytes())
        print(f"VERIFIED {lang}: DOCX paragraphs={len(actual)}, PDF pages={pages}, faith existed={bool(has_faith)}, date={date}",flush=True)
