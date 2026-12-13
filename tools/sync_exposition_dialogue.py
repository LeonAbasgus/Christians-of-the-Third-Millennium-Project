from pathlib import Path
from copy import deepcopy
import re, subprocess, unicodedata, tempfile
from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
langs=("ru","en","de","fr","el","sr")
def norm(s): return " ".join(unicodedata.normalize("NFC",s).split())
def compact(s): return re.sub(r"[\s\u00ad\u200b\-]+","",unicodedata.normalize("NFC",s)).casefold()
out=Path("docs/exposition/downloads")
for lang in langs:
    src=Path(f"exposition/analysis.{lang}.md").read_text(encoding="utf-8")
    blocks=src.split("\n\n")
    h=next(i for i,s in enumerate(blocks) if s.startswith("## "))
    first,history,new,faith=blocks[h+1:h+5]
    assert len(new)>300
    path=out/f"CTM_analysis_{lang}.docx"
    doc=Document(path)
    before=[p.text for p in doc.paragraphs]
    matches=[i for i,s in enumerate(before) if norm(s)==norm(history)]
    assert len(matches)==1,(lang,"history mismatch")
    i=matches[0]
    assert norm(before[i-1])==norm(first) and norm(before[i+1])==norm(faith),(lang,"neighbor mismatch")
    assert not any(norm(s)==norm(new) for s in before)
    p=doc.paragraphs[i]
    el=OxmlElement("w:p")
    p._p.addnext(el)
    if p._p.pPr is not None: el.append(deepcopy(p._p.pPr))
    added=Paragraph(el,p._parent)
    run=added.add_run(new)
    if p.runs and p.runs[0]._r.rPr is not None: run._r.insert(0,deepcopy(p.runs[0]._r.rPr))
    doc.save(path)
    expected=before[:i+1]+[new]+before[i+1:]
    assert [p.text for p in Document(path).paragraphs]==expected,(lang,"unexpected DOCX diff")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["libreoffice","-env:UserInstallation=file:///tmp/ctm-exposition-lo","--headless","--convert-to","pdf","--outdir",tmp,str(path)],check=True)
        pdf=Path(tmp)/path.with_suffix(".pdf").name
        assert pdf.stat().st_size>10000
        text=subprocess.check_output(["pdftotext","-enc","UTF-8",str(pdf),"-"],text=True)
        for label,para in [("history",history),("dialogue",new),("faith",faith)]:
            assert compact(para) in compact(text),(lang,label,"PDF text mismatch")
        info=subprocess.check_output(["pdfinfo",str(pdf)],text=True)
        pages=int(re.search(r"Pages:\s+(\d+)",info).group(1))
        assert pages>=5
        (out/pdf.name).write_bytes(pdf.read_bytes())
        print(f"VERIFIED {lang}: DOCX paragraphs={len(expected)}, PDF pages={pages}",flush=True)
