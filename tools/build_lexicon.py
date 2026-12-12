#!/usr/bin/env python3
"""Build HTML, JSON and downloadable DOCX/PDF from the multilingual source collection."""
import argparse, hashlib, html, json, re, shutil, subprocess, tempfile, unicodedata
from collections import defaultdict
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
ROOT=Path(__file__).resolve().parents[1]
SRC=ROOT/'lexicon-source'; OUT=ROOT/'docs/lexicon'
BASE='https://leonabasgus.github.io/Christians-of-the-Third-Millennium-Project/lexicon/'
LANGS=('ru','en','el')
UI={
'ru':dict(title='Лексикон ХТТ',original='Русский оригинал',search='Поиск по терминам, тексту и ID',all='Все разделы',alpha='Все буквы',sort='По алфавиту',order='По порядку источника',count='Найдено',related='Связанные статьи',source='Источник: объяснение и корпус',note='Рабочая редакция. Статусы и исходные идентификаторы сохранены. Редакционная сверка не является новой канонической редакцией.',ref='Ссылка',sections='Разделы',language='Язык',registry='Машиночитаемый реестр',empty='Ничего не найдено'),
'en':dict(title='CTM Lexicon',original='English translation',search='Search terms, full text and IDs',all='All sections',alpha='All letters',sort='Alphabetical order',order='Source order',count='Matches',related='Related entries',source='Sources: exposition and corpus',note='Working edition. Source identifiers and statuses are preserved. The editorial comparison is not a new canonical edition.',ref='Link',sections='Sections',language='Language',registry='Machine-readable registry',empty='No matches'),
'el':dict(title='Λεξικό ΧΤΧ',original='Ελληνική μετάφραση',search='Αναζήτηση όρων, κειμένου και κωδικών',all='Όλες οι ενότητες',alpha='Όλα τα γράμματα',sort='Αλφαβητική σειρά',order='Σειρά πηγής',count='Αποτελέσματα',related='Συναφή λήμματα',source='Πηγές: επεξήγηση και σώμα κειμένων',note='Έκδοση εργασίας. Διατηρούνται οι κωδικοί πηγής και τα καθεστώτα. Η εκδοτική αντιπαραβολή δεν συνιστά νέα κανονική έκδοση.',ref='Σύνδεσμος',sections='Ενότητες',language='Γλώσσα',registry='Μηχαναγνώσιμο μητρώο',empty='Δεν βρέθηκαν αποτελέσματα')}
TABLES={1:'m',3:'t',4:'c',6:'post'}
def esc(s): return html.escape(str(s),quote=True)
def norm(s): return unicodedata.normalize('NFKC',s).casefold().strip()
def celltext(c): return '\n'.join(p.text for p in c.paragraphs)
def anchor(prefix,raw): return raw.lower() if prefix=='post' else f'{prefix}-{int(raw):04d}'
def parse(lang):
    doc=Document(SRC/f'{lang}.docx'); blocks=[]; entries=[]; headings={}; tables=[]; sec='0'; current=None; ti=-1; h2=0
    for node in doc.element.body:
        if node.tag==qn('w:p'):
            p=Paragraph(node,doc); s=p.text
            if not s.strip(): continue
            style=p.style.name
            if style=='Heading 1':
                current=None; sec=s.split('.')[0]; headings[sec]=s; h2=0
                blocks.append(dict(kind='heading',level=2,id='section-'+sec,text=s));continue
            if style in ('Heading 2','Heading 3'):
                current=None
                if sec=='10' and re.match(r'^POST-4\.1-\d+',s):
                    raw,title=s.split(' ',1); ident=raw.lower()
                elif sec=='11' and style=='Heading 3':
                    raw,title=s.split('. ',1);ident=f'editorial-{int(raw):02d}'
                else:
                    h2+=1;blocks.append(dict(kind='heading',level=3,id=f'section-{sec}-sub-{h2}',text=s));continue
                current=dict(id=ident,section=sec,term=title,raw_id=raw,fields=[],paragraphs=[]);entries.append(current);blocks.append(dict(kind='entry',id=ident));continue
            if current is not None:current['paragraphs'].append(s)
            else:blocks.append(dict(kind='paragraph',text=s,style=style))
        elif node.tag==qn('w:tbl'):
            current=None;ti+=1;t=Table(node,doc);rows=[[celltext(c) for c in r.cells] for r in t.rows];tables.append(rows)
            if ti in TABLES:
                prefix=TABLES[ti];assert len(rows)>1,(lang,ti,len(rows))
                for r in rows[1:]:
                    ident=anchor(prefix,r[0]);e=dict(id=ident,section=sec,term=r[1],raw_id=r[0],fields=[dict(label=k,text=v) for k,v in zip(rows[0],r)],paragraphs=[])
                    entries.append(e);blocks.append(dict(kind='entry',id=ident))
            else:blocks.append(dict(kind='table',rows=rows))
    ids=[e['id'] for e in entries];assert len(ids)==len(set(ids)),(lang,len(ids));assert len(tables)==7
    return dict(lang=lang,headings=headings,entries=entries,blocks=blocks,source_sha256=hashlib.sha256((SRC/f'{lang}.docx').read_bytes()).hexdigest())

def links(d):
    terms=defaultdict(set); legacy=defaultdict(set)
    for e in d['entries']:
        terms[norm(e['term'])].add(e['id'])
        if e['id'].startswith(('m-','t-','c-')):
            for k in re.findall(r'(?<![\w-])(?:R\d+|P\d+|D3-\d+)(?![\w-])',e['fields'][2]['text']):legacy[k].add(e['id'])
        if e['id'].startswith('post-'): legacy[e['raw_id']].add(e['id'])
    # Add only unambiguous exact term or explicit source-ID references; no inferred semantic equivalence.
    for e in d['entries']:
        source='\n'.join([f['text'] for f in e['fields'][3:]]+e['paragraphs']); found=set()
        for k in re.findall(r'\b(?:R\d+|P\d+|D3-\d+|POST-4\.1-\d+)\b',source):
            if len(legacy[k])==1:found|=legacy[k]
        for line in source.splitlines():
            m=re.match(r'\s*(?:см\.|see\b|βλ\.)\s*(.+)',line,re.I)
            candidates=re.split(r'[;,·]',m.group(1)) if m else []
            if e['section']=='11':
                m=re.search(r'(?:связанн\w* заголов\w*|related headings?|συναφ\w* τίτλ\w*)\s*:\s*(.+?)(?:\. |$)',line,re.I)
                if m:candidates+=re.split(r'[;·]',m.group(1))
            for candidate in candidates:
                k=norm(candidate.strip(' .«»“”"'));ids=terms[k]
                if len(ids)==1:found|=ids
        if e['section']=='11':
            ids=terms[norm(e['term'])]-{e['id']}
            if len(ids)==1:found|=ids
        found.discard(e['id']);e['related']=sorted(found)

def markup(s):return esc(s).replace('\n','<br>')
def render(lang,d,meta):
    u=UI[lang]; es={e['id']:e for e in d['entries']}; rev=meta['revision_date']; ver=meta['version'];title=f"{u['title']} {ver}"
    alts=''.join(f'<link rel="alternate" hreflang="{l}" href="{BASE}{l}/">' for l in LANGS)
    langlinks=' · '.join(f'<a data-lang="{l}" href="../{l}/index.html" hreflang="{l}">{label}</a>' for l,label in [('ru','Русский'),('en','English'),('el','Ελληνικά')])
    sections=''.join(f'<a href="#section-{esc(k)}">{esc(v)}</a>' for k,v in d['headings'].items())
    options=''.join(f'<option value="{esc(k)}">{esc(v)}</option>' for k,v in d['headings'].items())
    b=[f'''<!doctype html><html lang="{lang}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{esc(title)}</title><meta name="description" content="{esc(title+' · '+u['note'])}"><link rel="canonical" href="{BASE}{lang}/">{alts}<link rel="stylesheet" href="../../assets/style.css"><link rel="stylesheet" href="../lexicon.css"><script defer src="../lexicon.js"></script></head><body><header class="site"><nav><a class="brand" href="../../">CTM / ХТТ</a><a href="../../corpus/">Corpus</a><a href="../../about/">About</a><a href="../../exposition/">Exposition and Analysis</a><a href="../index.html" aria-current="page">Lexicon</a></nav></header><main><article class="lexicon"><h1>{esc(title)}</h1><p class="lex-meta">{esc(u['original'])} · {esc(rev)}</p><p>{esc(u['note'])}</p><p class="lex-links" aria-label="{esc(u['language'])}">{langlinks}</p><p class="lex-links"><a href="lexicon.docx">Word</a> · <a href="lexicon.pdf">PDF</a> · <a href="registry.json">{esc(u['registry'])}</a> · <a href="../../exposition/{lang}/">{esc(u['source'].split(':')[0])}: Exposition</a> · <a href="../../corpus/">Corpus</a></p><details class="lex-toc"><summary>{esc(u['sections'])}</summary><div>{sections}</div></details><div class="lex-controls" id="lex-controls" hidden><label for="lex-q">{esc(u['search'])}</label><input id="lex-q" type="search" placeholder="{esc(u['search'])}"><div class="lex-filters"><select id="lex-section" aria-label="{esc(u['sections'])}"><option value="">{esc(u['all'])}</option>{options}</select><select id="lex-alpha" aria-label="{esc(u['alpha'])}"><option value="">{esc(u['alpha'])}</option></select><button id="lex-sort" type="button" aria-pressed="false" data-alpha="{esc(u['sort'])}" data-source="{esc(u['order'])}">{esc(u['sort'])}</button></div><p id="lex-count" role="status" data-label="{esc(u['count'])}" data-empty="{esc(u['empty'])}"></p></div><noscript>Search and alphabetical sorting require JavaScript. All source content is available below.</noscript><div id="lex-document">''']
    for block_no,block in enumerate(d['blocks']):
        k=block['kind'];context_id=f'context-{block_no:04d}'
        if k=='entry':
            e=es[block['id']];ident=e['id'];fields=''.join(f'<dt>{esc(f["label"])}</dt><dd>{markup(f["text"])}</dd>' for f in e['fields'] if f['text'] and f is not e['fields'][0] and f is not e['fields'][1]); paras=''.join(f'<p>{markup(p)}</p>' for p in e['paragraphs']); related=' · '.join(f'<a href="#{esc(i)}">{esc(es[i]["term"])}</a>' for i in e['related']); rel=f'<p class="lex-related">{esc(u["related"])}: {related}</p>' if related else ''
            b.append(f'<section class="lex-entry" id="{esc(ident)}" data-entry="1" data-section="{esc(e["section"])}" data-term="{esc(e["term"])}"><h3>{esc(e["term"])} <a class="lex-permalink" href="#{esc(ident)}" aria-label="{esc(u["ref"])} {esc(ident)}">#</a></h3><span class="lex-id">{esc(e["raw_id"])} · {esc(ident)} · '+ ' '.join(f'<a href="../{l}/index.html#{esc(ident)}" hreflang="{l}" lang="{l}">{l.upper()}</a>' for l in LANGS if l!=lang) +'</span>'+ (f'<dl>{fields}</dl>' if fields else '')+paras+rel+'</section>')
        elif k=='heading':
            n=block['level'];b.append(f'<h{n} class="lex-context" id="{esc(block["id"])}">{esc(block["text"])}</h{n}>')
        elif k=='paragraph':b.append(f'<p class="lex-context" id="{context_id}">{markup(block["text"])}</p>')
        elif k=='table':
            rr=block['rows']; th=''.join(f'<th scope="col">{markup(c)}</th>' for c in rr[0]); tr=''.join('<tr>'+''.join(f'<td>{markup(c)}</td>' for c in row)+'</tr>' for row in rr[1:]); b.append(f'<div class="lex-table lex-context" id="{context_id}"><table><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table></div>')
    b.append('</div><div id="lex-results"></div><p><a href="#lex-controls">↑</a></p></article></main><footer>CTM · Lexicon · '+esc(ver)+' · '+esc(rev)+'</footer></body></html>');return '\n'.join(b)

def integrate():
    docs=ROOT/'docs';before='{{ \'/exposition/\' | relative_url }}">Exposition and Analysis</a>'; after=before+'<a href="{{ \'/lexicon/\' | relative_url }}">Lexicon</a>'
    for f in [docs/'_layouts/default.html',docs/'_layouts/exposition.html']:
        if not f.exists():continue
        s=f.read_text();
        if after not in s:
            assert before in s,f;f.write_text(s.replace(before,after,1))
    p=docs/'sitemap.xml'
    if p.exists():
        s=p.read_text();new=''.join(f'  <url><loc>{BASE}{l}</loc></url>\n' for l in ('','ru/','en/','el/') if f'<loc>{BASE}{l}</loc>' not in s)
        if new:assert '</urlset>' in s;p.write_text(s.replace('</urlset>',new+'</urlset>'))
    p=docs/'llms.txt'
    if p.exists():
        s=p.read_text();marker='## Lexicon 4.2';
        if marker not in s:p.write_text(s.rstrip()+'\n\n'+marker+'\n'+ '\n'.join(f'- {l}: {BASE}{l}/' for l in LANGS)+'\n')

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--no-pdf',action='store_true');ap.add_argument('--integrate',action='store_true');args=ap.parse_args();meta=json.loads((SRC/'manifest.json').read_text());data={l:parse(l) for l in LANGS};base=data['ru']['entries']; actual={k:sum(e['id'].startswith(k+'-') for e in base) for k in ('m','t','c','post','editorial')};assert actual==meta['counts'],(actual,meta['counts'])
    for l,d in data.items():
        assert [(e['id'],e['section']) for e in d['entries']]==[(e['id'],e['section']) for e in base],l;links(d)
        dst=OUT/l;dst.mkdir(parents=True,exist_ok=True);(dst/'registry.json').write_text(json.dumps({**meta,**d},ensure_ascii=False,indent=2),encoding='utf-8');(dst/'index.html').write_text(render(l,d,meta),encoding='utf-8');shutil.copyfile(SRC/f'{l}.docx',dst/'lexicon.docx')
        if not args.no_pdf:
            with tempfile.TemporaryDirectory() as tmp:
                subprocess.run(['soffice',f'-env:UserInstallation=file://{tmp}/profile','--headless','--convert-to','pdf','--outdir',tmp,str(SRC/f'{l}.docx')],check=True,capture_output=True);shutil.copyfile(Path(tmp)/f'{l}.pdf',dst/'lexicon.pdf')
        print(l,len(d['entries']), 'entries;',sum(len(e['related']) for e in d['entries']),'exact cross-references')
    (OUT/'index.html').write_text(f'''<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>CTM Lexicon {esc(meta['version'])}</title><link rel="canonical" href="{BASE}"><link rel="stylesheet" href="../assets/style.css"><link rel="stylesheet" href="lexicon.css"></head><body><header class="site"><nav><a class="brand" href="../">CTM / ХТТ</a><a href="../corpus/">Corpus</a><a href="../about/">About</a><a href="../exposition/">Exposition and Analysis</a><a href="index.html" aria-current="page">Lexicon</a></nav></header><main><article class="lexicon"><h1>CTM Lexicon {esc(meta['version'])}</h1><p class="lex-meta">{esc(meta['revision_date'])} · Working edition</p><p>Full conceptual register, technical vocabulary, analytical labels and editorial supplements. Original Russian text and two translations.</p><div class="lex-langcards"><a href="ru/index.html" lang="ru"><strong>Лексикон ХТТ</strong><span>Русский оригинал</span></a><a href="en/index.html" lang="en"><strong>CTM Lexicon</strong><span>English translation</span></a><a href="el/index.html" lang="el"><strong>Λεξικό ΧΤΧ</strong><span>Ελληνική μετάφραση</span></a></div><p>{actual['m']:,} main entries · {actual['t']:,} technical entries · {actual['c']:,} case-specific labels · {actual['post']:,} later additions · {actual['editorial']:,} editorial comparisons.</p><p>Working and experimental terms are not automatically promoted to canonical status.</p></article></main><footer>CTM · Lexicon</footer></body></html>''',encoding='utf-8')
    if args.integrate:integrate()
if __name__=='__main__':main()
