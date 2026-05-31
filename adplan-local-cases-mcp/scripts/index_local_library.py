#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations
import argparse, hashlib, os, re, sqlite3, sys, time, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from model_taxonomy import classify_all_files, classify_file, init_taxonomy_tables

TEXT_EXTS={'.txt','.md','.csv','.json'}; SUPPORTED=TEXT_EXTS|{'.docx','.pptx','.xlsx','.pdf'}

def fid(path:Path)->str: return hashlib.sha1(str(path.resolve()).encode('utf-8','ignore')).hexdigest()[:16]
def norm(t:str)->str: return re.sub(r'\n{3,}','\n\n',re.sub(r'[ \t\r\f\v]+',' ',(t or '').replace('\x00',' '))).strip()
def chunks(t:str, max_chars=1800, overlap=200):
    t=norm(t); out=[]; s=0
    while s<len(t):
        e=min(len(t),s+max_chars); c=t[s:e].strip()
        if c: out.append(c)
        if e>=len(t): break
        s=max(0,e-overlap)
    return out

def read_text(p:Path):
    for enc in ('utf-8','utf-8-sig','gb18030','gbk','latin-1'):
        try: return p.read_text(encoding=enc, errors='ignore')
        except Exception: pass
    return ''

def xml_zip(p:Path,pred):
    out=[]
    try:
        with zipfile.ZipFile(p) as z:
            for n in sorted([n for n in z.namelist() if pred(n)]):
                try:
                    root=ET.fromstring(z.read(n)); texts=[]
                    for e in root.iter():
                        if e.tag.endswith('}t') and e.text: texts.append(e.text)
                    if texts: out.append(f'--- {n} ---\n'+' '.join(texts))
                except Exception: pass
    except Exception as e: return f'[EXTRACT_ERROR] {e}'
    return '\n\n'.join(out)

def read_pdf(p:Path):
    try: from pypdf import PdfReader
    except Exception: return '[PDF_NOT_EXTRACTED] install pypdf first'
    out=[]
    try:
        r=PdfReader(str(p))
        for i,page in enumerate(r.pages):
            try: txt=page.extract_text() or ''
            except Exception: txt=''
            if txt.strip(): out.append(f'--- page {i+1} ---\n{txt}')
    except Exception as e: return f'[PDF_EXTRACT_ERROR] {e}'
    return '\n\n'.join(out)

def extract(p:Path):
    ext=p.suffix.lower()
    if ext in TEXT_EXTS: return read_text(p)
    if ext=='.docx': return xml_zip(p, lambda n:n.startswith('word/') and n.endswith('.xml'))
    if ext=='.pptx': return xml_zip(p, lambda n:n.startswith('ppt/slides/slide') and n.endswith('.xml'))
    if ext=='.xlsx': return xml_zip(p, lambda n:n=='xl/sharedStrings.xml' or (n.startswith('xl/worksheets/sheet') and n.endswith('.xml')))
    if ext=='.pdf': return read_pdf(p)
    return ''

def init(conn):
    conn.executescript('''PRAGMA journal_mode=WAL;
CREATE TABLE IF NOT EXISTS files(file_id TEXT PRIMARY KEY,file_path TEXT,file_name TEXT,file_type TEXT,size_bytes INTEGER,modified_ts REAL,content_hash TEXT,indexed_at REAL);
CREATE TABLE IF NOT EXISTS chunks(chunk_pk INTEGER PRIMARY KEY AUTOINCREMENT,file_id TEXT,chunk_id INTEGER,location TEXT,text TEXT);
CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5(file_id UNINDEXED,chunk_id UNINDEXED,file_name,text,tokenize='unicode61');
CREATE INDEX IF NOT EXISTS idx_chunks_file_id ON chunks(file_id);''')
    init_taxonomy_tables(conn)

def clear(conn, file_id):
    conn.execute('DELETE FROM chunks WHERE file_id=?',(file_id,)); conn.execute('DELETE FROM chunks_fts WHERE file_id=?',(file_id,)); conn.execute('DELETE FROM files WHERE file_id=?',(file_id,))

def iter_files(root):
    for dp,dn,fn in os.walk(root):
        dn[:]=[d for d in dn if not d.startswith('.') and d not in {'node_modules','__pycache__'}]
        for name in fn:
            p=Path(dp)/name
            if p.suffix.lower() in SUPPORTED: yield p

def index_one(conn,p):
    st=p.stat(); file_id=fid(p)
    try: ch=hashlib.sha1(p.read_bytes()[:5000000]).hexdigest()
    except Exception: ch=''
    old=conn.execute('SELECT content_hash,modified_ts FROM files WHERE file_id=?',(file_id,)).fetchone()
    if old and old[0]==ch and abs((old[1] or 0)-st.st_mtime)<1:
        has_scores=conn.execute('SELECT 1 FROM file_model_summary WHERE file_id=?',(file_id,)).fetchone()
        if not has_scores:
            classify_file(conn,file_id)
            return True,'classified'
        return False,'unchanged'
    text=norm(extract(p)); cs=chunks(text)
    if not cs: return False,'empty'
    clear(conn,file_id)
    conn.execute('INSERT INTO files VALUES (?,?,?,?,?,?,?,?)',(file_id,str(p.resolve()),p.name,p.suffix.lower().strip('.'),st.st_size,st.st_mtime,ch,time.time()))
    for i,c in enumerate(cs,1):
        conn.execute('INSERT INTO chunks(file_id,chunk_id,location,text) VALUES (?,?,?,?)',(file_id,i,f'chunk {i}',c))
        conn.execute('INSERT INTO chunks_fts(file_id,chunk_id,file_name,text) VALUES (?,?,?,?)',(file_id,i,p.name,c))
    classify_file(conn,file_id)
    return True,f'indexed {len(cs)} chunks'

def main():
    ap=argparse.ArgumentParser(); ap.add_argument('--source',required=True); ap.add_argument('--index',required=True); ap.add_argument('--reclassify-all',action='store_true',help='refresh model taxonomy scores for all indexed files'); a=ap.parse_args()
    src=Path(a.source).resolve(); idx=Path(a.index).resolve(); idx.parent.mkdir(parents=True,exist_ok=True)
    if not src.exists(): print(f'ERROR source not found: {src}',file=sys.stderr); return 1
    conn=sqlite3.connect(str(idx), timeout=30); conn.row_factory=sqlite3.Row; conn.execute('PRAGMA busy_timeout=30000'); init(conn); total=ok=skip=fail=0
    for p in iter_files(src):
        total+=1
        try:
            changed,msg=index_one(conn,p); ok+=1 if changed else 0; skip+=0 if changed else 1; print(f'[{msg}] {p}')
            if total%20==0: conn.commit()
        except Exception as e: fail+=1; print(f'[failed] {p}: {e}',file=sys.stderr)
    classified=0
    if a.reclassify_all:
        classified=classify_all_files(conn)
        conn.commit()
    conn.close(); print({'source':str(src),'index':str(idx),'total_seen':total,'indexed_or_updated':ok,'skipped':skip,'failed':fail,'classified_files':classified or ok}); return 0
if __name__=='__main__': raise SystemExit(main())
