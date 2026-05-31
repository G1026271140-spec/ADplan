#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import argparse,json,re,sqlite3

def qnorm(q): return re.sub(r'\s+',' ',re.sub(r'[^\w\u4e00-\u9fff]+',' ',q or '')).strip()
ap=argparse.ArgumentParser(); ap.add_argument('--index',required=True); ap.add_argument('--query',required=True); ap.add_argument('--top-k',type=int,default=5); a=ap.parse_args()
c=sqlite3.connect(a.index); c.row_factory=sqlite3.Row; q=qnorm(a.query); rows=[]
try:
    fts=' OR '.join([f'"{t}"' for t in q.split()[:12]])
    rows=c.execute('''SELECT f.file_id,f.file_name,f.file_type,c.chunk_id,c.location,c.text,bm25(chunks_fts) rank FROM chunks_fts JOIN files f ON chunks_fts.file_id=f.file_id JOIN chunks c ON c.file_id=chunks_fts.file_id AND c.chunk_id=chunks_fts.chunk_id WHERE chunks_fts MATCH ? ORDER BY rank LIMIT ?''',(fts,a.top_k)).fetchall()
except Exception: rows=[]
if not rows:
    terms=q.split()[:8]; where=' AND '.join(['c.text LIKE ?' for _ in terms]) or '1=1'; params=[f'%{t}%' for t in terms]
    rows=c.execute(f'SELECT f.file_id,f.file_name,f.file_type,c.chunk_id,c.location,c.text FROM chunks c JOIN files f ON c.file_id=f.file_id WHERE {where} LIMIT ?',(*params,a.top_k)).fetchall()
print(json.dumps({'query':a.query,'results':[{'file_id':r['file_id'],'file_name':r['file_name'],'file_type':r['file_type'],'chunk_id':r['chunk_id'],'location':r['location'],'snippet':re.sub(r'\s+',' ',r['text']).strip()[:500]} for r in rows]},ensure_ascii=False,indent=2))
c.close()
