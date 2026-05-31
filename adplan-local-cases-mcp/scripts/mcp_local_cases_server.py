#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations
import os,re,sqlite3
from pathlib import Path
from typing import Any,Dict,Optional,List
from mcp.server.fastmcp import FastMCP
from model_taxonomy import TAXONOMIES, init_taxonomy_tables
mcp=FastMCP('local_cases')

def db_path():
    p=os.environ.get('LOCAL_CASE_INDEX','')
    if not p: raise RuntimeError('LOCAL_CASE_INDEX is not set')
    return Path(p).resolve()
def conn():
    p=db_path()
    if not p.exists(): raise RuntimeError(f'Index not found: {p}. Run index_local_library.py first.')
    c=sqlite3.connect(str(p)); c.row_factory=sqlite3.Row; init_taxonomy_tables(c); return c
def lim(v,d,lo,hi):
    try: x=int(v) if v is not None else d
    except Exception: x=d
    return max(lo,min(hi,x))
def qnorm(q): return re.sub(r'\s+',' ',re.sub(r'[^\w\u4e00-\u9fff]+',' ',q or '')).strip()
def snip(text,q,maxc):
    text=re.sub(r'\s+',' ',text or '').strip()
    if len(text)<=maxc: return text
    pos=-1
    for t in [x for x in qnorm(q).split() if len(x)>=2]:
        pos=text.lower().find(t.lower())
        if pos>=0: break
    if pos<0: return text[:maxc].strip()+'...'
    s=max(0,pos-maxc//3); e=min(len(text),s+maxc)
    return ('...' if s else '')+text[s:e].strip()+('...' if e<len(text) else '')
def same_company(file_name,text,terms):
    hay=(file_name+' '+(text or '')[:2000]).lower()
    return any((t or '').strip().lower() and (t or '').strip().lower() in hay for t in terms)
def dim_label(model,dim_id):
    for d in TAXONOMIES.get(model,[]):
        if d['id']==dim_id: return d['label']
    return dim_id or ''
def model_summary(c,file_id):
    s=c.execute('SELECT * FROM file_model_summary WHERE file_id=?',(file_id,)).fetchone()
    if not s: return {}
    scores=c.execute('SELECT model,dimension_id,score,evidence_terms,evidence_snippet FROM file_model_scores WHERE file_id=? AND score>0 ORDER BY model,score DESC',(file_id,)).fetchall()
    return {
        'primary_shift':dim_label('SHIFT',s['primary_shift']),
        'primary_rotate':dim_label('ROTATE',s['primary_rotate']),
        'primary_context':dim_label('CONTEXT',s['primary_context']),
        'scores':[dict(r) for r in scores[:18]]
    }

@mcp.tool()
def local_case_search(query:str, top_k:int=10, max_snippet_chars:int=800, brand_to_exclude:str='', company_to_exclude:str='')->Dict[str,Any]:
    '''Search local proposal case library. Returns compact snippets only.'''
    top_k=lim(top_k,int(os.environ.get('DEFAULT_TOP_K','10')),1,30); max_snippet_chars=lim(max_snippet_chars,int(os.environ.get('MAX_SNIPPET_CHARS','800')),200,2000)
    q=qnorm(query)
    if not q: return {'query':query,'results':[],'note':'Empty query.'}
    c=conn(); rows=[]
    try:
        fts=' OR '.join([f'"{t}"' for t in q.split()[:12]])
        rows=c.execute('''SELECT f.file_id,f.file_name,f.file_type,f.file_path,c.chunk_id,c.location,c.text,bm25(chunks_fts) rank FROM chunks_fts JOIN files f ON chunks_fts.file_id=f.file_id JOIN chunks c ON c.file_id=chunks_fts.file_id AND c.chunk_id=chunks_fts.chunk_id WHERE chunks_fts MATCH ? ORDER BY rank LIMIT ?''',(fts,top_k*3)).fetchall()
    except Exception: rows=[]
    if not rows:
        terms=q.split()[:8]; where=' AND '.join(['c.text LIKE ?' for _ in terms]) or '1=1'; params=[f'%{t}%' for t in terms]
        rows=c.execute(f'''SELECT f.file_id,f.file_name,f.file_type,f.file_path,c.chunk_id,c.location,c.text,0 rank FROM chunks c JOIN files f ON c.file_id=f.file_id WHERE {where} LIMIT ?''',(*params,top_k*3)).fetchall()
    out=[]; seen=set(); ex=[brand_to_exclude,company_to_exclude]
    for r in rows:
        key=(r['file_id'],r['chunk_id'])
        if key in seen: continue
        seen.add(key); excluded=same_company(r['file_name'],r['text'],ex)
        out.append({'file_id':r['file_id'],'file_name':r['file_name'],'file_type':r['file_type'],'local_ref':f"local://{r['file_id']}#chunk-{r['chunk_id']}",'chunk_id':r['chunk_id'],'location':r['location'],'include_status':'Excluded - same company' if excluded else 'Candidate - local','exclusion_reason':'Same brand/company term matched.' if excluded else '','snippet':snip(r['text'],query,max_snippet_chars)})
        if len(out)>=top_k: break
    c.close(); return {'query':query,'top_k':top_k,'results':out,'note':'Use local_case_open only for the most relevant hits.'}

@mcp.tool()
def local_case_open(file_id:str, chunk_id:Optional[int]=None, max_chars:int=4000)->Dict[str,Any]:
    '''Open a limited local excerpt by file_id and optional chunk_id.'''
    max_chars=lim(max_chars,4000,500,12000); c=conn(); f=c.execute('SELECT * FROM files WHERE file_id=?',(file_id,)).fetchone()
    if not f: c.close(); return {'error':f'file_id not found: {file_id}'}
    rows=c.execute('SELECT chunk_id,location,text FROM chunks WHERE file_id=? '+('AND chunk_id=?' if chunk_id is not None else 'ORDER BY chunk_id LIMIT 5'), (file_id,int(chunk_id)) if chunk_id is not None else (file_id,)).fetchall()
    parts=[]; total=0
    for r in rows:
        part=f"--- {r['location']} ---\n{r['text']}"; rem=max_chars-total
        if rem<=0: break
        parts.append(part[:rem]); total+=len(parts[-1])
    c.close(); return {'file_id':f['file_id'],'file_name':f['file_name'],'file_type':f['file_type'],'local_ref':f"local://{f['file_id']}",'excerpt':'\n\n'.join(parts),'max_chars':max_chars,'note':'Limited excerpt, not full file.'}

@mcp.tool()
def local_case_metadata(file_id:str)->Dict[str,Any]:
    '''Return metadata for one indexed local file.'''
    c=conn(); f=c.execute('SELECT * FROM files WHERE file_id=?',(file_id,)).fetchone()
    if not f: c.close(); return {'error':f'file_id not found: {file_id}'}
    n=c.execute('SELECT count(*) n FROM chunks WHERE file_id=?',(file_id,)).fetchone()['n']; ms=model_summary(c,file_id); c.close()
    return {'file_id':f['file_id'],'file_name':f['file_name'],'file_type':f['file_type'],'file_path':f['file_path'],'size_bytes':f['size_bytes'],'modified_ts':f['modified_ts'],'chunk_count':n,'local_ref':f"local://{f['file_id']}",'model_classification':ms}

@mcp.tool()
def local_case_model_browse(query:str='', shift_dimension:str='', rotate_dimension:str='', context_dimension:str='', top_k:int=20)->Dict[str,Any]:
    '''Browse the local case knowledge base by SHIFT/ROTATE/context model dimensions. Use context_dimension="game" for requests like "show the current game knowledge base".'''
    top_k=lim(top_k,20,1,80); c=conn()
    q=qnorm(query); args=[]; where=['1=1']
    if q:
        where.append('(f.file_name LIKE ? OR f.file_id IN (SELECT file_id FROM chunks WHERE text LIKE ?))'); args.extend([f'%{q}%',f'%{q}%'])
    filters=[('SHIFT',shift_dimension),('ROTATE',rotate_dimension),('CONTEXT',context_dimension)]
    for model,dim in filters:
        dim=(dim or '').strip()
        if dim:
            where.append("EXISTS (SELECT 1 FROM file_model_scores x WHERE x.file_id=f.file_id AND x.model=? AND x.dimension_id=? AND x.score>0)")
            args.extend([model,dim])
    rows=c.execute(f'''
SELECT f.file_id,f.file_name,f.file_type,f.file_path,s.primary_shift,s.primary_rotate,s.primary_context,
       COALESCE(ss.score,0)+COALESCE(rs.score,0)+COALESCE(cs.score,0) rank_score
FROM files f
LEFT JOIN file_model_summary s ON s.file_id=f.file_id
LEFT JOIN file_model_scores ss ON ss.file_id=f.file_id AND ss.model='SHIFT' AND ss.dimension_id=s.primary_shift
LEFT JOIN file_model_scores rs ON rs.file_id=f.file_id AND rs.model='ROTATE' AND rs.dimension_id=s.primary_rotate
LEFT JOIN file_model_scores cs ON cs.file_id=f.file_id AND cs.model='CONTEXT' AND cs.dimension_id=s.primary_context
WHERE {' AND '.join(where)}
ORDER BY rank_score DESC,f.modified_ts DESC
LIMIT ?''',(*args,top_k)).fetchall()
    results=[]
    for r in rows:
        evidence=c.execute('''SELECT model,dimension_id,score,evidence_terms,evidence_snippet FROM file_model_scores WHERE file_id=? AND score>0 ORDER BY score DESC LIMIT 5''',(r['file_id'],)).fetchall()
        results.append({'file_id':r['file_id'],'file_name':r['file_name'],'file_type':r['file_type'],'local_ref':f"local://{r['file_id']}",'primary_shift':dim_label('SHIFT',r['primary_shift']),'primary_rotate':dim_label('ROTATE',r['primary_rotate']),'primary_context':dim_label('CONTEXT',r['primary_context']),'evidence':[dict(x) for x in evidence]})
    c.close()
    return {'query':query,'filters':{'shift_dimension':shift_dimension,'rotate_dimension':rotate_dimension,'context_dimension':context_dimension},'dimension_hint':{'SHIFT':[d['id']+': '+d['label'] for d in TAXONOMIES['SHIFT']],'ROTATE':[d['id']+': '+d['label'] for d in TAXONOMIES['ROTATE']],'CONTEXT':[d['id']+': '+d['label'] for d in TAXONOMIES['CONTEXT']]},'results':results}
if __name__=='__main__': mcp.run()
