#!/usr/bin/env python3
"""Conservative XLSX patch: approved exact existing cells and simple local sheet renames.
Never executes Excel, never overwrites input. No external link refresh or calculation.
"""
import argparse, collections, datetime as dt, hashlib, json, os, posixpath, re, tempfile, zipfile
from pathlib import Path
from xml.sax.saxutils import escape
from lxml import etree as ET
from openpyxl.utils.datetime import to_excel, CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904
from inspect_and_edit import digest, sha, read

S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; N='{'+S+'}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
XM='{http://schemas.microsoft.com/office/excel/2006/main}'
CELL=re.compile(rb'<c(?=[\s>])[^>]*?/>|<c(?=[\s>])[^>]*?>.*?</c>',re.S)
def need(x,msg):
    if not x: raise ValueError(msg)
def parse(b):
    need(b'<!DOCTYPE' not in b.upper() and b'<!ENTITY' not in b.upper(),'DTD/entity not supported')
    return ET.fromstring(b,ET.XMLParser(resolve_entities=False,no_network=True,remove_blank_text=False))
def xtext(t): return escape(t).encode('utf-8')
def once(b,old,new):
    need(b.count(old)==1, f'Expected one match: {old[:160]!r}, got {b.count(old)}')
    return b.replace(old,new,1)
def dated(v,epoch): return str(int(to_excel(dt.datetime.fromisoformat(v['value']),epoch)))
def tag_text(b,tag,old,new):
    a=xtext(old); c=xtext(new)
    pattern=re.compile(rb'(<'+tag+rb'(?:\s[^>]*)?>)'+re.escape(a)+rb'(</'+tag+rb'>)')
    out,k=pattern.subn(lambda m:m[1]+c+m[2],b)
    return out,k

def rename_formula(f,renames):
    # Only exact quoted local references or quoted 3-D endpoint. Never replace external books or substrings.
    if not f: return f
    def sub(m):
        token=m.group(1)
        if '[' in token or ']' in token: return m.group(0)
        ends=token.split(':')
        return "'"+':'.join(renames.get(x,x) for x in ends)+"'!"
    return re.sub(r"'([^']+)'!",sub,f)

def run(a):
    src=Path(a.source); dst=Path(a.out); report=Path(a.report)
    need(src.suffix.lower()=='.xlsx' and dst.suffix.lower()=='.xlsx','Only .xlsx supported')
    need(not dst.exists() and not report.exists() and len({src.resolve(),dst.resolve(),report.resolve()})==3,'Output already exists or collides')
    initial=sha(src); ins=read(a.inspection); need(ins['sha256']==initial,'Inspection source hash mismatch')
    plans=[]
    for path,approval in zip(a.plan,a.approve):
        p=read(path); stated=p.pop('approval_sha256'); need(stated==digest(p)==approval,'Approval hash mismatch: '+path); p['approval_sha256']=stated
        need(p['source_sha256']==initial and p.get('recalculate') is False,'Source or recalc mismatch')
        if 'inspection_digest' in p: need(p['inspection_digest']==digest(ins),'Inspection digest mismatch')
        if 'inspection_file_sha256' in p: need(p['inspection_file_sha256']==sha(a.inspection),'Inspection file hash mismatch')
        plans.append(p)
    del ins
    changes={}; renames={}; refchanges={}
    for p in plans:
        for c in p.get('changes',[]):
            k=(c['sheet'],c['cell']); need(k not in changes,'Duplicate cell '+str(k)); changes[k]=c
        for old,new in p.get('sheet_renames',{}).items(): need(old not in renames,'Duplicate rename');renames[old]=new
        for c in p.get('expected_cell_formula_reference_updates',[]):
            k=(c['sheet'],c['cell']);need(k not in refchanges and k not in changes,'Duplicate formula '+str(k));refchanges[k]=c
    need(len(a.plan)==len(a.approve) and len(plans)>0,'Supply each plan approval hash')
    need(all(re.fullmatch(r'[^\[\]:*?/\\\']{1,31}',x) for x in renames.values()),'Unsupported sheet name')
    with zipfile.ZipFile(src) as z:
        need(z.testzip() is None,'Input ZIP corrupted'); infos=z.infolist(); names=z.namelist(); need(len(names)==len(set(names)),'Duplicate ZIP members')
        need(not any('signature' in x.lower() or 'vbaproject' in x.lower() for x in names),'Signed or VBA workbook not supported')
        data={n:z.read(n) for n in names}
    olddata=data.copy(); wb=parse(data['xl/workbook.xml']); rels=parse(data['xl/_rels/workbook.xml.rels']); targets={r.get('Id'):r.get('Target') for r in rels}; sheets={s.get('name'):posixpath.normpath(posixpath.join('xl',targets[s.get(R+'id')])) if not targets[s.get(R+'id')].startswith('/') else targets[s.get(R+'id')].lstrip('/') for s in wb.find(N+'sheets')}
    need(set(renames)<=set(sheets),'Missing rename sheet'); neworder=[renames.get(s,s) for s in sheets]; need(len(set(s.casefold() for s in neworder))==len(neworder),'Sheet name conflict')
    need(all(k[0] in sheets for k in list(changes)+list(refchanges)),'Missing target sheet')
    props=wb.find(N+'workbookPr'); epoch=CALENDAR_MAC_1904 if props is not None and props.get('date1904') in ('1','true') else CALENDAR_WINDOWS_1900
    ss=data.get('xl/sharedStrings.xml'); sst=parse(ss) if ss else None; texts=[''.join(x.itertext()) for x in sst] if sst is not None else []; appended=[]
    # Keep the old shared strings and reference count; append new text only when needed.
    def string_index(text):
        if text in texts:
            i=texts.index(text); need(i>=len(sst) or len(sst[i])==1 and sst[i][0].tag==N+'t','Do not reuse rich shared string'); return i
        need(sst is not None,'No shared string table'); texts.append(text); appended.append(text); return len(texts)-1
    seen=set(); seenrefs=set(); meta=collections.Counter(); cell_counts=collections.Counter()
    for sheet,part in sheets.items():
        b=data[part]; root=parse(b); cells={c.get('r'):c for c in root.iter(N+'c')}; wanted={k[1]:v for k,v in changes.items() if k[0]==sheet}; refs={k[1]:v for k,v in refchanges.items() if k[0]==sheet}
        need(set(wanted)|set(refs)<=set(cells),'Target missing XML cell: '+sheet)
        # Verify all ordinary local formula references are explicitly listed. Other syntax fails closed.
        for addr,c in cells.items():
            f=c.find(N+'f'); val=f.text if f is not None else None; new=rename_formula(val,renames)
            if new!=val: need(addr in refs and refs[addr]['before']=='='+val and refs[addr]['after']=='='+new,'Unplanned formula rename: '+sheet+'!'+addr)
            if val and new==val and any(s in val for s in renames): need(False,'Unrecognized formula reference: '+sheet+'!'+addr)
        def patch(m):
            raw=m[0]; addr=re.search(rb'\br="([A-Z]+[0-9]+)"',raw)
            if not addr:return raw
            addr=addr[1].decode(); k=(sheet,addr)
            if addr not in wanted and addr not in refs:return raw
            el=cells[addr]; f=el.find(N+'f'); v=el.find(N+'v')
            if addr in refs:
                c=refs[addr];need(f is not None and not f.attrib and '='+f.text==c['before'],'Unexpected original formula '+str(k));new=c['after'][1:]
                need(rename_formula(f.text,renames)==new,'Unexpected rename after '+str(k));raw,n=tag_text(raw,b'f',f.text,new);need(n==1,'Formula span mismatch '+str(k));seenrefs.add(k);return raw
            c=wanted[addr];before,after=c['before'],c['after'];kind=(before['type'],after['type']);cell_counts[str(kind)]+=1
            if kind==('blank','f'):
                need(len(el)==0 and el.get('t') in (None,'n') and raw.endswith(b'/>') and after['value'].startswith('='),'Not a plain blank '+str(k)); raw=raw[:-2]+b'><f>'+xtext(after['value'][1:])+b'</f></c>'
            elif kind==('s','s'):
                need(el.get('t')=='s' and len(el)==1 and v is not None and texts[int(v.text)]==before['value'],'String mismatch '+str(k));idx=string_index(after['value']);raw,n=tag_text(raw,b'v',v.text,str(idx));need(n==1,'String span mismatch')
            elif kind==('d','d'):
                need(f is None and v is not None and len(el)==1 and el.get('t') in (None,'n') and v.text==dated(before['value'],epoch),'Date mismatch '+str(k));raw,n=tag_text(raw,b'v',v.text,dated(after['value'],epoch));need(n==1,'Date span mismatch')
            else: raise ValueError('Unsupported patch type '+str(kind))
            seen.add(k); return raw
        b=CELL.sub(patch,b)
        # Explicitly supported extended CF formulas (xm:f). Retain the existing #REF! error itself.
        for e in root.iter(XM+'f'):
            before=e.text;after=rename_formula(before,renames)
            if before!=after:
                # identical rules may repeat; change them all once per distinct original expression
                b,n=tag_text(b,b'xm:f',before,after);meta['conditional_format_references']+=n
        # Fail closed if old names persist in formula nodes, except intentional excluded strings.
        rr=parse(b)
        for e in rr.iter():
            if e.tag in (N+'f',XM+'f',N+'formula',N+'formula1',N+'formula2'):
                need(not any(s in (e.text or '') for s in renames),'Unresolved formula reference '+part)
        data[part]=b
    need(seen==set(changes) and seenrefs==set(refchanges),'Not all target cells patched')
    if appended:
        old=f'uniqueCount="{len(sst)}"'.encode(); ss=once(ss,old,f'uniqueCount="{len(texts)}"'.encode()); ss=once(ss,b'</sst>',b''.join(b'<si><t>'+xtext(t)+b'</t></si>' for t in appended)+b'</sst>');data['xl/sharedStrings.xml']=ss
    # Local names and print definitions follow the new sheet names; do not repair broken references.
    b=data['xl/workbook.xml']
    for old,new in renames.items(): b=once(b,b'<sheet name="'+xtext(old)+b'"',b'<sheet name="'+xtext(new)+b'"')
    for e in wb.iter(N+'definedName'):
        before=e.text;after=rename_formula(before,renames)
        if before!=after:
            b,n=tag_text(b,b'definedName',before,after);meta['defined_name_references']+=n
    # Refresh calc chain on next open; do not execute calculation here or refresh external links.
    if any(c['after']['type']=='f' for c in changes.values()) or renames:
        calc=wb.find(N+'calcPr');need(calc is not None,'Missing calcPr; native path required');m=re.search(rb'<calcPr\b[^>]*/>',b);need(m is not None,'Unsupported calcPr form');raw=m[0]
        for key in (b'fullCalcOnLoad',b'forceFullCalc'):
            if re.search(rb'\b'+key+rb'="[^"]*"',raw):raw=re.sub(rb'\b'+key+rb'="[^"]*"',key+b'="1"',raw)
            else:raw=raw[:-2]+b' '+key+b'="1"/>'
        b=once(b,m[0],raw)
        if 'xl/calcChain.xml' in data:
            del data['xl/calcChain.xml'];
            for p,pattern in [('xl/_rels/workbook.xml.rels',rb'<Relationship\b[^>]*calcChain[^>]*/>'),('[Content_Types].xml',rb'<Override\b[^>]*PartName="/xl/calcChain.xml"[^>]*/>')]:
                data[p],n=re.subn(pattern,b'',data[p]);need(n==1,'Calc chain metadata mismatch')
            meta['calc_chain_removed']=1
    data['xl/workbook.xml']=b
    if 'docProps/app.xml' in data:
        b=data['docProps/app.xml'];root=parse(b)
        for e in root.iter('{http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes}lpstr'):
            old=e.text;new=renames.get(old,rename_formula(old,renames))
            if old!=new:b,n=tag_text(b,b'vt:lpstr',old,new);meta['app_sheet_titles']+=n
        data['docProps/app.xml']=b
    # Any other references in workbook XML or parts are not supported; external links remain untouched.
    for p,b in data.items():
        if p.startswith(('xl/externalLinks/','customXml/')):continue
        if p in ('xl/sharedStrings.xml',):continue
        if p.endswith('.xml') and any(xtext(s) in b for s in renames):
            # Sheet formula references are checked above. Other occurrences need manual review.
            need(False,'Residual old sheet name in '+p)
    for p,b in data.items():
        if p.endswith(('.xml','.rels')):parse(b)
    # Verify every target against resulting XML, and ensure unmodified cell bytes are unchanged by construction.
    resultwb=parse(data['xl/workbook.xml']);need([s.get('name') for s in resultwb.find(N+'sheets')]==neworder,'Sheet order/name mismatch')
    newtexts=[''.join(x.itertext()) for x in parse(data['xl/sharedStrings.xml'])] if ss else []
    for sheet,part in sheets.items():
        original=parse(olddata[part]);result=parse(data[part]);o={c.get('r'):c for c in original.iter(N+'c')};r={c.get('r'):c for c in result.iter(N+'c')};need(o.keys()==r.keys(),'Cell membership changed')
        for addr,c in r.items():
            key=(sheet,addr);prev=o[addr]; f=c.find(N+'f');v=c.find(N+'v')
            need(c.attrib==prev.attrib,'Cell attributes changed '+str(key))
            if key in changes:
                a2=changes[key]['after'];t=a2['type'];actual=('='+f.text if f is not None else None) if t=='f' else newtexts[int(v.text)] if t=='s' else v.text
                expected=dated(a2['value'],epoch) if t=='d' else a2['value'];need(actual==expected,'Cell value verification failed '+str(key))
            elif key in refchanges:
                need(f is not None and '='+f.text==refchanges[key]['after'],'Rename verification failed '+str(key))
            else:need(ET.tostring(c,method='c14n')==ET.tostring(prev,method='c14n'),'Unplanned cell difference '+str(key))
    modified=sorted(n for n in data if data[n]!=olddata[n]);removed=sorted(set(olddata)-set(data));need(not set(data)-set(olddata),'Unexpected added ZIP part')
    need(sha(src)==initial,'Source changed during patch')
    tmp=tempfile.NamedTemporaryFile(dir=dst.parent,suffix='.xlsx',delete=False);tmp.close()
    try:
        with zipfile.ZipFile(tmp.name,'w') as z:
            for info in infos:
                if info.filename in data:z.writestr(info,data[info.filename])
        with zipfile.ZipFile(tmp.name) as z:
            need(z.testzip() is None and set(z.namelist())==set(data),'Output ZIP integrity failed');need(all(z.read(n)==b for n,b in data.items()),'Output byte verification failed')
        # Native Excel calculation is deliberately not claimed. Publish only after verification.
        with open(tmp.name,'rb') as f, dst.open('xb') as g:g.write(f.read())
        result={'status':'CACHE_UNVERIFIED','source_sha256':initial,'source_unchanged':sha(src)==initial,'result_sha256':sha(dst),'approved_plan_hashes':a.approve,'route':'ooxml_direct','cells_changed':len(seen)+len(seenrefs),'cell_changes':len(seen),'formula_reference_updates':len(seenrefs),'sheet_renames':renames,'metadata_updates':dict(meta),'modified_parts':modified,'removed_parts':removed,'unchanged_parts':len(data)-len(modified),'cell_types':dict(cell_counts),'recalculated':False,'limitations':['Excel native open/recalculation and visual rendering not verified; caches can be stale.','Existing errors and excluded IO label preserved.','Calculation chain removed and full calculation requested on next Excel open.']}
        with report.open('x',encoding='utf8') as f:json.dump(result,f,ensure_ascii=False,indent=2)
        print(json.dumps(result,ensure_ascii=False,indent=2))
    finally:os.unlink(tmp.name)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--source',required=True);p.add_argument('--inspection',required=True);p.add_argument('--plan',action='append',required=True);p.add_argument('--approve',action='append',required=True);p.add_argument('--out',required=True);p.add_argument('--report',required=True);run(p.parse_args())
