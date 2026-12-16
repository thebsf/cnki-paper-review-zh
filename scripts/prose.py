"""Local prose review. Never sends documents anywhere. Python 3.10+."""
import argparse
import hashlib
import io
import json
import re
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from collections import Counter

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MAIN = "word/document.xml"
TOKEN = re.compile(rb"<w:t(?=[\s>])[^>]*>([^<]*)</w:t>")
TAIL = re.compile(r"^(?:参考文献|主要参考文献|作者简介|作者信息|致谢|附录|References)(?:$|[：:\s（(])",re.I)
LABEL = re.compile(r"^(?:关键词|关键字|中图分类号|文献标识码|基金项目|通信作者|通讯作者|DOI|Key\s*words|[图表]\s*[一二三四五六七八九十\dA-Z]|Fig\.?\s*\d|Table\s+\d|\[\d+\]|第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十]+、|\d+(?:\.\d+)+\s*[\u4e00-\u9fff])",re.I)
CITE = re.compile(r"[\[［【][\d,，、;；\s\-—–~～]+[\]］】]")
NUM = re.compile(r"[+\-−]?\d+(?:[.,]\d+)*(?:[eE][+\-]?\d+)?(?:\s*(?:个百分点|%|％|‰|平方千米|平方公里|平方米|公顷|公斤|千克|千米|公里|万亩|亩|万人|万个|万户|亿元|万元|万|亿|人次|人|户|个|处|项|类|家|例|岁|所|年|月|日|小时|分钟|秒|米|元|℃|km²|m²|km|cm|mm|kg|mg|kW|m³|m(?![a-zA-Z])))?")
TERM = re.compile(r"[A-Za-zα-ωΑ-Ω]+[₀-₉\d²³]*(?:[-_][A-Za-z\d]+)*")
CHARS = re.compile(r"[\x00-\x08\x0b-\x1f\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]")
NOTES = re.compile(r"待核验|待核实|待核对|待复核|暂勿投稿|工作稿|作者核对稿|请作者|建议作者|原图待核|原表待核|作为AI|此处需补|需进一步核实|仅供参考|请自行核实")
SIGNALS = re.compile(r"无显著|不显著|显著|相关|因果|导致|证明|可能|预计|估算|约|至少|不超过|超过|下降|上升|提高|降低|减少|增加|应当|必须|不得|不宜|仅有|尚未|未能")
HEAD = re.compile(r"^(首先|其次|再次|最后|第一[，、]|第二[，、]|第三[，、]|[一二三四五]是|此外|同时|值得注意的是|综上所述|结果表明|研究表明|本文通过|本文基于|本研究通过|通过|基于)")
CUES = {
    "预告后再列举":r"(?:以下|下列|主要|包括|存在|从|在).{0,10}(?:[一二三四五六七八九十\d]+[个项点]?(?:方面|层面|环节|局限|问题|改进|特点|维度)).{0,20}(?:首先|一是|[（(]1[）)]|[：:])",
    "抽象动作":r"(?:进行|开展|实现|加以|作出|予以).{0,10}(?:的分析|的研究|的构建|的提升|的优化|的评价|的探讨|的测算|的验证)",
    "检查空泛收束":r"(?:具有.{0,8}(?:重要|深远|重大|积极).{0,4}意义|提供.{0,12}(?:理论支撑|有力支撑|有益借鉴|重要参考)|奠定.{0,6}基础|不言而喻|综上所述|由此可见|值得注意的是)",
    "检查修饰语层次":r"(?:[\u4e00-\u9fff]{1,8}的){3}[\u4e00-\u9fff]{1,6}",
    "排比或连续列举":r"(?:一是.{2,120}二是|首先.{2,120}其次|既.{1,50}又.{1,50}还|不仅.{1,60}而且.{1,60}更)",
}

def doc(blob):
    with ZipFile(io.BytesIO(blob)) as z:
        if len(set(z.namelist())) != len(z.namelist()):
            raise ValueError("DOCX 含重名部件，须人工处理")
        parts={n:hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n!=MAIN}
        raw=z.read(MAIN)
    root=ET.fromstring(raw)
    nodes=list(root.iter(W+'t'))
    positions={n:i for i,n in enumerate(nodes)}
    rows={}
    tail=False
    paragraphs=root.find(W+'body').findall(W+'p')
    start=next((i for i,p in enumerate(paragraphs,1) if re.match(r'^\s*(?:[【\[]?摘\s*要|Abstract)', ''.join(n.text or '' for n in p.iter(W+'t')),re.I)),1)
    for pno,p in enumerate(paragraphs,1):
        alltext=''.join(n.text or '' for n in p.iter(W+'t'))
        s=alltext.strip()
        if TAIL.match(s):tail=True
        style=p.find('./'+W+'pPr/'+W+'pStyle')
        sty=style.get(W+'val','') if style is not None else ''
        lock=tail or pno<start or not s or LABEL.match(s) or re.search('heading|caption|title|标题|题注|toc',sty,re.I)
        if (len(s)<32 and not (len(s)>=12 and s.endswith(('。','：','！','？')))) and not re.match(r'^(?:摘要|摘\s*要|Abstract)',s):lock=True
        if alltext.strip().startswith(('【关键词】','【关键字】','[关键词]','[关键字]')):lock=True
        if any(n.tag.split('}')[-1] in ('ins','del','moveFrom','moveTo','fldChar','instrText','fldSimple','drawing','pict','oMath','oMathPara','object','txbxContent') for n in p.iter()):lock=True
        slots={}
        if not lock:
            for r in p.findall(W+'r'):
                if r.find('.//'+W+'vertAlign') is not None:continue
                for n in r.findall(W+'t'):
                    st=n.text or ''
                    if len(st.strip())>=6 and not CITE.fullmatch(st) and not re.fullmatch(r'[\s\d\W]+',st):
                        slots[positions[n]]=st
        if slots:rows[pno]=(s,slots)
    return raw,rows,parts,nodes

def scan(rows):
    result=[]
    earlier=[]
    for p,(s,slots) in rows.items():
        hints={}
        for label,pattern in CUES.items():
            m=re.search(pattern,s)
            if m:hints[label]=m[0][:55]
        heads=[m[1] for q in re.split(r'[。！？；]',s) if (m:=HEAD.match(q.strip()))]
        if len(heads)>=2:hints['句首连接或框架重复']=heads
        m=HEAD.match(s)
        if m:
            for pn,t in earlier[-2:]:
                a=HEAD.match(t)
                if a and (a[1]==m[1] or (a[1] in ('首先','其次','再次','一是','二是') and m[1] in ('其次','再次','最后','二是','三是'))):
                    hints['邻段同类起笔']=pn
        sentences=[q for q in re.split(r'[。！？]',s) if q.strip()]
        if any(len(q)>85 and len(re.findall(r'[，；：]',q))>=4 for q in sentences):
            hints['检查长句中的主语和分句关系']=True
        for pn,t in earlier[-3:]:
            common=next((s[j:j+16] for j in range(min(len(s)-15,2000)) if s[j:j+16] in t),None)
            if common:hints['核对邻段重复，术语可保留']=[pn,common]
        earlier.append((p,s))
        result.append(dict(paragraph=p,preview=s[:34],review=hints,slots=list(slots)))
    return result

def inspect_change(old,new,terms):
    problems=[]
    for name,rx in [('数字或单位',NUM),('引文',CITE),('字母术语或变量',TERM),('数学符号',re.compile(r'[≥≤<>＝=±×÷≈≠∑√²³∈∝∞∫∆∇]'))]:
        if rx.findall(old)!=rx.findall(new):problems.append(name)
    for name,rx in [('新增编辑提示',NOTES),('异常字符',CHARS)]:
        if Counter(rx.findall(new))-Counter(rx.findall(old)):problems.append(name)
    if any(old.count(t)!=new.count(t) for t in terms):problems.append('指定术语')
    if not new.strip():problems.append('清空文字')
    if re.findall(r'^\s+|\s+$',old)!=re.findall(r'^\s+|\s+$',new):problems.append('首尾空白')
    return problems

def audit(old,new,terms):
    x,rows,parts,nodes=doc(old)
    y,_,other,updated=doc(new)
    locked=[]
    changed=set()
    flags=[]
    if parts!=other:locked.append('非正文部件变化（检查页眉、页脚、图片、样式和批注）')
    def structure(raw):
        return TOKEN.sub(lambda m:m[0][:m.start(1)-m.start()]+b'</w:t>',raw)
    if structure(x)!=structure(y):locked.append('XML 结构或格式变化（含颜色、域和公式）')
    if len(nodes)!=len(updated) or any(len(TOKEN.findall(b))!=len(nodes) for b in (x,y)):
        return dict(blocked=locked+['文本节点无法逐一对应'],changed=[],review=[])
    editable={i:p for p,(_,slots) in rows.items() for i in slots}
    for i,(a,b) in enumerate(zip(nodes,updated)):
        t,u=a.text or '',b.text or ''
        if t==u:continue
        if i not in editable:
            locked.append(f'受保护文字槽 {i} 被改动')
            continue
        p=editable[i]
        changed.add(p)
        err=inspect_change(t,u,terms)
        if err:locked.append(f'段{p} 槽{i} '+','.join(err))
        if re.findall(r'“[^”]+”|「[^」]+」|《[^》]+》',t)!=re.findall(r'“[^”]+”|「[^」]+」|《[^》]+》',u):
            flags.append(dict(paragraph=p,slot=i,check='引号或书名号内容变化，逐句核实有无直接引语或专名'))
        if NUM.search(t):
            def contexts(s):
                return [s[max(0,m.start()-6):m.end()+4] for m in NUM.finditer(s)]
            if contexts(t)!=contexts(u):
                flags.append(dict(paragraph=p,slot=i,check='核对数值所指对象、条件与分母',before=contexts(t),after=contexts(u)))
        if Counter(SIGNALS.findall(t))!=Counter(SIGNALS.findall(u)):
            flags.append(dict(paragraph=p,slot=i,before=SIGNALS.findall(t),after=SIGNALS.findall(u)))
    return dict(blocked=locked,changed=sorted(changed),review=flags)

def patch(blob,changes,terms):
    raw,rows,_,nodes=doc(blob)
    allowed={str(i):txt for _,slots in rows.values() for i,txt in slots.items()}
    if changes['sha256']!=hashlib.sha256(blob).hexdigest():raise ValueError('稿本已变化，重新扫描')
    repl=changes['replacements']
    if not repl or any(k not in allowed or not isinstance(v,str) for k,v in repl.items()):
        raise ValueError('替换项为空、文字槽受保护或编号无效')
    pos=list(TOKEN.finditer(raw))
    if len(pos)!=len(nodes):raise ValueError('当前 DOCX 需单独处理文本节点')
    for key in sorted(repl,key=int,reverse=True):
        a,b=pos[int(key)].span(1)
        raw=raw[:a]+escape(repl[key]).encode()+raw[b:]
    buf=io.BytesIO()
    with ZipFile(io.BytesIO(blob)) as z, ZipFile(buf,'w') as out:
        for item in z.infolist():
            out.writestr(item,raw if item.filename==MAIN else z.read(item))
    content=buf.getvalue()
    return content,audit(blob,content,terms)

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    g=p.add_mutually_exclusive_group()
    g.add_argument('--compare',type=Path)
    g.add_argument('--apply',type=Path)
    p.add_argument('--output',type=Path)
    p.add_argument('--term',action='append',default=[])
    p.add_argument('--slots',action='store_true')
    a=p.parse_args()
    if bool(a.apply)!=bool(a.output):p.error('--apply 需配合 --output 使用')
    blob=a.source.read_bytes()
    if a.compare:
        res=audit(blob,a.compare.read_bytes(),a.term)
    elif a.apply:
        if a.output.suffix.lower()!='.docx':p.error('输出限新 DOCX 副本')
        content,res=patch(blob,json.loads(a.apply.read_text(encoding='utf-8-sig')),a.term)
        if not res['blocked'] and res['changed']:
            with a.output.open('xb') as dest:dest.write(content)
            res['copy']=str(a.output)
        elif not res['blocked']:res['blocked'].append('无文字变化')
    else:
        _,rows,_,_=doc(blob)
        res={'sha256':hashlib.sha256(blob).hexdigest(),'paragraphs':scan(rows)}
        if a.slots:res['slots']={i:t for _,slots in rows.values() for i,t in slots.items()}
    print(json.dumps(res,ensure_ascii=False,indent=2))
    if res.get('blocked'):raise SystemExit(2)
if __name__=='__main__':main()
