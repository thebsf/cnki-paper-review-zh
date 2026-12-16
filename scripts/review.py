"""Read-only CNKI report summary and DOCX change inventory. No network."""
import argparse, hashlib, json, re
from collections import Counter
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

def report(path):
    import pdfplumber
    with pdfplumber.open(path) as f:
        h = re.sub(r'\s+', '', f.pages[0].extract_text() or '')
        def field(p):
            m = re.search(p, h)
            return m[1] if m else None
        pct = field(r'AI特征值[:：](\d+(?:\.\d+)?)%')
        sig = field(r'AI特征字符数[:：]([\d,]+)')
        total = field(r'总字符数[:：]([\d,]+)')
        if not (pct and sig and total and 'AIGC' in h):
            raise ValueError('未识别全文报告首页。请看原页并确认版式或使用 OCR，不得补猜。')
        n, d = [int(x.replace(',','')) for x in (sig,total)]
        if not 0 <= n <= d or d == 0 or abs(100*n/d-float(pct)) > .051:
            raise ValueError('首页数字不一致，须目视复核')
        # Keep cell boundaries, particularly for multi-digit fragment IDs.
        spans = re.findall(r'片段\s*(\d+)\s+([\d,]+)\s+(显著|疑似)\s+([\d.]+)%', f.pages[0].extract_text())
        bands = []
        for page in f.pages[1:]:
            for c in page.chars:
                if not c['upright'] or not c['text'].strip(): continue
                color = c.get('non_stroking_color')
                red = isinstance(color,(list,tuple)) and len(color)==3 and color[0]>.8 and max(color[1:])<.2
                if not bands or bands[-1]['red'] != red:
                    bands.append(dict(red=red,start=page.page_number,txt=''))
                b=bands[-1]
                b.update(end=page.page_number,txt=b['txt']+c['text'])
        anchors=[(b['start'],b['end'],b['txt'][:22],b['txt'][-22:]) for b in bands if b['red'] and len(b['txt'])>=8]
        return dict(AI特征值=pct+'%',显著字符=n,总字符=d,首页片段=spans,
                    首页显著合计吻合=sum(int(s[1].replace(',','')) for s in spans if s[2]=='显著')==n,
                    红色候选起止页和首尾=anchors,说明='仅供定位。核对原页图例、水印、跨页和表格。不得按颜色统计字符。')

def inventory(file):
    W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    M='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
    with ZipFile(file) as z:
        media=sorted(hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith('word/media/') and not n.endswith('/'))
        root=ET.fromstring(z.read('word/document.xml'))
    text=lambda p: ''.join(t.text or '' for t in p.iter() if t.tag in (W+'t',M+'t'))
    pars=[text(p) for p in root.iter(W+'p')]
    body='\n'.join(pars)
    return {'图像哈希':media,'公式':[text(x) for x in root.iter(M+'oMath')],
            '表格内容哈希':[hashlib.sha256(json.dumps([text(c) for c in t.iter(W+'tc')],ensure_ascii=False).encode()).hexdigest() for t in root.iter(W+'tbl')],
            '引用':re.findall(r'\[[0-9,，\-–、 ]+\]',body),'数字':re.findall(r'[+\-−]?\d+(?:\.\d+)?[%‰]?',body),
            '域指令':[x.text or '' for x in root.iter(W+'instrText')]}
def diff(a,b):
    old,new=inventory(a),inventory(b)
    return {k:{'原数量':len(v),'新数量':len(new[k]),'顺序及内容一致':v==new[k],
               '减少':list((Counter(v)-Counter(new[k])).elements()),'增加':list((Counter(new[k])-Counter(v)).elements())}
            for k,v in old.items()}
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--pdf',type=Path)
    p.add_argument('--compare',type=Path,nargs=2,metavar=('OLD','NEW'))
    a=p.parse_args()
    if not a.pdf and not a.compare:p.error('需要 --pdf 或 --compare')
    result={}
    if a.pdf:result['报告']=report(a.pdf)
    if a.compare:result['差异']=diff(*a.compare)
    print(json.dumps(result,ensure_ascii=False,indent=2))
