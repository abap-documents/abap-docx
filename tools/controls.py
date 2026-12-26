"""Offline inspection and filling of tagged Word content controls. Trusted templates only."""
import argparse, datetime, json, re, zipfile
from pathlib import Path
from xml.dom import minidom as dom

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
V='http://schemas.microsoft.com/office/word/2010/wordml'

def child(node,name,ns=W):
    return next((x for x in node.childNodes if x.namespaceURI==ns and x.localName==name),None)

def transform(xml,values,part):
    if b'<!DOCTYPE' in xml.upper():raise ValueError('DOCTYPE')
    doc=dom.parseString(xml)
    report=[]
    for box in doc.getElementsByTagNameNS(W,'sdt'):
        props=child(box,'sdtPr')
        body=child(box,'sdtContent')
        tag=child(props,'tag') if props else None
        name=tag.getAttributeNS(W,'val') if tag else ''
        kind='rich'
        if props:
            for k in ('text','date','dropDownList','comboBox'):
                if child(props,k):kind=k
            if child(props,'checkbox',V):kind='checkbox'
        row=dict(part=part,tag=name,kind=kind)
        report.append(row)
        if not name or body is None:row['warning']='Missing tag or body'
        elif child(props,'dataBinding') or body.getElementsByTagNameNS(W,'sdt'):
            row['warning']='Bound or nested parent control'
        elif not body.getElementsByTagNameNS(W,'t'):row['warning']='Missing display text'
        elif kind=='rich':row['warning']='Unsupported rich control'
        if not name or name not in values:continue
        if 'warning' in row:raise ValueError((name,row['warning']))
        value=values[name]
        if kind=='checkbox':
            if type(value)!=bool:raise ValueError(name)
            node=child(props,'checkbox',V)
            flag=child(node,'checked',V)
            if not flag:raise ValueError('Missing checkbox state')
            attr=flag.getAttributeNodeNS(V,'val')
            if not attr:raise ValueError('Missing checkbox value')
            attr.value='1' if value else '0'
            symbol=child(node,'checkedState' if value else 'uncheckedState',V)
            value=chr(int(symbol.getAttributeNS(V,'val'),16)) if symbol else ('☒' if value else '☐')
        if not isinstance(value,str) or len(value)>4096 or re.search(r'[\x00-\x1f]',value):raise ValueError(name)
        if kind=='date':
            date=datetime.date.fromisoformat(value)
            node=child(props,'date')
            attr=node.getAttributeNodeNS(W,'fullDate')
            if not attr:raise ValueError('Missing date attribute')
            attr.value=date.isoformat()+'T00:00:00Z'
        if kind=='dropDownList':
            choices={n.getAttributeNS(W,'value'):n.getAttributeNS(W,'displayText')
                     for n in child(props,kind).getElementsByTagNameNS(W,'listItem')}
            if value not in choices:raise ValueError((name,'Unknown choice'))
            value=choices[value] or value
        for i,node in enumerate(body.getElementsByTagNameNS(W,'t')):
            while node.firstChild:node.removeChild(node.firstChild)
            if i==0:
                node.appendChild(doc.createTextNode(value))
                # without it Word drops the blanks at the start and the end
                if value!=value.strip():node.setAttribute('xml:space','preserve')
        marker=child(props,'showingPlcHdr')
        if marker:props.removeChild(marker)
        row['changed']=True
    return (doc.toxml(encoding='UTF-8') if any(r.get('changed') for r in report) else xml),report

def process(source,target=None,values=None):
    rows=[]; parts={}
    with zipfile.ZipFile(source) as package:
        entries=package.infolist()
        if len(entries)>2000 or sum(e.file_size for e in entries)>32000000:raise ValueError('Size limit')
        for e in entries:
            if e.filename in parts:raise ValueError('Duplicate part')
            data=package.read(e)
            if re.fullmatch(r'word/(document|header\d+|footer\d+)\.xml',e.filename):
                data,found=transform(data,values or {},e.filename)
                rows.extend(found)
            parts[e.filename]=data
    extra=set(values or {})-{r['tag'] for r in rows if r.get('changed')}
    if extra:raise ValueError(('Unknown tags',sorted(extra)))
    if target:
        with zipfile.ZipFile(target,'x',zipfile.ZIP_DEFLATED) as out:
            for path,data in parts.items():out.writestr(path,data)
    return rows

if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('source')
    cli.add_argument('--output')
    cli.add_argument('--values',type=Path)
    args=cli.parse_args()
    print(json.dumps(process(args.source,args.output,json.loads(args.values.read_text(encoding='utf-8')) if args.values else {}),indent=2))
