#!/usr/bin/env python3
"""Local DOCX hyperlink inventory. Generated code licensed under MIT; no network."""
import argparse
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

def parse_xml(data):
    scan=data.replace(b'\x00',b'').upper()
    if b'<!DOCTYPE' in scan or b'<!ENTITY' in scan:raise ValueError('DTD et entités XML refusées')
    return ET.fromstring(data)

def extract(path):
    ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    if Path(path).stat().st_size>20_000_000:raise ValueError('Fichier trop volumineux')
    with zipfile.ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist())>40_000_000:raise ValueError('Archive décompressée trop volumineuse')
        if any('vbaproject' in n.lower() for n in z.namelist()):raise ValueError('Projet VBA refusé')
        doc=parse_xml(z.read('word/document.xml'));rels={}
        if 'word/_rels/document.xml.rels' in z.namelist():
            for r in parse_xml(z.read('word/_rels/document.xml.rels')):
                if r.get('Type','').endswith('/hyperlink') and r.get('TargetMode')=='External' and r.get('Target','').startswith(('https://','http://')):rels[r.get('Id')]=r.get('Target')
        paragraphs=[];links=[]
        for p in doc.findall('.//w:p',ns):
            text=''.join(n.text or '' for n in p.findall('.//w:t',ns))
            if text.strip():paragraphs.append(text)
            for a in p.findall('.//w:hyperlink',ns):
                target=rels.get(a.get('{'+ns['r']+'}id'))
                if target:links.append({'url':target,'anchor':''.join(t.text or '' for t in a.findall('.//w:t',ns)),'passage':text})
        return {'title':paragraphs[0] if paragraphs else '', 'paragraphs':paragraphs,'links':links,'limits':['Champs Word, notes, commentaires et URL en texte simple non analysés.']}

if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('file');args=parser.parse_args()
    print(json.dumps(extract(args.file),ensure_ascii=False,indent=2))
