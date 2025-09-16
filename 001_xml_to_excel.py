#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import xml.etree.ElementTree as ET
from datetime import datetime
from openpyxl import Workbook

EN_XML = "strings_Gallery_en.xml"
ZH_XML = "strings_Gallery_zh.xml"
XLSX_OUT = "extract_%s.xlsx" % datetime.now().strftime("%Y%m%d_%H%M%S")

NS = {'xliff': 'urn:oasis:names:tc:xliff:document:1.2'}
_Q = lambda tag: f"{{{NS['xliff']}}}{tag}"

def extract_text(elem):
    parts = [elem.text or '']
    for child in elem:
        if child.tag == _Q('g'):
            parts.append(f'<xliff:g id="{child.get("id", "")}">{child.text or ""}</xliff:g>')
            parts.append(child.tail or '')
        else:
            parts.append(extract_text(child))
            parts.append(child.tail or '')
    return ''.join(parts).strip()

def parse(xml_file):
    tree = ET.parse(xml_file)
    root = tree.getroot()
    out = []
    for e in root.findall('string'):
        out.append((e.get('name'), e.get('msgid', ''), extract_text(e), 'string'))
    for arr in root.findall('string-array'):
        arr_name = arr.get('name')
        for item in arr.findall('item'):
            key = f"{arr_name}[{item.get('msgid', '')}]"
            out.append((key, '', extract_text(item), 'string-array-item'))
    for plu in root.findall('plurals'):
        plu_name = plu.get('name')
        for it in plu.findall('item'):
            key = f"{plu_name}[{it.get('quantity')}][{it.get('msgid', '')}]"
            out.append((key, '', extract_text(it), 'plurals-item'))
    return out

def main():
    en_list = parse(EN_XML)
    try:
        zh_list = parse(ZH_XML)
    except FileNotFoundError:
        zh_list = []
    zh_dict = {(k, mid): v for k, mid, v, _ in zh_list}

    wb = Workbook()
    ws = wb.active
    ws.title = 'Strings'
    ws.append(['name', 'msgid', 'english', 'chinese', 'type'])
    for name, mid, eng, typ in en_list:
        ws.append([name, mid or '', eng, zh_dict.get((name, mid), ''), typ])
    wb.save(XLSX_OUT)
    print('→ 已生成', XLSX_OUT)

if __name__ == '__main__':
    main()