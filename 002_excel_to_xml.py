#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import xml.etree.ElementTree as ET
from datetime import datetime
from openpyxl import load_workbook
import re

EXCEL_IN = "extract_20250916_161741.xlsx"
EN_XML = "strings_Gallery_en.xml"
ZH_XML = "strings_Gallery_zh_%s.xml" % datetime.now().strftime("%Y%m%d_%H%M%S")

def load_xlsx():
    ws = load_workbook(EXCEL_IN).active
    trans = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if len(row) >= 4 and row[0] and row[3]:
            trans[(row[0], row[1] or '')] = row[3].strip()
    return trans

def prettify_element(elem, level=0):
    indent = "\n" + level * "    "
    if len(elem):
        if not elem.text or not elem.text.strip():
            elem.text = indent + "    "
        for child in elem:
            prettify_element(child, level + 1)
            if not child.tail or not child.tail.strip():
                child.tail = indent
    if level and (not elem.tail or not elem.tail.strip()):
        elem.tail = indent
    
def build():
    trans = load_xlsx()
    tree = ET.parse(EN_XML)
    root = tree.getroot()

    # --------- 第一轮：就地改文本 ---------
    for e in root.iter('string'):
        key = (e.get('name'), e.get('msgid', ''))
        if key in trans:
            e.text = trans[key]

    for arr in root.iter('string-array'):
        arr_name = arr.get('name')
        for item in arr.iter('item'):
            key = f"{arr_name}[{item.get('msgid', '')}]"
            if (key, '') in trans:
                item.text = trans[(key, '')]

    for plu in root.iter('plurals'):
        plu_name = plu.get('name')
        for it in plu.iter('item'):
            key = f"{plu_name}[{it.get('quantity')}][{it.get('msgid', '')}]"
            if (key, '') in trans:
                it.text = trans[(key, '')]

    # --------- 第二轮：按原顺序、原缩进写出 ---------
    with open(ZH_XML, 'w', encoding='utf-8') as f:
        f.write('<?xml version="1.0" encoding="UTF-8"?>\n')
        f.write('<!--  Copyright (C) 2007 The Android Open Source Project\n\n')
        f.write('     Licensed under the Apache License, Version 2.0 (the "License");\n')
        f.write('     you may not use this file except in compliance with the License.\n')
        f.write('     You may obtain a copy of the License at\n\n')
        f.write('          http://www.apache.org/licenses/LICENSE-2.0\n\n')
        f.write('     Unless required by applicable law or agreed to in writing, software\n')
        f.write('     distributed under the License is distributed on an "AS IS" BASIS,\n')
        f.write('     WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.\n')
        f.write('     See the License for the specific language governing permissions and\n')
        f.write('     limitations under the License.\n -->\n\n')
        f.write('<resources xmlns:android="http://schemas.android.com/apk/res/android"\n')
        f.write('    xmlns:xliff="urn:oasis:names:tc:xliff:document:1.2">\n')

        for elem in root:
            # 拼属性：把 name/msgid/product... 全部原样带上
            attr = ' '.join([f'{k}="{v}"' for k, v in elem.attrib.items()])
            if elem.tag == 'string':
                text = (elem.text or '').replace('&lt;', '<').replace('&gt;', '>')
                f.write(f'    <string {attr}>{text}</string>\n')

            elif elem.tag == 'string-array':
                f.write(f'  <string-array {attr}>\n')          # 2 空格
                for item in elem:
                    a_item = ' '.join([f'{k}="{v}"' for k, v in item.attrib.items()])
                    txt = (item.text or '').replace('&lt;', '<').replace('&gt;', '>')
                    f.write(f'    <item {a_item}>{txt}</item>\n')  # 4 空格
                f.write('  </string-array>\n')

            elif elem.tag == 'plurals':
                attr_p = ' '.join([f'{k}="{v}"' for k, v in elem.attrib.items()])
                f.write(f'    <plurals {attr_p}>\n')
                for item in elem:
                    a_it = ' '.join([f'{k}="{v}"' for k, v in item.attrib.items()])
                    txt = (item.text or '').replace('&lt;', '<').replace('&gt;', '>')
                    f.write(f'        <item {a_it}>{txt}</item>\n')
                f.write('    </plurals>\n')

        f.write('</resources>\n')

    print('→ 已生成（属性完整 / 缩进与原版一致）', ZH_XML)

if __name__ == '__main__':
    build()
