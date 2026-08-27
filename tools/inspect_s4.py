import zipfile, re
for f in ['work/merged_s4.docx', 'work/merged_s5.docx']:
    with zipfile.ZipFile(f) as z:
        xml = z.read('word/document.xml').decode('utf-8')
    paras = re.findall(r'<w:p[ >].*?</w:p>', xml, re.S)
    print('====', f, 'paragraphs:', len(paras))
    for p in paras:
        if '系统边界' in p or '运行环境' in p:
            style = re.search(r'<w:pStyle w:val="([^"]*)"', p)
            ol = re.search(r'<w:outlineLvl w:val="([^"]*)"', p)
            txt = re.sub(r'<[^>]+>', '', p)
            print(' STYLE=', style.group(1) if style else None,
                  ' OUTLINE=', ol.group(1) if ol else None,
                  ' TEXT=', txt[:34])
