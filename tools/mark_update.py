# -*- coding: utf-8 -*-
"""设置 docx 打开时自动提示更新域（目录、页码）。用法: python mark_update.py 文件.docx"""
import sys, zipfile, shutil, re
from pathlib import Path

f = Path(sys.argv[1])
tmp = f.with_suffix('.tmp.docx')
with zipfile.ZipFile(f) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.namelist():
        data = zin.read(item)
        if item == 'word/settings.xml':
            s = data.decode('utf-8')
            if 'w:updateFields' not in s:
                s = re.sub(r'(<w:settings[^>]*>)', r'\1<w:updateFields w:val="true"/>', s, count=1)
            data = s.encode('utf-8')
        zout.writestr(item, data)
shutil.move(str(tmp), str(f))
print('OK: updateFields=true')
