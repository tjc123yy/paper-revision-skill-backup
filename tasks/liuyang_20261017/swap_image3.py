# -*- coding: utf-8 -*-
"""Replace word/media/image3.png (图4.1) in the docx with the redrawn version."""
import shutil
import zipfile

DOCX = r'刘杨\刘杨-论文10.17_已修改.docx'
NEW_IMG = r'work\imgdiff\image3_new.png'
TMP = r'work\tmp_replace.docx'

with zipfile.ZipFile(DOCX, 'r') as zin:
    names = zin.namelist()
    assert 'word/media/image3.png' in names
    with zipfile.ZipFile(TMP, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'word/media/image3.png':
                data = open(NEW_IMG, 'rb').read()
            zout.writestr(item, data)

shutil.move(TMP, DOCX)
print('replaced image3 in', DOCX)
