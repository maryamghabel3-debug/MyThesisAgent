# -*- coding: utf-8 -*-
"""Rebuild the docx from /tmp/v40x and validate every XML part is well-formed."""
import os, zipfile
from xml.dom import minidom
from xml.parsers.expat import ExpatError

SRC_DIR = '/tmp/v40x'
OUT = '/home/user/MyThesisAgent/data/thesis_maryam_reviewed_v41_pink_reviewed.docx'
ORIG = '/home/user/MyThesisAgent/data/thesis_maryam_reviewed_v40_chapter_opener_and_title_only.docx'

zin = zipfile.ZipFile(ORIG)
names = zin.namelist()

bad = []
for n in names:
    if n.endswith('.xml') or n.endswith('.rels'):
        p = os.path.join(SRC_DIR, n)
        try:
            minidom.parse(p)
        except ExpatError as e:
            bad.append((n, str(e)[:140]))
print('parts:', len(names), 'malformed:', bad)

with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for n in names:
        path = os.path.join(SRC_DIR, n)
        if os.path.exists(path):
            z.writestr(n, open(path, 'rb').read())
print('written', OUT, os.path.getsize(OUT))

# reopen sanity
z2 = zipfile.ZipFile(OUT)
print('testzip:', z2.testzip(), 'members:', len(z2.namelist()))
