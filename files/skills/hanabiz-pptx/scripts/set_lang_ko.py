"""Set proofing language to Korean (ko-KR, altLang en-US) on every text run of a deck.

Covers slides, tables, notes, layouts, masters and presentation.xml defaults.
Usage: python set_lang_ko.py in.pptx [out.pptx]   (no out = rewrite in place)
"""
import re
import shutil
import sys
import tempfile
import zipfile

PARTS = re.compile(r'ppt/((slides|notesSlides|slideLayouts|slideMasters|notesMasters)/[^/]+\.xml|presentation\.xml)$')
TAG = re.compile(r'<a:(rPr|endParaRPr|defRPr)\b([^>]*?)(/?)>')
BARE_RUN = re.compile(r'<a:r>(\s*)<a:t>')  # run with no rPr
LANG = 'lang="ko-KR" altLang="en-US"'


def fix_tag(m):
    attrs = re.sub(r'\s(lang|altLang)="[^"]*"', '', m.group(2))
    return f'<a:{m.group(1)} {LANG}{attrs}{m.group(3)}>'


def fix_xml(xml):
    xml = BARE_RUN.sub(rf'<a:r>\1<a:rPr {LANG}/><a:t>', xml)
    return TAG.sub(fix_tag, xml)


def not_korean(xml):
    """Count rPr-type tags whose lang is missing or not ko-KR."""
    return sum(1 for m in TAG.finditer(xml) if 'lang="ko-KR"' not in m.group(2)) + len(BARE_RUN.findall(xml))


def main(src, dst):
    tmp = tempfile.mktemp(suffix='.pptx')
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if PARTS.search(item.filename):
                data = fix_xml(data.decode('utf-8')).encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, dst)
    # self-check
    with zipfile.ZipFile(dst) as z:
        left = sum(not_korean(z.read(n).decode('utf-8')) for n in z.namelist() if PARTS.search(n))
    print(f'{dst}: 한국어 아닌 곳 {left}')
    assert left == 0


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else sys.argv[1])
