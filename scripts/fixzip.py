"""Post-process a pptxgenjs file: drop folder entries and the unused notes master /
notes slides (PowerPoint 2007 rejects pptxgenjs's notes-master ordering)."""
import zipfile, os, re, sys
p = sys.argv[1]; tmp = p + '.tmp'
with zipfile.ZipFile(p) as zi, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in zi.infolist():
        f = it.filename
        if f.endswith('/') or f.startswith('ppt/notesMasters/') or f.startswith('ppt/notesSlides/'):
            continue
        d = zi.read(f)
        if f == 'ppt/presentation.xml':
            d = re.sub(rb'<p:notesMasterIdLst>.*?</p:notesMasterIdLst>', b'', d)
        elif f == 'ppt/_rels/presentation.xml.rels':
            d = re.sub(rb'<Relationship [^>]*notesMaster[^>]*/>', b'', d)
        elif f.startswith('ppt/slides/_rels/'):
            d = re.sub(rb'<Relationship [^>]*notesSlide[^>]*/>', b'', d)
        elif f.startswith('ppt/slides/slide') and f.endswith('.xml'):
            # pptxgenjs writes one <a:pPr> per run when a paragraph mixes formats;
            # the schema allows only one, before the first run. Keep the first.
            def one_ppr(m):
                para = m.group(0)
                seen = [False]
                def drop(mm):
                    if seen[0]:
                        return b''
                    seen[0] = True
                    return mm.group(0)
                return re.sub(rb'<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>', drop, para, flags=re.S)
            d = re.sub(rb'<a:p>.*?</a:p>', one_ppr, d, flags=re.S)
        elif f == '[Content_Types].xml':
            d = re.sub(rb'<Override [^>]*(notesMaster|notesSlide)[^>]*/>', b'', d)
        zo.writestr(it, d)
os.replace(tmp, p); print('cleaned', p)
