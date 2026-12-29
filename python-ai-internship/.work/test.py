from docx import Document
from pypdf import PdfReader
from pathlib import Path
import re
base='Harshit_Joshi_Python_Intern'
d=Document(base+'.docx')
r=PdfReader(base+'.pdf')
assert len(r.pages)==1
t=r.pages[0].extract_text()
assert '\ufffd' not in t
norm=lambda s:re.sub(r'[\s•]','',s)
assert norm(t)==norm(''.join(p.text for p in d.paragraphs))
links=[a.get_object()['/A']['/URI'] for a in r.pages[0]['/Annots']]
assert set(links)=={a.target_ref for a in d.part.rels.values() if a.is_external}
print('Word and PDF text in identical order. Links:',links)

