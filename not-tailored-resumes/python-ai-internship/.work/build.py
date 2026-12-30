from docx import Document
from docx.shared import Pt,Mm,RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
d=Document()
s=d.sections[0]
s.page_width=Mm(210);s.page_height=Mm(297)
s.left_margin=s.right_margin=Mm(17)
s.top_margin=Mm(17);s.bottom_margin=Mm(13)
navy='152C41';teal='006664';ink='243749'
n=d.styles['Normal'];n.font.name='Calibri';n.font.size=Pt(11.5)
d.core_properties.author='Harshit Joshi';d.core_properties.title='Harshit Joshi | Python Intern'
def para(before=0,after=0,line=15,style='Normal'):
 p=d.add_paragraph(style=style)
 f=p.paragraph_format;f.space_before=Pt(before);f.space_after=Pt(after);f.line_spacing=Pt(line)
 f.tab_stops.add_tab_stop(Mm(175.5),WD_TAB_ALIGNMENT.RIGHT)
 return p
def add(t,b=False,z=11.5,c=ink,url=None):
 r=p.add_run(t);r.bold=b;r.font.name='Calibri';r.font.size=Pt(z);r.font.color.rgb=RGBColor.from_string(c)
 if url:
  h=OxmlElement('w:hyperlink');h.set(qn('r:id'),p.part.relate_to(url,RT.HYPERLINK,is_external=True));h.append(r._r);p._p.append(h)
def section(t):
 global p
 p=para(10,4,18,'Heading 1');add(t.upper(),True,11.5,teal)
 border=OxmlElement('w:pBdr');bot=OxmlElement('w:bottom')
 for k,v in dict(val='single',sz='5',color='ACCBCA',space='1').items():bot.set(qn('w:'+k),v)
 border.append(bot);p._p.get_or_add_pPr().append(border)
def entry(t,date):
 global p
 p=para(5,2,16);add(t,True,12,navy);add('\t'+date,False,11,'405969')
def bullet(t):
 global p
 p=para(2,2,15,'List Bullet');p.paragraph_format.left_indent=Pt(15);p.paragraph_format.first_line_indent=Pt(-15);add(t)
p=para(line=34);add('Harshit Joshi',True,28,navy)
p=para(0,3,18);add('Python Intern  |  Vortizo AI',True,13,teal)
p=para();add('Dehradun, India    |    +91 9119755165    |    ',False,11);add('24ce44@doonuniversity.ac.in',False,11,teal,'mailto:24ce44@doonuniversity.ac.in')
p=para()
for i,t in enumerate(['github.com/harsh1t-josh1','linkedin.com/in/harshit-joshi']):
 if i:add('    |    ')
 add(t,False,11,teal,'https://'+t)
p=para(8);add('Third-year CS student with experience in Python programming, data analysis and computer vision.\nEager to learn from a remote team and contribute to software development and model testing.')
section('Education')
entry('Doon University, Dehradun','2024 - 2028 (expected)')
p=para();add('B.Tech in Computer Science and Engineering, third year');add('\tCGPA 8.56/10',True)
section('Technical Skills')
for a,b in [('Languages','Python, Java, C++, SQL'),('Databases','MySQL, PostgreSQL, MongoDB (NoSQL)'),('AI/ML','Machine Learning, Data Science, Computer Vision, OpenCV, YOLOv8, ResNet50'),('Operating Systems & Tools','Linux, Git, GitHub'),('Additional interests','Cybersecurity')]:
 p=para(1);add(a+'    ',True,11.5,navy);add(b)
section('Professional Experience')
p=para(3,2,16);add('DRDO, IRDE | Dehradun',True,12,navy)
for t,v in [('Computer Vision Trainee','Oct 2025 - Jan 2026'),('Computer Vision Intern','Aug 2025')]:
 p=para(1,1);add(t,True);add('\t'+v,False,11)
bullet('Processed images in Python with OpenCV and applied false color to visualize X-ray images.')
bullet('Applied high dynamic range (HDR) techniques to enhance detail in low-light and high-contrast images.')
bullet('Applied transformer-based image denoising and tested models under varied recording conditions.')
section('Selected Projects')
entry('Road Accident Detection in CCTV Footage','Python, YOLOv8')
bullet('Identified class imbalance in CCTV datasets from Roboflow and Kaggle. Found that YOLOv8 overfit to car-to-car collisions.')
bullet('Improved class balance by annotating and augmenting images of less common accident types. Removed categories with too few samples, retrained YOLOv8 and evaluated detections by category.')
entry('Medical Image Analysis','YOLO, ResNet50')
bullet('Trained and refined YOLO models on annotated brain MRI scans to locate tumors.')
bullet('Adapted ResNet50 through transfer learning to classify clinical images for signs of oral cancer.')
entry('E-commerce Customer Analysis','Python')
bullet('Cleaned transaction data and explored purchasing patterns across customers.')
entry('AdvoIn | Legal technology platform','In development')
bullet('Developing a platform that explains legal concepts and helps users find advocates.')
section('Achievements')
p=para(3);add('Winner',True,11.5,navy);add(' – Government of India Aadhaar Data Science Hackathon')
p=para(2);add('First Prize',True,11.5,navy);add(' – Doon University Hackathon (two separate events)')
d.save('Harshit_Joshi_Python_Intern.docx')




