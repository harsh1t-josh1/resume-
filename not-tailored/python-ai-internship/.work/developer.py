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
d.core_properties.author='Harshit Joshi';d.core_properties.title='Harshit Joshi | Python Developer Intern'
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
 p=para(7,2,17,'Heading 1');add(t.upper(),True,11.5,teal)
 border=OxmlElement('w:pBdr');bot=OxmlElement('w:bottom')
 for k,v in dict(val='single',sz='5',color='ACCBCA',space='1').items():bot.set(qn('w:'+k),v)
 border.append(bot);p._p.get_or_add_pPr().append(border)
def entry(t,date):
 global p
 p=para(3,1,16);add(t,True,12,navy);add('\t'+date,False,11,'405969')
def bullet(t):
 global p
 p=para(1,1,15,'List Bullet');p.paragraph_format.left_indent=Pt(15);p.paragraph_format.first_line_indent=Pt(-15);add(t)
p=para(line=34);add('Harshit Joshi',True,28,navy)
p=para(0,3,18);add('Python Developer Intern',True,13,teal)
p=para();add('Dehradun, India    |    +91 9119755165    |    ',False,11);add('24ce44@doonuniversity.ac.in',False,11,teal,'mailto:24ce44@doonuniversity.ac.in')
p=para()
for i,t in enumerate(['github.com/harsh1t-josh1','linkedin.com/in/harshit-joshi']):
 if i:add('    |    ')
 add(t,False,11,teal,'https://'+t)
p=para(8);add('Computer science student experienced in Python development, SQL and model testing. Interested in software maintenance, debugging and technical documentation.')
section('Education')
entry('Doon University, Dehradun','2024 - 2028 (expected)')
p=para();add('B.Tech in Computer Science and Engineering, third year');add('\tCGPA 8.56/10',True,12,teal)
section('Technical Skills')
for a,b in [('Languages','Python, SQL, Java, C++, C'),('Development tools','Git, GitHub, Linux, VS Code, Jupyter'),('Databases','PostgreSQL, MySQL, MongoDB'),('Python libraries','Pandas, NumPy, OpenCV, PyTorch, Streamlit, Matplotlib, Seaborn'),('Machine learning','Computer vision, model testing, YOLOv8, ResNet50')]:
 p=para(1);add(a+'    ',True,11.5,navy);add(b)
section('Professional Experience')
entry('DRDO, IRDE | Dehradun','')
for t,v in [('Computer Vision Trainee','October 2025 – January 2026'),('Computer Vision Intern','August 2025')]:
 p=para(1,1);add(t,True);add('\t'+v,False,11)
 if t.endswith('Trainee'):
  bullet('Built a Python pipeline to track motion in video using OpenCV, YOLOv8 and MediaPipe.')
 else:
  bullet('Filtered images with Python and OpenCV and tested YOLO and R-CNN for object classification.')
entry('Academic ERP Development','SQL, PostgreSQL')
bullet('Designed PostgreSQL databases and managed academic records with SQL for reporting.')
section('Selected Projects')
entry('Road Accident Detection in CCTV Footage','Python, YOLOv8')
bullet('Identified class imbalance in training data and found that YOLOv8 overfit to car-to-car collisions.')
bullet('Annotated and augmented images of less common accidents, retrained the model and tested detections by accident type.')
entry('Medical Image Analysis','Python, PyTorch, OpenCV')
bullet('Trained YOLO to locate tumors in brain MRI scans and adapted ResNet50 to classify clinical images for signs of oral cancer.')
entry('E-commerce Customer Analysis','Python, Pandas, NumPy')
bullet('Cleaned transaction records and analyzed customer purchasing patterns.')
entry('AdvoIn | Legal technology platform','In development')
bullet('Developing a platform that explains legal concepts and helps users find advocates.')
section('Hackathons & Awards')
p=para(2);add('Two first prizes',True);add('  |  Doon University hackathons')
p=para(2);add('Participant',True);add('  |  Aadhaar Data Science Hackathon')
d.save('Resume.docx')

