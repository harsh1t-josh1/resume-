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
s.top_margin=Mm(15);s.bottom_margin=Mm(13)
navy='152C41';teal='006664';ink='243749'
n=d.styles['Normal'];n.font.name='Calibri';n.font.size=Pt(11.5)
d.core_properties.author='Harshit Joshi';d.core_properties.title='Harshit Joshi | Data Analytics Intern'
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
 p=para(6,2,16,'Heading 1');add(t.upper(),True,11.5,teal)
 border=OxmlElement('w:pBdr');bot=OxmlElement('w:bottom')
 for k,v in dict(val='single',sz='5',color='ACCBCA',space='1').items():bot.set(qn('w:'+k),v)
 border.append(bot);p._p.get_or_add_pPr().append(border)
def entry(t,date):
 global p
 p=para(4,1,16);add(t,True,12,navy);add('\t'+date,False,11,'405969')
def bullet(t):
 global p
 p=para(1,1,15,'List Bullet');p.paragraph_format.left_indent=Pt(15);p.paragraph_format.first_line_indent=Pt(-15);add(t)
p=para(line=34);add('Harshit Joshi',True,28,navy)
p=para(0,3,18);add('Data Analytics Intern',True,13,teal)
p=para();add('Dehradun, Uttarakhand    |    +91 9119755165    |    ',False,11);add('advoin0@gmail.com',False,11,teal,'mailto:advoin0@gmail.com')
p=para()
for i,t in enumerate(['github.com/harsh1t-josh1','linkedin.com/in/harshit-joshi']):
 if i:add('    |    ')
 add(t,False,11,teal,'https://'+t)
section('Summary')
p=para();add('Computer science student skilled in data cleaning, exploratory data analysis (EDA), statistical analysis and visualization. Uses Python and SQL to examine purchasing patterns and assess data quality.')
section('Education')
entry('Doon University, Dehradun','2024 - 2028 (expected)')
p=para();add('B.Tech in Computer Science and Engineering');add('\tCGPA 8.56/10',True,13,teal)
section('Technical Skills')
for a,b in [('Languages','Python, SQL, Java, C, C++'),('Analysis and visualization','Pandas, NumPy, Matplotlib, Seaborn, scikit-learn'),('Databases','MySQL, PostgreSQL, MongoDB'),('Methods','Trend analysis, feature engineering, data preparation, reporting, model evaluation'),('Tools','Linux, Git, GitHub, Jupyter, Google Colab, OpenCV')]:
 p=para(1);add(a+'    ',True,11.5,navy);add(b)
section('Professional Experience')
entry('DRDO, IRDE | Dehradun','')
for t,v in [('Computer Vision Trainee','Oct 2025 - Jan 2026'),('Computer Vision Intern','Aug 2025')]:
 p=para(1,1);add(t,True);add('\t'+v,False,11)
 if t.endswith('Trainee'):
  bullet('Analyzed video with OpenCV and YOLOv8 to track objects and study motion across frames.')
 else:
  bullet('Filtered images with Python and OpenCV and evaluated YOLO and R-CNN for object detection.')
entry('Academic ERP Data Management','SQL, PostgreSQL')
bullet('Designed PostgreSQL databases and managed academic records with SQL for reporting.')
section('Selected Projects')
entry('E-commerce Customer Analysis','Python, Pandas, NumPy')
bullet('Cleaned transaction records, addressed anomalies and examined statistical distributions to identify patterns in customer purchases.')
entry('Aadhaar Data Science Hackathon','Python, SQL')
bullet('Cleaned demographic records with Python and SQL and explored patterns in the Aadhaar data.')
entry('CCTV Dataset Analysis for Road Accident Detection','Python, YOLOv8')
bullet('Identified class imbalance in CCTV datasets from Roboflow and Kaggle and found that YOLOv8 overfit to car-to-car collisions.')
bullet('Annotated and augmented images of less common accidents, removed categories with too few examples, retrained YOLOv8 and evaluated detections by accident type.')
entry('Medical Image Analysis','YOLO, ResNet50')
bullet('Used YOLO to detect brain tumors in MRI scans and ResNet50 to classify oral cancer images.')
section('Hackathons & Awards')
p=para(2);add('Two first prizes',True);add('  |  Doon University hackathons')
p=para(2);add('Participant',True);add('  |  Aadhaar Data Science Hackathon')
d.save('Harshit_Joshi_Data_Analytics_Intern.docx')



