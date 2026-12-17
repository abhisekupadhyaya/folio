"""Optional template regeneration. Run from the project root with Python 3."""
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from datetime import datetime
from pathlib import Path
from docx import Document
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree as xml

def emit(item, name):
    stream = BytesIO()
    item.save(stream)
    with ZipFile(stream) as source, ZipFile(Path('templates', name), 'w') as dest:
        for path in sorted(source.namelist()):
            if 'thumbnail' in path or path.startswith('customXml/'):
                continue
            data = source.read(path)
            if path.endswith('.rels') or path=='[Content_Types].xml':
                tree = xml.fromstring(data)
                for node in list(tree):
                    if 'thumbnail' in node.get('Target', '') or 'customXml' in (node.get('Target','')+node.get('PartName','')):
                        tree.remove(node)
                data = xml.tostring(tree)
            elif path=='docProps/core.xml':
                data=b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>'
            elif path=='docProps/app.xml':
                data=b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Folio</Application></Properties>'
            from zipfile import ZipInfo
            dest.writestr(ZipInfo(path), data, compress_type=ZIP_DEFLATED)

doc=Document()
doc.add_paragraph()
emit(doc,'blank.docx')
book=Workbook()
book.active.title='Sheet 1'
emit(book,'blank.xlsx')
sheet=book.active
sheet.title='Studio orders'
sheet.append(['Project','Region','Category','Units','Unit price','Revenue','Status'])
for i,name in enumerate(['Juniper','Echo','Fieldwork','Forma','Matter','Drift','Paper Kite','Grove','Cove','Elm','Wavelength','Cloud Nine','Salt','Orchard','Vista','Opal','Atlas','Meadow','Ember','Canopy','Dawn','Ridge','Fjord','Orbit']):
    n=i+2
    sheet.append([name,['North','East','West','South'][i%4],['Print','Ceramics','Textile'][i%3],(7*i+3)%17+3,[28,60,42][i%3],f'=D{n}*E{n}',['Shipped','In progress','Shipped','Ready'][i%4]])
tips=book.create_sheet('Exercises')
for row in [['Level','Task','Try this'],['01','Compare units','Select D2:D9'],['02','Explore data','Chart D2:D9'],['03','Calculate sales','In F26, enter =SUM(F2:F25)']]:
    tips.append(row)
emit(book,'practice.xlsx')
deck=Presentation()
deck.slide_width=Pt(960)
deck.slide_height=Pt(540)
def page(bg):
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb=RGBColor.from_string(bg)
    return slide
def shape(slide,x,y,w,h,color,kind=MSO_SHAPE.OVAL):
    obj=slide.shapes.add_shape(kind,Pt(x),Pt(y),Pt(w),Pt(h))
    obj.fill.solid()
    obj.fill.fore_color.rgb=RGBColor.from_string(color)
    obj.line.fill.background()
def text(slide,x,y,w,h,size,content,color,bold=False):
    tf=slide.shapes.add_textbox(Pt(x),Pt(y),Pt(w),Pt(h)).text_frame
    tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
    p=tf.paragraphs[0]
    r=p.add_run()
    r.text=content
    r.font.name='Arial'
    r.font.size=Pt(size)
    r.font.color.rgb=RGBColor.from_string(color)
    r.font.bold=bold
ink='172037'
mint='90E4C9'
cream='FFF9EE'
purple='B6A4FF'
orange='FFA779'
s=page(ink)
shape(s,560,74,264,264,purple)
shape(s,646,202,246,246,mint)
shape(s,510,288,130,130,orange,MSO_SHAPE.RECTANGLE)
text(s,62,56,480,35,15,'01    /    INTRODUCTION',mint,True)
text(s,60,190,510,100,66,'Untitled deck',cream,True)
text(s,64,297,425,90,23,'Add a subtitle',cream)
s=page(cream)
text(s,62,56,640,35,15,'02    /    OVERVIEW',ink,True)
text(s,60,160,850,115,58,'The big idea',ink,True)
text(s,62,284,740,100,25,'Describe what you want people to remember.',ink)
shape(s,62,436,836,12,mint,MSO_SHAPE.RECTANGLE)
s=page(mint)
text(s,62,56,640,35,15,'03    /    CLOSING',ink,True)
text(s,62,214,690,110,74,'Thank you.',ink,True)
shape(s,718,189,156,156,ink)
emit(deck,'blank.pptx')
