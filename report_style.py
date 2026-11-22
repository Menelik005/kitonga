"""Visual styling for the finance exports."""
from io import BytesIO
from pathlib import Path
from math import fsum

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

ORANGE = 'F3742E'
GRAPHITE = '353638'
GRAY = '636466'
PALE = 'FFF3EA'
WHITE = 'FFFFFF'
FONT = 'Georgia'
NAVY = '121065'
GREEN = '187A4A'
LOGO = Path(__file__).with_name('report-logo.png')

def style(paragraph, size, color=GRAPHITE, bold=False):
    font=paragraph.font
    font.name=FONT
    font.size=Pt(size)
    font.color.rgb=RGBColor.from_string(color)
    font.bold=bold

def rect(slide, x, y, width, height, color):
    shape=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(width),Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb=RGBColor.from_string(color)
    shape.line.fill.background()

def text(slide, value, x, y, width, height, size, color=GRAPHITE, bold=False):
    frame=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(width),Inches(height)).text_frame
    frame.word_wrap=True
    frame.text=value
    style(frame.paragraphs[0],size,color,bold)
    return frame

def position(shape,x,y,width,height):
    shape.left,shape.top,shape.width,shape.height=map(Inches,(x,y,width,height))

def pnl_page(title, sections, notes, amount, include_total=False):
    headings=['USD',*(site for site,_ in sections)]
    if include_total:
        headings.append('Total')
    rows=[headings]
    for i, label in enumerate(('Revenue','Cost of sales','Other P&L costs','Net P&L')):
        numbers=[values[i] for _, values in sections]
        if include_total:
            numbers.append(fsum(numbers))
        rows.append([label,*(amount(value) for value in numbers)])
    return [title,notes,rows,'pnl']

def render_deck(pages):
    deck=Presentation()
    deck.slide_width=Inches(13+1/3)
    deck.slide_height=Inches(7.5)
    for number,page in enumerate(pages):
        title,lines=page[:2]
        data=page[2] if len(page)>2 else None
        is_pnl=len(page)>3 and page[3]=='pnl'
        slide=deck.slides.add_slide(deck.slide_layouts[0 if not number else 5 if data else 1])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb=RGBColor.from_string(WHITE)
        if LOGO.is_file():
            slide.shapes.add_picture(str(LOGO),Inches(.47),Inches(.45),width=Inches(1.50))
        if number:
            number_label=text(slide,f'{number+1}',11.4,7.01,1.25,.25,9,GRAY)
            number_label.paragraphs[0].alignment=PP_ALIGN.RIGHT
        heading=slide.shapes.title
        heading.text=title
        position(heading,.60,2.42 if not number else .48,12.15,.9 if number else 1.20)
        style(heading.text_frame.paragraphs[0],36 if not number else 33,ORANGE if not number or not is_pnl else GRAY,not number)
        heading.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER
        if data:
            if is_pnl:
                rect(slide,9.0,1.85,3.57,.47,ORANGE)
                text(slide,'Comments',9.12,1.88,3.35,.35,14,GRAPHITE,True)
                comments=text(slide,'',9.00,2.52,3.6,3.8,14,GRAY)
                for i,line in enumerate(lines):
                    p=comments.paragraphs[0] if not i else comments.add_paragraph()
                    p.text=line
                    p.space_after=Pt(12)
                    style(p,14,GRAY)
                width=8.05
                widths=(1.64,*[(width-1.64)/(len(data[0])-1)]*(len(data[0])-1))
            else:
                text(slide,lines[0],.68,1.49,11.95,.42,13,GRAY)
                width=12
                widths=(1.1,2.8,1.68,3.3,3.12)
            table=slide.shapes.add_table(len(data),len(data[0]),Inches(.65),Inches(1.86 if is_pnl else 2.06),Inches(width),Inches(.68*len(data))).table
            for column,column_width in zip(table.columns,widths):
                column.width=Inches(column_width)
            for row_index,row in enumerate(data):
                for column,value in enumerate(row):
                    cell=table.cell(row_index,column)
                    cell.text=str(value)
                    cell.margin_left=Inches(.14)
                    cell.margin_right=Inches(.14)
                    cell.text_frame.word_wrap=True
                    cell.fill.solid()
                    emphasized=is_pnl and row_index>0 and row[0]=='Net P&L'
                    dark=not row_index or emphasized
                    fill=(GREEN if (is_pnl and not row_index and value=='Total') else NAVY) if dark else ('F2F2F2' if is_pnl and row_index%2 else PALE if row_index%2 else WHITE)
                    cell.fill.fore_color.rgb=RGBColor.from_string(fill)
                    paragraph=cell.text_frame.paragraphs[0]
                    style(paragraph,11 if is_pnl else 14 if not row_index else 13,WHITE if dark else GRAPHITE,dark or column==2)
                    if (is_pnl and column>0) or (not is_pnl and column==2):
                        paragraph.alignment=PP_ALIGN.RIGHT
            continue
        body=slide.placeholders[1]
        position(body,.68,3.75 if number==0 else 1.66,11.7,2.1 if number==0 else 4.75)
        frame=body.text_frame
        frame.word_wrap=True
        for i,line in enumerate(lines):
            paragraph=frame.paragraphs[0] if i==0 else frame.add_paragraph()
            paragraph.text=line
            paragraph.space_after=Pt(15)
            style(paragraph,20 if number else 18,GRAY if not number else GRAPHITE)
            if not number:
                paragraph.alignment=PP_ALIGN.CENTER
    output=BytesIO()
    deck.save(output)
    return output.getvalue()
