"""Build the synthetic DOCX inputs for the Word integration suite."""

from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image

OUTPUT = Path(__file__).resolve().parents[3] / '.cache' / 'verse-docx-fixtures'


def word_element(tag, **attributes):
    element = OxmlElement('w:' + tag)
    for name, value in attributes.items():
        element.set(qn('w:' + name), value)
    return element


def add_field(paragraph, instruction, cached, *, locked=False):
    def append(tag, **attributes):
        element = word_element(tag, **attributes)
        paragraph.add_run()._r.append(element)
        return element

    append('fldChar', fldCharType='begin', **({'fldLock': '1'} if locked else {}))
    append('instrText').text = f' {instruction} '
    append('fldChar', fldCharType='separate')
    paragraph.add_run(cached)
    append('fldChar', fldCharType='end')


def save_pagination():
    doc = Document()
    doc.add_paragraph('段落一')
    doc.add_paragraph('段落二')
    doc.save(OUTPUT / 'page-change.docx')

    doc = Document()
    target = doc.add_paragraph()
    target._p.append(word_element('bookmarkStart', id='1', name='TargetA'))
    target.add_run('页面目标')
    target._p.append(word_element('bookmarkEnd', id='1'))
    reference = doc.add_paragraph('见第')
    add_field(reference, 'PAGEREF TargetA', '99', locked=True)
    reference.add_run('页。')
    doc.save(OUTPUT / 'wrong-page.docx')


def save_images_and_stories():
    image = OUTPUT / 'rect.png'
    Image.new('RGB', (180, 85), (23, 95, 133)).save(image)
    doc = Document()
    doc.add_paragraph('图1 图题故意放在上方', style='Caption')
    doc.add_picture(str(image), width=Inches(2))
    doc.save(OUTPUT / 'above.docx')

    doc = Document()
    doc.add_heading('中文摘要', 1)
    doc.add_paragraph('内容')
    for heading in ['中间多余的标题', '结论', '结论']:
        doc.add_heading(heading, 1)
    table = doc.add_table(rows=3, cols=2)
    for i, value in enumerate(['2026年2月28日', '2026年2月30日', '不是日期']):
        table.cell(i, 0).text = value
        table.cell(i, 1).text = f'阶段{i + 1}'
    add_field(doc.add_paragraph(), 'REF _RefCit10', '[10]')
    add_field(doc.add_paragraph(), 'SEQ Ref', '[11]')
    for n in (1, 2):
        doc.add_picture(str(image), width=Inches(1.4))
        doc.add_paragraph(f'图{n} 合成图{n}', style='Caption')
    doc.sections[0].header.paragraphs[0].text = '仅页眉含姓名标记'
    doc.save(OUTPUT / 'more.docx')


def save_captions():
    doc = Document()
    for caption in ['图1-1 第一组', '图1-2 第二组', '图2-1 第三组']:
        doc.add_paragraph(caption, style='Caption')
    doc.save(OUTPUT / 'valid-captions.docx')

    doc = Document()
    for value in ['', '示例甲']:
        if value:
            doc.add_paragraph('示例表，不能替代封面')
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).text = '学生姓名'
        table.cell(0, 1).text = value
    doc.add_paragraph('研究结论见图1-2。文献[2]。')
    for n in (1, 3):
        doc.add_paragraph(f'图1-{n} 实验结果', style='Caption')
    doc.add_paragraph('小结段一').alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('小结段二').alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.add_paragraph('参考文献')
    doc.add_paragraph('[1] 被列出但没有引用的文献')
    doc.add_paragraph('占位占位')
    doc.add_paragraph('A' * 4050 + '越界标记')
    doc.add_paragraph('要修改的内容')
    doc.add_paragraph('重复词 重复词')
    doc.save(OUTPUT / 'traps.docx')


def save_batches():
    doc = Document()
    for n in range(1, 102):
        table = doc.add_table(rows=1, cols=2)
        table.cell(0, 0).text = f'T{n}'
        table.cell(0, 1).text = 'ok' if n <= 100 else ''
        doc.add_paragraph(f'待排版{n}')
    doc.save(OUTPUT / 'long.docx')


def save_mixed_styles():
    doc = Document()
    style = doc.styles.add_style('Mixed', WD_STYLE_TYPE.PARAGRAPH)
    style.font.name = 'Arial'
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    style.paragraph_format.line_spacing = Pt(18)
    style.paragraph_format.first_line_indent = Pt(24)
    doc.add_paragraph('混排 XYZ', style='Mixed')
    doc.settings.odd_and_even_pages_header_footer = True
    section = doc.sections[0]
    section.header.paragraphs[0].text = '正文'
    section.even_page_header.paragraphs[0].text = '偶数'
    section = doc.add_section()
    section.different_first_page_header_footer = True
    section.first_page_footer.is_linked_to_previous = False
    section.first_page_footer.paragraphs[0].text = '独立'
    section._sectPr.append(word_element('pgNumType', start='1', fmt='upperRoman'))
    doc.add_paragraph('独立修改')
    doc.save(OUTPUT / 'mixed.docx')


def save_tables_and_equations():
    doc = Document()
    table = doc.add_table(rows=3, cols=2)
    for i, value in enumerate(['项目', '甲', '乙']):
        table.cell(i, 0).text = value
        table.cell(i, 1).text = str(i)
    table.rows[0]._tr.get_or_add_trPr().append(word_element('tblHeader'))
    for row in table.rows:
        row._tr.get_or_add_trPr().append(word_element('cantSplit'))
    doc.add_paragraph('续表1', style='Caption')
    equation = doc.add_paragraph()
    equation.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parent = equation._p
    for tag in ['m:oMathPara', 'm:oMath', 'm:r', 'm:t']:
        child = OxmlElement(tag)
        parent.append(child)
        parent = child
    parent.text = 'x'
    doc.add_paragraph('（3-1）').alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_heading('参考文献', 1)
    doc.add_paragraph('[1] Alpha. (2020). First.')
    doc.add_paragraph('[2] Beta. (2021). Second.')
    doc.save(OUTPUT / 'advanced.docx')


if __name__ == '__main__':
    OUTPUT.mkdir(parents=True, exist_ok=True)
    save_pagination()
    save_images_and_stories()
    save_captions()
    save_batches()
    save_mixed_styles()
    save_tables_and_equations()
