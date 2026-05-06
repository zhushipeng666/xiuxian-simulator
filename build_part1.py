#!/usr/bin/env python3
"""Generate complete docx with all 12 heroine profiles + enhanced items + no cooldowns"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import json, os

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Microsoft YaHei'
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
style.paragraph_format.space_before = Pt(3)
style.paragraph_format.space_after = Pt(3)
style.paragraph_format.line_spacing = 1.3

def p(text, bold=False, size=12, align=None, color=None, space_before=3, space_after=3):
    para = doc.add_paragraph()
    if align is not None:
        para.alignment = align
    para.paragraph_format.space_before = Pt(space_before)
    para.paragraph_format.space_after = Pt(space_after)
    run = para.add_run(text)
    run.font.name = 'Microsoft YaHei'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    return para

def heading(text, size=16):
    return p(text, bold=True, size=size, space_before=12, space_after=6)

def sub(text, size=14):
    return p(text, bold=True, size=size, space_before=8, space_after=4)

def hr():
    p('---', color=(150,150,150), size=10, space_before=4, space_after=4)

def empty():
    p('', space_before=2, space_after=2)

def sys_note(text):
    p('\u00BB ' + text, size=11, color=(100,100,100), space_before=3, space_after=3)

def item_hdr(name, cost):
    p('\u25B6 ' + name + '  \u2014 ' + cost + '\u5FC3\u52A8\u503C', bold=True, size=12, space_before=10, space_after=3)

def abil_hdr(name, cost):
    p('\u25B6 ' + name + '  \u2014 ' + cost + '\u5FC3\u52A8\u503C/\u6B21', bold=True, size=12, space_before=10, space_after=3)
