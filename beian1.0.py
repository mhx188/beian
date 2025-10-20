
#! /home/user/PycharmProjects/beian/.venv/bin/python3.14
'''
# *_* doding : UTF-8 *_*
The Developer     :    Haixiang Ma
Development Time  :    2024/12/3 7:54
Documents Name    :    beian.py
Development Tool  :    PyCharm
'''
import datetime
import os
import docx
import pandas as pd
from docx.shared import Pt
from docx.shared import Inches14
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn
import time
today = time.strftime("%Y{y}%m{m}%d{d}", time.localtime()).format(y='年', m='月', d='日')
todayOffset3 = datetime.timedelta(days=-3)
todayBefor3 = (datetime.datetime.now() + todayOffset3).strftime("%Y{y}%m{m}%d{d}").format(y='年', m='月', d='日')
f = pd.read_excel('./2025.xlsx')
f.set_index('序号', inplace=True)
while True:
    print('请输入要打印的起始序号：')
    a = input()
    print('请输入要打印的终止序号：')
    b =input()
    if int(a) > int(b):
        print('请重新输入')
    else:
        break

for i in range(int(a), int(b) + 1):
    # 创建文件夹
    os.mkdir(f.loc[i, '企业名称'])
    # 创建文档
    doc = docx.Document()
    # 设置页边距
    doc.sections[0].top_margin = Inches(0.591)
    doc.sections[0].left_margin = Inches(0.591)
    doc.sections[0].right_margin = Inches(0.591)
    doc.sections[0].bottom_margin = Inches(0.591)
    # 创建5行4列的表格
    tb = doc.add_table(5, 4, style='Table Grid')
    # 第一行
    tb.rows[0].height = docx.shared.Cm(9)
    tb.cell(0, 0).width = docx.shared.Cm(5.15)
    tableRun1 = tb.cell(0, 0).paragraphs[0].add_run('突发环境\n事件应急\n预案备案\n文件目录')
    # tb.cell(0,0).text = ''
    tableRun1.bold = True
    tableRun1.font.name = u'方正小标宋简体'
    tableRun1.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun1.font.size = Pt(16)
    tb.cell(0, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(0, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(0, 1).merge(tb.cell(0, 3))
    tb.cell(0, 1).width = docx.shared.Cm(12.67)
    tableRun2 = tb.cell(0, 1).paragraphs[0].add_run('1.突发环境事件应急预案备案表；\n2. 环境应急预案及编制说明：'
                                                    '环境应急预案（签署发布文件、环境应急预案文本）；'
                                                    '编制说明（编制过程概述、重点内容说明、征求意见及采纳情况说明、评审情况说明）；\n'
                                                    '3.环境风险评估报告；\n'
                                                    '4.环境应急资源调查报告；\n'
                                                    '5.环境应急预案评审意见。')
    tableRun2.font.name = u'仿宋_GB2312'
    tableRun2.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tableRun2.font.size = Pt(16)
    tb.cell(0, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(0, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(0, 1).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
    # 第二行的内容
    tb.rows[1].height = docx.shared.Cm(6)
    tb.cell(1, 0).width = docx.shared.Cm(5.15)
    tb.cell(1, 1).merge(tb.cell(1, 3))
    tb.cell(1, 1).width = docx.shared.Cm(12.67)
    tableRun3 = tb.cell(1, 0).paragraphs[0].add_run('备案意见')
    tableRun3.bold = True
    tableRun3.font.name = u'方正小标宋体'
    tableRun3.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun3.font.size = Pt(16)
    tb.cell(1, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(1, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tableRun4 = tb.cell(1, 1).paragraphs[0].add_run(
        '\t该单位的突发环境事件应急预案备案文件已于' + todayBefor3 + '收讫，文件齐全，'
                                                                     '予以备案。\n')
    tableRun5 = tb.cell(1, 1).paragraphs[0].add_run('\t\t\t\t备案受理部门(公章)\n' + '\t\t\t\t' + today)
    tableRun4.font.name = u'仿宋_GB2312'
    tableRun4.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tableRun4.font.size = Pt(16)
    tableRun5.font.name = u'仿宋_GB2312'
    tableRun5.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tableRun5.font.size = Pt(16)
    tb.cell(1, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(1, 1).paragraphs[0].runs[0].alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
    # tb.cell(1,1).paragraphs[0].runs[1].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 第三行
    tb.rows[2].height = docx.shared.Cm(3.44)
    tb.cell(2, 0).width = docx.shared.Cm(5.15)
    tb.cell(2, 1).merge(tb.cell(2, 3))
    tb.cell(2, 1).width = docx.shared.Cm(12.67)
    tableRun6 = tb.cell(2, 0).paragraphs[0].add_run('备案编号')
    tableRun7 = tb.cell(2, 1).paragraphs[0].add_run(f.loc[i, '备案编号'])
    tableRun6.font.name = u'方正小标宋体'
    tableRun6.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun6.bold = True
    tableRun6.font.size = Pt(16)
    tableRun7.font.name = u'仿宋_GB2312'
    tableRun7.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tableRun7.font.size = Pt(22)
    tb.cell(2, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(2, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(2, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(2, 1).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 第四行
    tb.rows[3].height = docx.shared.Cm(3)
    tb.cell(3, 0).width = docx.shared.Cm(5.15)
    tb.cell(3, 1).merge(tb.cell(3, 3))
    tb.cell(3, 1).width = docx.shared.Cm(12.67)
    tableRun8 = tb.cell(3, 0).paragraphs[0].add_run('报送单位')
    tableRun9 = tb.cell(3, 1).paragraphs[0].add_run(f.loc[i, '企业名称'])
    tableRun8.font.name = u'方正小标宋体'
    tableRun8.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun8.bold = True
    tableRun8.font.size = Pt(16)
    tableRun9.font.name = u'仿宋_GB2312'
    tableRun9.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tableRun9.font.size = Pt(16)
    tb.cell(3, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(3, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(3, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(3, 1).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 第五行
    tb.rows[4].height = docx.shared.Cm(2.78)
    tb.cell(4, 0).width = docx.shared.Cm(5.15)
    tb.cell(4, 1).width = docx.shared.Cm(3.76)
    tb.cell(4, 2).width = docx.shared.Cm(4.46)
    tb.cell(4, 3).width = docx.shared.Cm(4.46)
    tableRun8 = tb.cell(4, 0).paragraphs[0].add_run('受理部门负责人')
    tableRun9 = tb.cell(4, 2).paragraphs[0].add_run('经办人')
    tableRun8.font.name = u'方正小标宋体'
    tableRun8.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun8.bold = True
    tableRun8.font.size = Pt(16)
    tableRun9.font.name = u'方正小标宋体'
    tableRun9.element.rPr.rFonts.set(qn('w:eastAsia'), u'方正小标宋体')
    tableRun9.bold = True
    tableRun9.font.size = Pt(16)
    tb.cell(4, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(4, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(4, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb.cell(4, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    doc.save('./' + f.loc[i, '企业名称'] + '/' + '准予备案表.docx')
    # 创建审批表
    doc2 = docx.Document()
    doc2.sections[0].top_margin = Inches(0.9)
    doc2.sections[0].left_margin = Inches(1)
    doc2.sections[0].right_margin = Inches(1)
    doc2.sections[0].bottom_margin = Inches(0.9)
    p1 = doc2.add_paragraph('文件签发单')
    p1.runs[0].font.name = u'新宋体'
    p1.runs[0].element.rPr.rFonts.set(qn('w:eastAsia'), u'新宋体')
    p1.runs[0].font.size = Pt(16)
    p1.runs[0].font.bold = True
    p1.runs[0].font.underline = True
    p1.paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    p2 = doc2.add_paragraph('临沂市生态环境局沂南县分局\t\t\t\t\t\t\t\t 年  月  日')
    p2.runs[0].font.name = u'宋体'
    p2.runs[0].font.name = u'宋体'
    p2.runs[0].element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    p2.runs[0].font.size = Pt(10.5)
    # 插入表格
    tb2 = doc2.add_table(12, 11, style='Table Grid')
    # 表格第一行
    tb2.rows[0].height = docx.shared.Cm(1.26)
    tb2.cell(0, 0).merge(tb2.cell(0, 1))
    tb2.cell(0, 0).width = docx.shared.Cm(2.45)
    tb2Run1 = tb2.cell(0, 0).paragraphs[0].add_run('文  件\n编  号')
    tb2Run1.font.name = u'宋体'
    tb2Run1.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run1.font.size = Pt(10.5)
    tb2.cell(0, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 2).merge(tb2.cell(0, 4))
    tb2Run2 = tb2.cell(0, 2).paragraphs[0].add_run(f.loc[i, '备案编号'])
    tb2Run2.font.name = u'宋体'
    tb2Run2.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run2.font.size = Pt(10.5)
    tb2.cell(0, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2Run3 = tb2.cell(0, 5).paragraphs[0].add_run('密级')
    tb2Run3.font.name = u'宋体'
    tb2Run3.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run3.font.size = Pt(10.5)
    tb2.cell(0, 5).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 5).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 6).merge(tb2.cell(0, 7))
    tb2Run4 = tb2.cell(0, 8).paragraphs[0].add_run('等级')
    tb2Run4.font.name = u'宋体'
    tb2Run4.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run4.font.size = Pt(10.5)
    tb2.cell(0, 8).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 8).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(0, 9).merge(tb2.cell(0, 10))
    # 表格第二行
    tb2.rows[1].height = docx.shared.Cm(1.84)
    tb2.cell(1, 0).merge(tb2.cell(1, 1))
    tb2.cell(1, 0).width = docx.shared.Cm(2.45)
    tb2Run5 = tb2.cell(1, 0).paragraphs[0].add_run('文  件\n名  称')
    tb2Run5.font.name = u'宋体'
    tb2Run5.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run5.font.size = Pt(10.5)
    tb2.cell(1, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(1, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(1, 2).merge(tb2.cell(1, 10))
    tb2.cell(1, 2).width = docx.shared.Cm(13.58)
    tb2Run6 = tb2.cell(1, 2).paragraphs[0].add_run(f.loc[i, '企业名称'] + '突发环境事件应急预案备案表')
    tb2Run6.font.name = u'仿宋_GB2312'
    tb2Run6.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tb2Run6.font.size = Pt(16)
    tb2.cell(1, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(1, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 表格第3行
    tb2.rows[2].height = docx.shared.Cm(1.84)
    tb2.cell(2, 0).merge(tb2.cell(2, 1))
    tb2.cell(2, 2).merge(tb2.cell(2, 10))
    tb2.cell(2, 0).width = docx.shared.Cm(2.45)
    tb2.cell(2, 2).width = docx.shared.Cm(13.58)
    tb2Run7 = tb2.cell(2, 0).paragraphs[0].add_run('公共属性')
    tb2Run7.font.name = u'宋体'
    tb2Run7.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run7.font.size = Pt(10.5)
    tb2.cell(2, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(2, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 表格第4行,第5行
    tb2.rows[3].height = docx.shared.Cm(1.76)
    tb2.cell(3, 0).width = docx.shared.Cm(1.07)
    tb2.cell(3, 1).width = docx.shared.Cm(1.38)
    tb2.cell(3, 2).merge(tb2.cell(3, 10))
    tb2.rows[4].height = docx.shared.Cm(1.62)
    tb2.cell(4, 0).width = docx.shared.Cm(1.07)
    tb2.cell(4, 1).width = docx.shared.Cm(1.38)
    tb2.cell(4, 2).merge(tb2.cell(4, 10))
    tb2.cell(3, 0).merge(tb2.cell(4, 0))
    tb2Run8 = tb2.cell(3, 0).paragraphs[0].add_run('印\n发\n范\n围')
    tb2Run9 = tb2.cell(3, 1).paragraphs[0].add_run('主\n送')
    tb2Run10 = tb2.cell(3, 2).paragraphs[0].add_run(f.loc[i, '企业名称'])
    tb2Run11 = tb2.cell(4, 1).paragraphs[0].add_run('抄\n送')
    tb2Run8.font.name = u'宋体'
    tb2Run8.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run8.font.size = Pt(10.5)
    tb2Run9.font.name = u'宋体'
    tb2Run9.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run9.font.size = Pt(10.5)
    tb2Run10.font.name = u'仿宋_GB2312'
    tb2Run10.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tb2Run10.font.size = Pt(16)
    tb2Run11.font.name = u'宋体'
    tb2Run11.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run11.font.size = Pt(10.5)
    tb2.cell(3, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(3, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(3, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(4, 1).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(3, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(3, 1).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(3, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(4, 1).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 第6行
    tb2.rows[5].height = docx.shared.Cm(1.62)
    tb2.cell(5, 0).merge(tb2.cell(5, 1))
    tb2.cell(5, 2).merge(tb2.cell(5, 4))
    tb2.cell(5, 5).merge(tb2.cell(5, 6))
    tb2.cell(5, 7).merge(tb2.cell(5, 10))
    tb2.cell(5, 0).width = docx.shared.Cm(2.45)
    tb2.cell(5, 2).width = docx.shared.Cm(4.74)
    tb2.cell(5, 5).width = docx.shared.Cm(2.79)
    tb2.cell(5, 7).width = docx.shared.Cm(6.05)
    tb2Run12 = tb2.cell(5, 0).paragraphs[0].add_run('拟\t办\n单\t位')
    tb2Run13 = tb2.cell(5, 2).paragraphs[0].add_run('应急安全科')
    tb2Run14 = tb2.cell(5, 5).paragraphs[0].add_run('拟稿人')
    tb2Run15 = tb2.cell(5, 7).paragraphs[0].add_run('\t\n\t月\t日  ')
    tb2Run12.font.name = u'宋体'
    tb2Run12.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run12.font.size = Pt(10.5)
    tb2Run13.font.name = u'仿宋_GB2312'
    tb2Run13.element.rPr.rFonts.set(qn('w:eastAsia'), u'仿宋_GB2312')
    tb2Run13.font.size = Pt(14)
    tb2Run14.font.name = u'宋体'
    tb2Run14.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run14.font.size = Pt(10.5)
    tb2Run15.font.name = u'宋体'
    tb2Run15.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run15.font.size = Pt(10.5)
    tb2.cell(5, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 5).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 7).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 5).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(5, 7).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 表格第7行
    tb2.rows[6].height = docx.shared.Cm(1.57)
    tb2.cell(6, 0).merge(tb2.cell(6, 1))
    tb2.cell(6, 0).width = docx.shared.Cm(2.45)
    tb2.cell(6, 2).merge(tb2.cell(6, 10))
    tb2.cell(6, 2).width = docx.shared.Cm(13.58)
    tb2Run16 = tb2.cell(6, 0).paragraphs[0].add_run('核稿人')
    tb2Run17 = tb2.cell(6, 2).paragraphs[0].add_run('\t\n\t月\t日  ')
    tb2Run16.font.name = u'宋体'
    tb2Run16.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run16.font.size = Pt(10.5)
    tb2Run17.font.name = u'宋体'
    tb2Run17.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run17.font.size = Pt(10.5)
    tb2.cell(6, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(6, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(6, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(6, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 表格第8行
    tb2.rows[7].height = docx.shared.Cm(2.02)
    tb2.cell(7, 0).merge(tb2.cell(7, 1))
    tb2.cell(7, 0).width = docx.shared.Cm(2.45)
    tb2.cell(7, 2).merge(tb2.cell(7, 10))
    tb2.cell(7, 2).width = docx.shared.Cm(13.58)
    tb2Run18 = tb2.cell(7, 0).paragraphs[0].add_run('分\t管\n领\t导\n意\t见')
    tb2Run19 = tb2.cell(7, 2).paragraphs[0].add_run('\t\n\t月\t日  ')
    tb2Run18.font.name = u'宋体'
    tb2Run18.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run18.font.size = Pt(10.5)
    tb2Run19.font.name = u'宋体'
    tb2Run19.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run19.font.size = Pt(10.5)
    tb2.cell(7, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(7, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(7, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(7, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 表格第9行
    tb2.rows[8].height = docx.shared.Cm(2.02)
    tb2.cell(8, 0).merge(tb2.cell(8, 1))
    tb2.cell(8, 0).width = docx.shared.Cm(2.45)
    tb2.cell(8, 2).merge(tb2.cell(8, 10))
    tb2.cell(8, 2).width = docx.shared.Cm(13.58)
    tb2Run20 = tb2.cell(8, 0).paragraphs[0].add_run('领\t导\n审\t批\n意\t见')
    tb2Run21 = tb2.cell(8, 2).paragraphs[0].add_run('\t\n\t月\t日  ')
    tb2Run20.font.name = u'宋体'
    tb2Run20.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run20.font.size = Pt(10.5)
    tb2Run21.font.name = u'宋体'
    tb2Run21.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run21.font.size = Pt(10.5)
    tb2.cell(8, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(8, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(8, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(8, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 表格第10行
    tb2.rows[9].height = docx.shared.Cm(2.02)
    tb2.cell(9, 0).merge(tb2.cell(9, 1))
    tb2.cell(9, 0).width = docx.shared.Cm(2.45)
    tb2.cell(9, 2).merge(tb2.cell(9, 10))
    tb2.cell(9, 2).width = docx.shared.Cm(13.58)
    tb2Run22 = tb2.cell(9, 0).paragraphs[0].add_run('会\t签\n\n意\t见')
    tb2Run23 = tb2.cell(9, 2).paragraphs[0].add_run('\t\n\t月\t日  ')
    tb2Run22.font.name = u'宋体'
    tb2Run22.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run22.font.size = Pt(10.5)
    tb2Run23.font.name = u'宋体'
    tb2Run23.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run23.font.size = Pt(10.5)
    tb2.cell(9, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(9, 2).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(9, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(9, 2).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    # 表格第11行
    tb2.rows[10].height = docx.shared.Cm(1.5)
    tb2.cell(10, 0).merge(tb2.cell(10, 1))
    tb2.cell(10, 2).merge(tb2.cell(10, 3))
    tb2.cell(10, 4).merge(tb2.cell(10, 5))
    tb2.cell(10, 6).merge(tb2.cell(10, 7))
    tb2.cell(10, 9).merge(tb2.cell(10, 10))
    tb2.cell(10, 0).width = docx.shared.Cm(2.45)
    tb2.cell(10, 2).width = docx.shared.Cm(3.49)
    tb2.cell(10, 4).width = docx.shared.Cm(2.5)
    tb2.cell(10, 6).width = docx.shared.Cm(3.19)
    tb2.cell(10, 8).width = docx.shared.Cm(1.94)
    tb2.cell(10, 9).width = docx.shared.Cm(2.46)
    tb2Run24 = tb2.cell(10, 0).paragraphs[0].add_run('打印份数')
    tb2Run25 = tb2.cell(10, 4).paragraphs[0].add_run('付 印\n时 间')
    tb2Run26 = tb2.cell(10, 6).paragraphs[0].add_run('\n月  日 ')
    tb2Run27 = tb2.cell(10, 8).paragraphs[0].add_run('核  对')
    tb2Run24.font.name = u'宋体'
    tb2Run24.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run24.font.size = Pt(10.5)
    tb2Run25.font.name = u'宋体'
    tb2Run25.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run25.font.size = Pt(10.5)
    tb2Run26.font.name = u'宋体'
    tb2Run26.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run26.font.size = Pt(10.5)
    tb2Run27.font.name = u'宋体'
    tb2Run27.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run27.font.size = Pt(10.5)
    tb2.cell(10, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 4).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 6).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 8).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 4).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(10, 6).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    tb2.cell(10, 8).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    # 表格第12行
    tb2.rows[11].height = docx.shared.Cm(1.5)
    tb2.cell(11, 0).merge(tb2.cell(11, 10))
    tb2.cell(11, 0).width = docx.shared.Cm(16.03)
    tb2Run28 = tb2.cell(11, 0).paragraphs[0].add_run('注意：修改文稿和签发文件时，请使用碳素笔，不要使用圆珠笔、铅笔和红色墨水笔；签名'
                                                     '要求姓名完整；注意留出装订线。')
    tb2Run28.font.name = u'宋体'
    tb2Run28.element.rPr.rFonts.set(qn('w:eastAsia'), u'宋体')
    tb2Run28.font.size = Pt(10.5)
    tb2.cell(11, 0).vertical_alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    tb2.cell(11, 0).paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    doc2.save('./' + f.loc[i, '企业名称'] + '/' + '文件签发单.docx')