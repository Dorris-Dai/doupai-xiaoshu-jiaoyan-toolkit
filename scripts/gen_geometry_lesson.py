# -*- coding: utf-8 -*-
"""几何类教案模板·示范：第2讲《面包切成片》（立体涂色·正方体切块）。
    复用应用题类骨架，替换几何专属模块；嵌入几何示意图。"""
from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

BASE = os.path.dirname(os.path.abspath(__file__))
TARGET = os.path.join(os.path.dirname(BASE), '第2讲面包切成片·几何教案模板示范.docx')

doc = Document()
for s in doc.sections:
    s.page_width = Cm(21.0); s.page_height = Cm(29.7)
    s.top_margin = Cm(2.5); s.bottom_margin = Cm(2.5); s.left_margin = Cm(2.5); s.right_margin = Cm(2.5)

def para(text, size=12, bold=False, align=None, indent=0, ea='宋体', before=0, after=4):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.first_line_indent = Pt(indent)
    if align: p.alignment = align
    r = p.add_run(text); r.font.name='Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'), ea)
    r.font.size = Pt(size)
    if bold: r.font.bold = True
    return p

def heading(text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level==1 else 8); p.paragraph_format.space_after = Pt(5 if level==1 else 4)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE; p.paragraph_format.first_line_indent = Pt(0)
    r = p.add_run(text); r.font.name='Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'黑体')
    r.font.size = Pt(14 if level==1 else 12); r.font.bold = True
    return p

def new_table(rows, cols, widths=None):
    t = doc.add_table(rows=rows, cols=cols); t.alignment = 1
    tblPr = t._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for e in ('top','left','bottom','right','insideH','insideV'):
        el = OxmlElement('w:'+e); el.set(qn('w:val'),'single'); el.set(qn('w:sz'),'4'); el.set(qn('w:color'),'B0B0B0'); b.append(el)
    look = tblPr.find(qn('w:tblLook'))
    if look is not None: look.addprevious(b)
    else: tblPr.append(b)
    for tr in t._tbl.findall(qn('w:tr')):
        trPr = tr.find(qn('w:trPr'))
        if trPr is None: trPr = OxmlElement('w:trPr'); tr.insert(0, trPr)
        cs = OxmlElement('w:cantSplit'); trPr.append(cs)
    if widths:
        for row in t.rows:
            for j,w in enumerate(widths): row.cells[j].width = Cm(w)
    return t

def fill_cell(cell, text, bold=False, center=False, size=10.5):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE; p.paragraph_format.first_line_indent = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text); r.font.name='Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体'); r.font.size=Pt(size)
    if bold: r.font.bold = True

def set_header(t, headers):
    for j,h in enumerate(headers):
        c = t.rows[0].cells[j]
        fill_cell(c, h, bold=True, center=True)
        tcPr = c._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd'); shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),'D9D9D9')
        va = tcPr.find(qn('w:vAlign'))
        if va is not None: va.addprevious(shd)
        else: tcPr.append(shd)
    trPr = t._tbl.findall(qn('w:tr'))[0].find(qn('w:trPr'))
    if trPr is not None:
        th = OxmlElement('w:tblHeader'); trPr.append(th)

def fill_table(t, data, widths=None):
    set_header(t, data[0])
    for i,row in enumerate(data[1:]):
        for j,v in enumerate(row): fill_cell(t.rows[i+1].cells[j], v)
    if widths:
        for row in t.rows:
            for j,w in enumerate(widths): row.cells[j].width = Cm(w)

def add_fig(path, width_in=5.5, caption=None):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(); run.add_picture(path, width=Inches(width_in))
    if caption:
        cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(2); cp.paragraph_format.space_after = Pt(6)
        cp.paragraph_format.first_line_indent = Pt(0)
        r = cp.add_run(caption); r.font.name='Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体'); r.font.size=Pt(10.5)
        r.font.bold = True

# ===== 标题 =====
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('第2讲《面包切成片》·几何类教案模板示范')
r.font.name='Times New Roman'; r._element.rPr.rFonts.set(qn('w:eastAsia'),'黑体'); r.font.size=Pt(18); r.font.bold=True
p.paragraph_format.space_after = Pt(6)
para('几何类·立体涂色模板　|　120分钟全课　|　6例题主讲约50分钟　|　教师备课用', size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)

# ===== 一、备课总览 =====
heading('一、备课总览')
para('一句话：正方体涂色切块——角块恒8个，棱块12(n−2)，面块6(n−2)²，内心(n−2)³；先定位位置，再套规律，可正推也可逆推。', bold=True)
ov = [
    ['维度','内容'],
    ['整体知识点','正方体（长方体）表面涂色后均分切块，按“位置”分类计数：角块（三面涂）、棱块（两面涂）、面块（一面涂）、内心块（无涂）；可正推求各涂色数，也可逆推由某类数反求边长。'],
    ['难度定位','五年级创新班，中等偏上；核心是“从位置想数量”的空间定位思维。'],
    ['教学目标','① 会按角、棱、面、心四类位置计数；② 能由各面切刀数推出切块总数与各类涂色数；③ 能逆向由已知涂色数反推边长；④ 迁移到长方体、挖去小块等变式。'],
    ['教学重点','位置分类法：角8、棱12(n−2)、面6(n−2)²、心(n−2)³；理解每类位置的“固定数量”。'],
    ['教学难点','把“每面切几刀”转成“每边n块”；逆向反推；挖去小块后体积、表面积的变化。'],
    ['所属模块','几何·立体图形的表面与体积；为空间观念、表面积体积计算、长方体综合打底；与行程、工程无关，属纯空间计数。'],
    ['前序衔接','需先掌握：长方体、正方体的面、棱、顶点特征；体积与表面积公式；乘方（n³、n²）计算。'],
    ['后续延伸','为长方体和正方体表面积、体积综合题；切片/挖洞/拼合等立体变换；立体与平面转化打底。'],
    ['能力与思维','空间想象与定位；分类计数（不重不漏）；正向与逆向互推；数形结合。'],
]
t = new_table(len(ov),2,widths=[3.2,12.4]); fill_table(t,ov)

# ===== 二、全课模块串联与过渡 =====
heading('二、全课模块串联与过渡')
mod = [
    ['环节','环节任务','过渡要点','趣味互动'],
    ['课前测','摸底长方体和正方体特征','“魔方有6面、12棱、8角”——先确认基础','“数一数”魔方特征竞答'],
    ['故事小屋','讲涂色切块历史（欧几里得/立体研究）','“古人早就研究过立体，今天我们也切魔方”','“魔方拆解秀”：看各色块'],
    ['例1 详细示范','用课堂重构逻辑图完整走一遍（3×3×3）','讲透：角8、棱12、面6、心1','“拼魔方”摆小正方体'],
    ['例1 练一练二','当堂自检，检验独立掌握','一练巩固、二练变数；未达标补支架','—'],
    ['例2-6 模型变式','每例一个“新增钥匙”（逆推/长方体/挖去）','识别钥匙→套规律，只讲逻辑变化点','“猜边长”口算游戏'],
    ['跨学科探索','建筑粉刷/集装箱装货', '“粉刷墙面和切魔方是一回事？”','“装修小工”角色模拟'],
    ['妙题自创','学生自己出题考同桌','能出题＝真懂','“出题擂台”'],
    ['方法总结','回扣“位置分类＋正逆互推”','一图串六题收口：例1分类…例6挖去','“钥匙串”回顾'],
]
t = new_table(len(mod),4,widths=[2.6,4.4,5.4,3.2]); fill_table(t,mod)
para('下表把非例题环节（课前测、故事小屋、跨学科、妙题自创、方法总结）的话术与分层策略写全，供老师直接照讲。',size=10.5)
nep = [
    ['环节','环节目标','过渡导语','趣味互动','分层处理'],
    ['课前测（10′）','摸底长方体/正方体特征，激活旧知','“魔方几个面、几条棱、几个角？”——会了就追问“切成小正方体怎么数”','“特征快问快答”','学困：只填“面/棱/角”三栏；中等：追问“一个角块三面红对吗”；拔尖：先问“怎么数不重不漏”，引出分类'],
    ['故事小屋','借历史点燃兴趣，点明立体研究','“欧几里得早就研究立体，今天我们也切一次魔方。”','“魔方拆解秀”：拆一个，看各色块分布','学困：只记“角块三面红”；中等：说清“为什么角块恒8个”；拔尖：猜“切n刀各色块规律”再对照'],
    ['跨学科探索','把空间计数搬进建筑/装箱，体会通用性','“粉刷墙面、集装箱装货，都要数‘哪些位置要刷’——都是这一把钥匙。”','“装修小工”：算墙面涂刷位置','学困：只列“角/棱/面/心”四行；中等：算“大长方体各涂面数”；拔尖：自编“挖去一块后表面积变化”'],
    ['妙题自创','以“能出题＝真懂”检验迁移','“你已经握住钥匙，现在轮到你当出题人。”','“出题擂台”：每组自编一道，别组抢答','学困：仿例1改n；中等：换“长方体/挖去”；拔尖：加“逆推＋挖去”'],
    ['方法总结','回扣位置分类＋正逆互推','“六道题其实是一道题——先定位，再数数。”','“钥匙串”：六题的“新增钥匙”串一串','学困：复述口诀“角8、棱12、面6、心1”；中等：说清“每次变在哪一步”；拔尖：概括“任意立体切块都可按位置分类”'],
]
t = new_table(len(nep),5,widths=[2.2,2.8,3.6,3.0,3.6]); fill_table(t,nep)

# ===== 三、整讲思路主线 =====
heading('三、整讲思路主线')
para('立体涂色＝一把钥匙开六把锁：看清切法（每边几块）→按位置分类（角/棱/面/心）→套规律（8、12(n−2)、6(n−2)²、(n−2)³）→正向计数或逆向反推。抓住“位置定数量”，切多刀也能数。')
main = [
    ['层级','例题与钥匙'],
    ['第1级','例1 建模型——3×3×3分类计数（角8、棱12、面6、心1）'],
    ['第2级','例2 正推多变——切5刀、切3刀，套公式直接算各色块'],
    ['第3级','例3 逆推——已知两面红求一面红，反推边长n'],
    ['第4级','例4 长方体——按长宽高各减2后分棱、面、心计数'],
    ['第5级','例5 挖去小块——体积减1，表面积看位置（角/棱/面）'],
    ['第6级','例6 综合——既有切分又有挖去，分步计数'],
]
t = new_table(len(main),2,widths=[2.0,13.6]); fill_table(t,main)
para('每上一级只多一把“新钥匙”，其余动作沿用旧钥匙。',size=10.5)

# ===== 四、总板书大图 =====
heading('四、总板书大图·通用四步法')
para('全讲唯一板书，写黑板就按这张。')
board = [
    ['步','通用四步法（立体涂色）'],
    ['① 看切法','每面切几刀 → 每边n块（n=刀数+1），总块数=n³'],
    ['② 分位置','按位置分类：角块、棱块、面块、内心块（不重不漏）'],
    ['③ 套规律','角=8；棱=12(n−2)；面=6(n−2)²；心=(n−2)³'],
    ['④ 正推/逆推','正推求各色块；逆推由已知类反求n（再代回）'],
]
t = new_table(len(board),2,widths=[2.0,13.6]); fill_table(t,board)
para('记忆口诀：看切法，分位置，角8棱12面6心1，正推逆推都能数。',bold=True)

# 图1
add_fig(os.path.join(BASE,'fig1_cube.png'), width_in=5.2, caption='图1　3×3×3 正方体切块：按“位置”分四类计数')

# ===== 五、例1 详细拆解示范 =====
heading('五、例1　详细拆解示范（3×3×3·10分钟）')
para('课堂重构逻辑图：波利亚四步 × 苏格拉底问题串 × 分层支架')
para('课堂重构总开关：以波利亚四步为骨架，苏格拉底问题串推进（只问不答、结论由学生说出），按最近发展区分层给支架、会了即撤，三者咬合＝“思维逐层进阶”。')
q4 = [
    ['波利亚四步（骨架）','苏格拉底问题串（推进）','分层支架（给谁·给什么）','思维逐层进阶'],
    ['① 理解题目','“切两刀”后每边几块？一共多少块？涂红的有哪几种位置？','学困：提示“每边=刀数+1”；中等：问“27怎么来的”','现有水平→识别“位置分类”'],
    ['② 拟定方案','角块为什么恒8个？棱块、面块、心块各有多少？','学困：给“角8、棱12、面6、心1”模板；中等：问“棱块为什么12(n−2)”','→用位置分类计数'],
    ['③ 执行方案','三面红、两面红、一面红、无红各多少？怎么验？','学困：只填数；中等：逐类验位置', '→数清四类并验证27'],
    ['④ 回顾反思','如果切5刀、切3刀，规律还成立吗？本质是什么？','学优：多解对比；拔尖：自编切n刀并概括通式','→独立迁移到任意切法'],
]
t = new_table(len(q4),4,widths=[3.0,4.2,4.4,4.0]); fill_table(t,q4)
para('口诀：四步是骨架，问题串是推进器，支架让每类学生都够得着；能独立做一级，就撤一级。',size=10.5)
para('【例1】把一个每条棱都切成3小段的正方体（3×3×3，共27个小正方体）六个面都涂满红色，切开后：三面涂红、两面涂红、一面涂红、无涂色的各有多少个？',bold=True,size=11)
para('三面涂红（角块）＝8；两面涂红（棱块）＝12×(3−2)＝12；一面涂红（面块）＝6×(3−2)²＝6；无涂色（内心块）＝(3−2)³＝1；合计8+12+6+1＝27。')
para('易错点：把“切两刀”误当“每边2块”；漏数内心块。分层：学困只填“角8棱12”；中等追问“为什么棱块减2”；学优试“切4刀”；拔尖自编“长方体切块”。',size=10.5)

# ===== 六、例2-6 变式 =====
variants = [
    ('六、例2　变式·正推多变（8分钟）',
     '【例2】把一个六面都涂红的正方体，每一面等距离切4刀，切成了125个相同的小正方体。三面红、两面红、一面红、无涂色各多少个？',
     [['变式要点（新增钥匙）','识别信号','套模型时改哪一步','关键一问'],
      ['正推多变：n=5直接套公式','“切4刀”→每边5块','第三步：n=5代入（角8、棱36、面54、心27）','切4刀每边是几块？']],
     '易错点：把“切4刀”当“每边4块”（应每边5块）。分层：学困只练“n=刀数+1”；中等追问“为什么+1”；拔尖自编“切n刀通式”。','答案：8、36、54、27，合计125'),
    ('七、例3　变式·逆推（8分钟）',
     '【例3】一个涂满红的正方体，每面等距切若干刀后，其中两面红的一共60块，求一面红的有多少块？',
     [['变式要点（新增钥匙）','识别信号','套模型时改哪一步','关键一问'],
      ['逆推：已知两面红反求n','“两面红共60”→12(n−2)=60','第四步先反求n=7，再算一面红=6×5²','两面红公式是什么？反推n？']],
     '易错点：不会反推n。分层：学困只填“12(n−2)=60”；中等追问“n−2=5怎么来”；拔尖自编“已知一面红反求两面红”。','答案：150（12(n−2)=60→n=7，一面红6×25=150）'),
    ('八、例4　变式·长方体（8分钟）',
     '【例4】一个长5、宽3、高2的长方体六个面涂满红漆，切成1×1×1的小长方体，三面、两面、一面、无涂色各多少块？',
     [['变式要点（新增钥匙）','识别信号','套模型时改哪一步','关键一问'],
      ['长方体：按长宽高各减2分位置','“长5宽3高2”→非正方体','第三步：角8；棱4[(5−2)+(3−2)+(2−2)]；面2[(3×1)+(1×0)+(0×3)]；心(3)(1)(0)','长方体各减2后怎么分？']],
     '易错点：沿用正方体“12棱、6面”未按长宽高调整。分层：学困只算角块；中等追问“棱块怎么分三组”；拔尖自编“更大长方体”。','答案：三面8；两面16；一面6；无0（角8、棱16、面6、心0）'),
    ('九、例5　变式·挖去小块（8分钟）',
     '【例5】一个长5、宽3、高2的长方体，从角上挖去一块1×1×1的小正方体，剩下的体积和表面积各是多少？',
     [['变式要点（新增钥匙）','识别信号','套模型时改哪一步','关键一问'],
      ['挖去：体积减1，表面积看位置','“角上挖去”→原表面积不变','第五步：体积30−1=29；表面积=原62（角块外露3面又新露3面）','角上挖去，表面积变不变？']],
     '易错点：误以为挖去一定减表面积。分层：学困只算体积；中等追问“角/棱/面挖去有何不同”；拔尖自编“棱上挖去”。','答案：体积29；表面积仍为62（角上挖去面积不变）'),
    ('十、例6　变式·综合（7分钟）',
     '【例6】把一个每条棱切成4小段的正方体涂红切开，再从角上挖去一块1×1×1，剩下小正方体中两面红的有多少个？',
     [['变式要点（新增钥匙）','识别信号','套模型时改哪一步','关键一问'],
      ['综合：切分＋挖去分步','先切4段(n=4)再挖角','第五步：两面红原24，挖去角块(三面红)不影响两面红，仍24','挖去角块会去掉两面红吗？']],
     '易错点：把挖去角块误当减少两面红（角块是三面红）。分层：学困只算切分；中等追问“角块算几面红”；拔尖自编“挖去棱块后两面红变化”。','答案：24（4×4×4两面红24，角块为三面红，挖去不影响两面红）'),
]
for title,q,v,err,ans in variants:
    heading(title)
    para(q,bold=True,size=11)
    t = new_table(len(v),4,widths=[3.4,3.8,4.6,3.8]); fill_table(t,v)
    para(f'{err}　参考答案：{ans}',size=10.5)

# 图2
add_fig(os.path.join(BASE,'fig2_reverse.png'), width_in=5.0, caption='图2　逆推示意：由两面红60 反求每边n=7，再算一面红')

# ===== 十一、速查表 =====
heading('十一、附：练一／练二答案速查表')
quick = [
    ['位置','题目简述','答案','提示'],
    ['例1·练一','每面切4刀（5×5×5），各涂色数','8、36、54、27','n=5：角8、棱36、面54、心27'],
    ['例1·练二','切三刀分64块（4×4×4），各涂色数','8、24、24、8','n=4：角8、棱24、面24、心8'],
    ['例2·练一','每面切n刀，两面红36，求一面红','54','12(n−2)=36→n=5，面6×9=54'],
    ['例2·练二','切成125块（5×5×5），各涂色数','8、36、54、27','同例1练一'],
    ['例3·练一','长5宽3高2涂红，各涂色数','8、16、6、0','角8；棱16；面6；心0'],
    ['例3·练二','长5宽3高2涂红，两面红与一面红','16、6','棱4[(3)+(1)+(0)]=16；面2[3×1]=6'],
    ['例4·练一','长5宽3高2角上挖1×1×1，体积表面积','29、62','体积30−1；表面积不变'],
    ['例4·练二','长5宽3高2棱上挖1×1×1，表面积','64','棱上挖去面积+2（新露4面−外露2面）'],
]
t = new_table(len(quick),4,widths=[2.2,5.2,2.0,6.2]); fill_table(t,quick)
para('注：答案均独立核算，印发学生前请快速复核。',size=10.5)

# ===== 十二、总结对比 =====
heading('十二、总结·六题解题思路共性与差异对比')
para('六题共用同一条“骨架”：看切法→分位置→套规律→正推/逆推。差异只在三处——正方体还是长方体、正推还是逆推、要不要挖去。')
cmp = [
    ['例题','几何对象','新增钥匙（认知落差）','关键一步','正推/逆推','设问对象'],
    ['例1 3×3×3','正方体','无（打地基）','角8、棱12、面6、心1','正推','各涂色数'],
    ['例2 切5刀','正方体','n=刀数+1','n=5代入','正推','各涂色数'],
    ['例3 逆推','正方体','已知一类反求n','12(n−2)=60→n=7','逆推','一面红'],
    ['例4 长方体','长方体','按长宽高各减2','棱4[(a−2)+…]','正推','各涂色数'],
    ['例5 挖去','长方体','体积减1、表面积看位置','角上挖去面积不变','逆推','体积/表面积'],
    ['例6 综合','正方体+挖去','分步计数','先切分再挖角','正推','两面红'],
]
t = new_table(len(cmp),6,widths=[2.6,2.6,3.0,3.4,2.0,2.2]); fill_table(t,cmp)
para('一句话：例1分类、例2套n、例3逆推、例4长方体、例5挖去、例6综合。抓牢“位置定数量”，立体涂色就通了。',bold=True)

def fix_all_runs():
    for p in doc.paragraphs:
        for r in p.runs:
            rPr = r._element.get_or_add_rPr(); rf = rPr.find(qn('w:rFonts'))
            if rf is None: rf = OxmlElement('w:rFonts'); rPr.insert(0, rf)
            rf.set(qn('w:eastAsia'),'宋体')
    for tb in doc.tables:
        for row in tb.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        rPr = r._element.get_or_add_rPr(); rf = rPr.find(qn('w:rFonts'))
                        if rf is None: rf = OxmlElement('w:rFonts'); rPr.insert(0, rf)
                        rf.set(qn('w:eastAsia'),'宋体')
fix_all_runs()
doc.save(TARGET)
print('saved', TARGET)
