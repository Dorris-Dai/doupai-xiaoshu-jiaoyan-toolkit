# -*- coding: utf-8 -*-
from PIL import Image, ImageDraw, ImageFont
import os

OUT = os.path.dirname(os.path.abspath(__file__))

def font(sz):
    for p in ['/System/Library/Fonts/PingFang.ttc','/System/Library/Fonts/STHeiti Medium.ttc','/System/Library/Fonts/Hiragino Sans GB.ttc']:
        if os.path.exists(p):
            try: return ImageFont.truetype(p, sz)
            except Exception: pass
    return ImageFont.load_default()

# 图1：3x3x3 正方体切块示意图（正面看3x3，标注角/棱/面/心）
def cube_face():
    W,H = 620,520
    img = Image.new('RGB',(W,H),'white'); d = ImageDraw.Draw(img)
    f = font(20); fb = font(26)
    # 大正方形轮廓
    ox,oy,size = 60,60,300
    d.rectangle([ox,oy,ox+size,oy+size], outline='#333', width=3)
    # 3x3 分割线
    cell = size//3
    for i in range(1,3):
        d.line([ox+cell*i,oy,ox+cell*i,oy+size], fill='#333', width=2)
        d.line([ox,oy+cell*i,ox+size,oy+cell*i], fill='#333', width=2)
    # 分类着色：角块(三面)红、棱块(两面)橙、面块(一面)黄、中心(无)白
    colors = {(0,0):'#E74C3C',(0,2):'#E74C3C',(2,0):'#E74C3C',(2,2):'#E74C3C',  # 角
              (0,1):'#F39C12',(1,0):'#F39C12',(1,2):'#F39C12',(2,1):'#F39C12',  # 棱
              (1,1):'#FDF5E6'}  # 面(正中心，正面仅见一面)
    for r in range(3):
        for c in range(3):
            x0=ox+cell*c+3; y0=oy+cell*r+3; x1=ox+cell*(c+1)-3; y1=oy+cell*(r+1)-3
            col = colors.get((r,c),'#FDF5E6')
            d.rectangle([x0,y0,x1,y1], fill=col, outline='#aaa', width=1)
    # 右侧说明
    sx = ox+size+40
    items = [('三面涂色（角块）','#E74C3C','8个'),('两面涂色（棱块）','#F39C12','12个'),
             ('一面涂色（面块）','#FDF5E6','6个'),('无涂色（内心块）','#DDDDDD','1个')]
    for i,(name,col,n) in enumerate(items):
        yy = 60+i*70
        d.rectangle([sx,yy,sx+40,yy+40], fill=col, outline='#333', width=2)
        d.text((sx+50,yy+8), name, font=f, fill='#222')
        d.text((sx+50,yy+34), n, font=fb, fill='#C0392B')
    # 内心示意（放大）
    d.text((60,oy+size+20),'注：内心块（无色）藏在最中心，正面看不到。',font=f,fill='#555')
    d.text((60,oy+size+45),'规律：角块恒为8个；棱块12(n−2)；面块6(n−2)²；内心(n−2)³。',font=f,fill='#555')
    img.save(os.path.join(OUT,'fig1_cube.png'))
    print('fig1 saved')

# 图2：逆推示意（两面红60→n=7）条形/过程图
def reverse_fig():
    W,H=760,300
    img=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(img)
    f=font(22); fb=font(26)
    steps=[('两面红 60 块','12(n−2)=60','n−2=5 → n=7','一面红 6×5²=150 块')]
    # 画流程箭头
    d.text((30,60),'已知：两面涂色',font=fb,fill='#222')
    d.text((30,120),'12(n−2)=60',font=fb,fill='#C0392B')
    d.text((30,180),'n−2=5 → 每边 n=7',font=fb,fill='#222')
    d.text((30,240),'一面涂色 = 6(n−2)² = 6×25 = 150',font=fb,fill='#C0392B')
    img.save(os.path.join(OUT,'fig2_reverse.png'))
    print('fig2 saved')

cube_face(); reverse_fig()
