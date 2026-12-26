from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from math import floor
import sys

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / '图标'
OUT.mkdir(exist_ok=True)
GREEN = '#16875C'
INK = '#24775C'
MINT = '#E1F6EC'
WHITE = '#F7FCF9'
GROUPS = ('chageGroup', 'chageSplit', 'chageNavigation', 'chageBatch', 'chageSheetView')

def icon(kind, size):
    # Draw each size on its own grid, then antialias its contours.
    scale = 12
    im = Image.new('RGBA', (size * scale, size * scale))
    draw = ImageDraw.Draw(im)
    def pts(points):
        return [(round(x*scale), round(y*scale)) for x,y in points]
    def line(points, color=INK, width=1.7):
        draw.line(pts(points), fill=color, width=round(width*scale), joint='curve')
    def poly(points, fill, edge=None, width=1.6):
        draw.polygon(pts(points), fill=fill)
        if edge: line(points+[points[0]], edge, width)
    def box(x,y,r,b,fill, edge=None, w=1.7, rad=1):
        draw.rounded_rectangle(pts([(x,y),(r,b)]), radius=round(rad*scale),
                               fill=fill, outline=edge,width=round(w*scale))
    small = size == 16
    if kind == 'chageHome':
        with Image.open(ROOT / '素材' / '关于查哥' / 'portrait.png') as portrait:
            avatar = portrait.convert('RGBA')
        mask = Image.new('L', avatar.size)
        ImageDraw.Draw(mask).ellipse((0, 0, avatar.width-1, avatar.height-1), fill=255)
        avatar.putalpha(mask)
        return avatar.resize((size, size), Image.Resampling.LANCZOS)
    if kind in GROUPS:
        # Collapsed groups use a 32-unit canvas, with fewer details at 16 px.
        scale = im.width / 32
        def circle(x, y, radius, fill, edge=None, width=2):
            draw.ellipse(pts([(x-radius, y-radius), (x+radius, y+radius)]),
                         fill=fill, outline=edge, width=round(width*scale))
        if kind == 'chageGroup':
            for y in (7, 25):
                line([(8, y), (11, y), (18, 16), (24, 16)], GREEN, 3.6)
                box(2, y-4, 10, y+4, MINT, GREEN, 2, 1.5)
            poly([(21, 9), (31, 16), (21, 23)], GREEN)
        elif kind == 'chageSplit':
            violet = '#8760D6'
            for y in (8, 24):
                line([(9, 16), (12, 16), (19, y), (24, y)], violet, 3.6)
                poly([(22, y-6), (31, y), (22, y+6)], violet)
            box(2, 11, 12, 21, '#F0E8FF', violet, 2, 2)
        elif kind == 'chageNavigation':
            teal = '#138794'
            circle(16, 16, 14.5, '#E1FAFC', teal, 2.5)
            if not small:
                for x, y in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                    line([(16+9*x, 16+9*y), (16+12*x, 16+12*y)], teal, 1.6)
            poly([(8, 24), (12, 12), (20, 20)], '#18506F')
            poly([(24, 8), (12, 12), (20, 20)], '#E64F3A')
            circle(16, 16, 1.8, WHITE)
        elif kind == 'chageBatch':
            edge = '#AC680E'
            poly([(2, 26), (2, 5), (12, 5), (15, 8), (28, 8), (28, 26)],
                 '#F4A824', edge, 1.8)
            box(5, 10, 26, 18, '#FFF9E5', rad=1)
            poly([(2, 27), (5, 13), (30.5, 13), (27.5, 27)], '#FFD866', edge, 1.8)
        else:
            blue = '#2876BB'
            box(1, 3, 26, 25, '#DAEFFF', blue, 2, 2)
            box(2, 4, 25, 10, blue)
            for x in (9, 17):
                line([(x, 9), (x, 24)], blue, 1.5)
            for y in (14, 19):
                line([(2, y), (25, y)], blue, 1.5)
            # Eye over the lower right of the worksheet.
            poly([(10, 22), (14, 17.5), (18, 15.5), (23, 15.5), (27, 17.5),
                  (31, 22), (27, 26.5), (23, 28.5), (18, 28.5), (14, 26.5)],
                 '#FFFFFF', '#17558E', 2)
            circle(20.5, 22, 4, blue)
            if not small:
                circle(19, 20.5, 1.2, '#FFFFFF')
    elif kind in ('residentId', 'bankAmount', 'colorStats'):
        scale = im.width / 32
        if kind == 'residentId':
            blue = '#186AA3'
            box(1, 5, 31, 27, '#EBF6FF', blue, 2.2, 3)
            draw.ellipse(pts([(6, 9), (13, 16)]), fill=blue)
            box(4.5, 17, 14.5, 23, blue, rad=3)
            for y, end in ((11, 26), (16, 23), (21, 27)):
                line([(17, y), (end, y)], blue, 2.3)
        elif kind == 'bankAmount':
            box(1, 6, 31, 26, MINT, GREEN, 2.1, 3)
            line([(10, 10), (16, 16), (22, 10)], INK, 2.5)
            line([(16, 16), (16, 23)], INK, 2.5)
            for y in (16, 20):
                line([(10, y), (22, y)], INK, 2.2)
            for y, x, dx in ((5, 25, -5), (27, 7, 5)):
                poly([(x, y), (x+dx, y-5), (x+dx, y+5)], GREEN)
        else:
            for x, top, color in ((2, 17, '#DC5742'), (12, 4, '#188568'), (22, 10, '#3977C4')):
                box(x, top, x+8, 29, color, rad=1.5)
    elif kind == 'donate':
        k = size / 32
        # Heart above an open hand.
        heart = [(16,17), (7,9), (7,6), (9,3), (13,3), (16,6),
                 (19,3), (23,3), (25,6), (25,9)]
        poly([(x*k, y*k) for x, y in heart], GREEN)
        hand = [(3,22), (8,18), (12,18), (17,21), (21,21), (22,23),
                (27,19), (30,20), (30,22), (20,29), (12,29), (3,26)]
        poly([(x*k, y*k) for x, y in hand], MINT, INK, 1.5*k)
    elif kind == 'askAI':
        k = size / 32
        box(2*k, 3*k, 30*k, 24*k, GREEN, rad=5*k)
        poly([(6*k,22*k), (6*k,30*k), (16*k,22*k)], GREEN)
        line([(8*k,19*k), (12.5*k,8*k), (17*k,19*k)], WHITE, 2.4*k)
        line([(10*k,15*k), (15*k,15*k)], WHITE, 2*k)
        line([(22*k,8*k), (22*k,19*k)], WHITE, 2.7*k)
    elif kind == 'checkUpdates':
        k = size / 32
        draw.arc(pts([(4*k, 4*k), (28*k, 28*k)]), 40, 325, fill=GREEN, width=round(3*k*scale))
        poly([(28*k, 4*k), (28*k, 13*k), (20*k, 12*k)], GREEN)
        line([(16*k, 10*k), (16*k, 22*k)], INK, 2.8*k)
        line([(11*k, 17*k), (16*k, 22*k), (21*k, 17*k)], INK, 2.8*k)
    elif kind == 'removeHyperlinks':
        k = size / 32
        # Broken chain with two open links and short break marks.
        for points in ([(14, 17), (11, 20), (8, 20), (5, 17), (5, 14), (10, 9), (13, 9)],
                       [(18, 15), (21, 12), (24, 12), (27, 15), (27, 18), (22, 23), (19, 23)]):
            line([(x*k, y*k) for x, y in points], GREEN, 3*k)
        line([(16*k, 9*k), (18*k, 4*k)], INK, 2*k)
        line([(16*k, 23*k), (14*k, 28*k)], INK, 2*k)
    elif kind == 'pasteVisible':
        k = size / 32
        stroke = max(1, 2*k)
        box(3*k, 4*k, 24*k, 30*k, WHITE, INK, stroke, 2*k)
        box(8*k, 1*k, 19*k, 8*k, MINT, INK, stroke, 2*k)
        for y in (12, 24):
            line([(7*k, y*k), (17*k, y*k)], GREEN, 3*k)
        for x in (7, 12):
            line([(x*k, 18*k), ((x+3)*k, 18*k)], '#8EB7A7', stroke)
        poly([(16*k, 13*k), (31*k, 13*k), (26*k, 20*k), (26*k, 26*k),
              (21*k, 24*k), (21*k, 20*k)], GREEN, WHITE, k)
    elif kind == 'unmergeFill':
        k = size / 32
        stroke = max(1, 2*k)
        box(2*k, 2*k, 19*k, 30*k, MINT, INK, stroke, 2*k)
        for y in (11, 21):
            line([(3*k, y*k), (18*k, y*k)], INK, stroke)
        for y in (7, 16, 25):
            line([(7*k, y*k), (14*k, y*k)], GREEN, max(1, 2.5*k))
        line([(25.5*k, 4*k), (25.5*k, 22*k)], GREEN, 3*k)
        poly([(20*k, 20*k), (31*k, 20*k), (25.5*k, 29*k)], GREEN)
    elif kind == 'splitLines':
        k = size / 32
        stroke = max(1, 2*k)
        for y in (2, 12, 22):
            box(8*k, y*k, 24*k, (y+8)*k, MINT, INK, stroke, k)
            line([(12*k, (y+4)*k), (20*k, (y+4)*k)], INK, max(.8, 1.5*k))
        for x, direction in ((1, 1), (31, -1)):
            poly([(x*k, 16*k), ((x+5*direction)*k, 11*k), ((x+5*direction)*k, 21*k)], GREEN)
    elif kind == 'mergeIntoOne':
        k = size / 32
        stroke = max(1, 2*k)
        box(7*k, 2*k, 25*k, 30*k, MINT, INK, stroke, 2*k)
        for y in (10, 16, 22):
            line([(11*k, y*k), (21*k, y*k)], INK, stroke)
        for x, direction in ((0, 1), (32, -1)):
            poly([(x*k, 11*k), (x*k, 21*k), ((x+6*direction)*k, 16*k)], GREEN)
    elif kind == 'mergeVertical':
        k = size / 32
        stroke = max(1, 2*k)
        box(2*k, 2*k, 30*k, 30*k, WHITE, INK, stroke, 2*k)
        box(3*k, 3*k, 18*k, 29*k, GREEN, rad=k)
        line([(18*k, 3*k), (18*k, 29*k)], INK, stroke)
        for y in (11, 21):
            line([(18*k, y*k), (29*k, y*k)], INK, stroke)
        for y, direction in ((6, 1), (26, -1)):
            line([(10.5*k, y*k), (10.5*k, (y+5*direction)*k)], WHITE, 2.5*k)
            poly([(6*k, (y+4*direction)*k), (15*k, (y+4*direction)*k),
                  (10.5*k, (y+9*direction)*k)], WHITE)
    elif kind == 'merge':
        if small:
            for x,d in [(2,1),(14,-1)]:
                line([(x,1),(x+3*d,4)],GREEN,1.5)
                poly([(x+4*d,5.5),(x+.2*d,4.8),(x+3.7*d,1.8)],GREEN)
            box(1,6.5,15,15,WHITE,INK,1.4)
            line([(3,9.5),(13,9.5)],GREEN,1.4)
            line([(3,12),(11,12)],INK,1)
        else:
            for x,d in [(5,1),(27,-1)]:
                line([(x,2),(x+6*d,8)],GREEN,2.6)
                poly([(x+8*d,10.7),(x+1*d,9.4),(x+7.4*d,3.3)],GREEN)
            box(2,12,30,30,WHITE,INK,2,2)
            for y,w in [(17,22),(21,22),(25,15)]:
                line([(5,y),(5+w,y)],GREEN if y==17 else INK,1.7)
    elif kind in ('officialAccount', 'contactChage', 'qqGroup'):
        # Draw at 32 logical units, with the same outline and green accent as the other groups.
        k = size / 32
        def outline(points, fill=WHITE):
            poly([(x*k, y*k) for x,y in points], fill, INK, 1.8*k)
        def dot(x, y, radius, fill=GREEN):
            draw.ellipse(pts([((x-radius)*k,(y-radius)*k),((x+radius)*k,(y+radius)*k)]), fill=fill)
        if kind == 'officialAccount':
            outline([(8,17),(13,17),(16,28),(11,28)])
            outline([(3,11),(12,11),(25,4),(25,24),(12,18),(3,18)], MINT)
            line([(25*k,4*k),(25*k,24*k)], GREEN, 2.8*k)
            line([(28*k,12*k),(31*k,10*k)], GREEN, 2*k)
            line([(28*k,16*k),(31*k,17*k)], GREEN, 2*k)
        elif kind == 'contactChage':
            outline([(3,5),(28,5),(28,23),(14,23),(7,29),(7,23),(3,23)], MINT)
            for x in (9,16,23):
                dot(x,14,1.7)
        else:
            for x in (7,25):
                dot(x,11,3.2,INK)
                box((x-5)*k,16*k,(x+5)*k,24*k,MINT,INK,1.6*k,3*k)
            dot(16,9,5)
            box(8*k,16*k,24*k,29*k,WHITE,GREEN,2*k,4*k)
    elif kind in ('stack','collect'):
        # Two source files above one destination. Tabs distinguish a collection from a single ledger.
        k=size/32
        def rect(a,b,c,d,color,edge=INK):
            box(a*k,b*k,c*k,d*k,color,edge,max(.9,1.6*k),k)
        for x in (4,19):
            rect(x,1,x+9,10,MINT)
            line([((x+2)*k,5*k),((x+7)*k,5*k)],GREEN,max(.8,1.4*k))
        line([(16*k,10*k),(16*k,14*k)],GREEN,max(1,2*k))
        poly([(12*k,12*k),(20*k,12*k),(16*k,16*k)],GREEN)
        rect(2,17,30,29,WHITE)
        if kind=='collect':
            for x in (4,12.5,21):
                rect(x,25,x+7,31,GREEN if x==12.5 else MINT)
        else:
            for y in (21,25):
                line([(5*k,y*k),(27*k,y*k)],GREEN,max(.8,1.6*k))
    elif kind in ('exportSheets', 'sheetIndex', 'backIndex', 'listFiles', 'nameBooks', 'nameSheets',
                  'showSheets', 'spotlight'):
        k = size/32
        def stroke(points, color=GREEN, width=2.2):
            line([(x*k, y*k) for x, y in points], color, width*k)
        def panel(l, t, r, b):
            box(l*k, t*k, r*k, b*k, WHITE, INK, 2*k, k)
        if kind == 'showSheets':
            panel(3, 8, 25, 28)
            panel(7, 4, 29, 24)
            stroke([(10, 14), (15, 10), (21, 10), (26, 14), (21, 18), (15, 18), (10, 14)])
            box(16*k, 12*k, 20*k, 16*k, GREEN)
        elif kind == 'spotlight':
            panel(2, 3, 30, 29)
            box(3*k, 12*k, 29*k, 19*k, MINT)
            box(12*k, 4*k, 19*k, 28*k, MINT)
            box(12*k, 12*k, 19*k, 19*k, GREEN)
            for pos in (11, 20):
                stroke([(pos, 5), (pos, 27)], INK, 1.2)
                stroke([(4, pos), (28, pos)], INK, 1.2)
        elif kind == 'listFiles':
            panel(2, 8, 30, 28)
            stroke([(3, 8), (3, 5), (12, 5), (15, 8)])
            for y in (15, 21):
                stroke([(6, y), (17, y)])
                stroke([(21, y), (26, y)], INK)
        elif kind in ('nameBooks', 'nameSheets'):
            panel(3, 3, 23, 25)
            stroke([(6, 9), (19, 9)])
            if kind == 'nameSheets':
                panel(5, 21, 14, 27)
            else:
                stroke([(7, 14), (14, 14)], INK)
                stroke([(7, 18), (14, 18)], INK)
            box(17*k, 17*k, 31*k, 31*k, GREEN, GREEN, k, 2*k)
            stroke([(20, 24), (28, 24)], WHITE)
            stroke([(24, 20), (24, 28)], WHITE)
        elif kind == 'exportSheets':
            panel(2, 3, 20, 24)
            stroke([(4, 9), (18, 9)])
            panel(15, 13, 30, 30)
            stroke([(18, 20), (27, 20)])
            stroke([(18, 24), (25, 24)])
        elif kind == 'sheetIndex':
            panel(3, 2, 28, 30)
            for y in (9, 16, 23):
                stroke([(7, y), (10, y)], GREEN, 3)
                stroke([(13, y), (24, y)], INK)
        else:
            panel(3, 2, 24, 29)
            stroke([(7, 8), (18, 8)])
            stroke([(29, 13), (29, 21), (13, 21)], GREEN, 4)
            stroke([(18, 15), (12, 21), (18, 27)], GREEN, 4)
    elif kind == 'tabs':
        if small:
            box(0.7,2,15.3,13,WHITE,INK,1.45)
            line([(2,5),(14,5)],GREEN,1.2)
            for x in [1.5,6,10.5]:
                box(x,10,x+3.6,14,MINT if x!=6 else GREEN,INK,0.9,.5)
        else:
            box(1.5,4,30.5,26,WHITE,INK,2,2)
            line([(3,10),(29,10)],GREEN,2)
            line([(6,15),(22,15)],INK,1.5)
            for x in [3.5,12,20.5]:
                box(x,21,x+7.5,28.5,GREEN if x==12 else MINT,INK,1.5,1.4)
    else:
        for x in ([.7,9.2] if small else [2,18]):
            w,h,y = (6.1,10.5,2.5) if small else (12,20,6)
            fold=2.6 if small else 4.7
            poly([(x,y),(x+w-fold,y),(x+w,y+fold),(x+w,y+h),(x,y+h)],WHITE,INK,1.2 if small else 1.85)
            poly([(x+w-fold,y),(x+w-fold,y+fold),(x+w,y+fold)],GREEN)
            line([(x+1.2,y+h*.6),(x+w-1.2,y+h*.6)],GREEN,1 if small else 1.8)
    return im.resize((size,size),Image.Resampling.LANCZOS)

names=[('merge','当前簿选表合并'),('collect','多簿合为多表'),('stack','多簿合为一表'),('mergeVertical','纵向合并'),('mergeIntoOne','合并归一')]
names += [('tabs','按列拆成工作表'),('files','按列拆成工作簿')]
names += [('exportSheets','逐表另存工作簿'),('splitLines','拆分成行'),('unmergeFill','拆分填充')]
names += [('sheetIndex','生成工作表目录'),('backIndex','添加返回目录链接')]
names += [('removeHyperlinks','去除超链接')]
names += [('listFiles','提取文件名'),('nameBooks','按名称建工作簿'),('nameSheets','按名称建工作表')]
names += [('pasteVisible','可见粘贴'),('showSheets','取消隐藏所有工作表'),('spotlight','聚光灯')]
data_tools = [('residentId','身份证提取'),('bankAmount','金额互转'),('colorStats','颜色统计')]
names += data_tools
names += [('askAI','呼叫 AI')]
names += [('officialAccount','关注公众号'),('contactChage','联系查哥'),('qqGroup','加入QQ群'),('chageHome','查哥主页')]
names += [('donate','自愿捐赠'),('checkUpdates','检查更新')]
only_tools = '--data-tools-only' in sys.argv
for key in (() if only_tools else GROUPS):
    for size in (16, 32):
        icon(key, size).save(OUT / f'{key}-{size}.png')
if '--groups-only' in sys.argv:
    sys.exit()
for key,_ in (data_tools if only_tools else names):
    for size in (16,32):
        icon(key,size).save(OUT/f'{key}-{size}.png')
# Preview shows the exact PNG files on light and dark surfaces.
preview=Image.new('RGB',(len(names)*180,244),'white')
d=ImageDraw.Draw(preview)
fontpath='C:/Windows/Fonts/msyh.ttc'
font=ImageFont.truetype(fontpath,17)
for row,(bg,fg) in enumerate([('#F8FBF9','#20392D'),('#252B29','#F1F6F3')]):
    y=row*122
    d.rectangle([0,y,preview.width,y+121],fill=bg)
    for i,(key,label) in enumerate(names):
        x=90+i*180
        image=Image.open(OUT/f'{key}-32.png')
        preview.paste(image,(x-16,y+20),image)
        d.text((x,y+73),label,font=font,fill=fg,anchor='mm')
        mini=Image.open(OUT/f'{key}-16.png')
        preview.paste(mini,(x-8,y+93),mini)
preview.save(OUT/'按钮预览.png')

