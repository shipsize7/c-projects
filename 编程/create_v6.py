# -*- coding: utf-8 -*-
"""v6: 终极版 — 统一标题栏·页脚·字体 + 精炼内容 + 数据高亮 + 图标"""
from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

NAVY  = RGBColor(0x11,0x18,0x27);  GRAY  = RGBColor(0xE8,0xEC,0xF0)
WHITE = RGBColor(0xFF,0xFF,0xFF);  BLACK = RGBColor(0x1A,0x1A,0x1A)
BLUE  = RGBColor(0x2D,0x5F,0x8A);  GOLD  = RGBColor(0xE8,0x6A,0x17)
GREEN = RGBColor(0x27,0xAE,0x60);  RED   = RGBColor(0xC0,0x39,0x2B)
LGRAY = RGBColor(0x99,0x99,0x99);  DGRAY = RGBColor(0x66,0x77,0x88)

WIMG = "d:/C/大创/word_images"
OIMG = "d:/C/大创/images"

prs = Presentation()
prs.slide_width  = Cm(33.867); prs.slide_height = Cm(19.05)
SW, SH = prs.slide_width, prs.slide_height
bl = prs.slide_layouts[6]
TOTAL = 27; SCHOOL = "沧州交通学院"
PROJ = "基于STM32单片机的智能晾衣架控制系统"

def ns(): return prs.slides.add_slide(bl)
def bg(s,c): s.background.fill.solid(); s.background.fill.fore_color.rgb = c
def rr(s,l,t,w,h,fc=None):
    sh=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,l,t,w,h); sh.line.fill.background()
    if fc: sh.fill.solid(); sh.fill.fore_color.rgb = fc
    return sh
def ov(s,l,t,w,h,fc):
    sh=s.shapes.add_shape(MSO_SHAPE.OVAL,l,t,w,h); sh.line.fill.background()
    sh.fill.solid(); sh.fill.fore_color.rgb = fc
    return sh
def tx(s,l,t,w,h,text,fs=18,fc=BLACK,b=False,al=PP_ALIGN.LEFT,fn='Microsoft YaHei'):
    bx=s.shapes.add_textbox(l,t,w,h); tf=bx.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=text; p.font.size=Pt(fs); p.font.color.rgb=fc
    p.font.bold=b; p.font.name=fn; p.alignment=al
    return bx
def mtx(s,l,t,w,h,lines,fs=18,fc=BLACK):
    bx=s.shapes.add_textbox(l,t,w,h); tf=bx.text_frame; tf.word_wrap=True
    for i,line in enumerate(lines):
        if isinstance(line,str): txt,bd,fz=line,False,fs
        else: txt=line[0]; bd=line[1] if len(line)>1 else False; fz=line[2] if len(line)>2 else fs
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.text=txt; p.font.size=Pt(fz); p.font.color.rgb=fc; p.font.bold=bd
        p.font.name='Microsoft YaHei'; p.space_after=Pt(6)
    return bx
def img_fit(s,path,l,t,w):
    if os.path.exists(path):
        pic=s.shapes.add_picture(path,l,t,w); return pic
    return None
def img_h(s,path,l,t,h):
    if os.path.exists(path):
        pic=s.shapes.add_picture(path,l,t); ratio=h/pic.height
        pic.height=int(h); pic.width=int(pic.width*ratio); return pic
    return None

# ═══ 统一组件 ═══
def header(s,num,title,sub=None):
    """全PPT统一的深蓝色标题栏"""
    rr(s,Cm(0),Cm(0),SW,Cm(2.5),NAVY)
    rr(s,Cm(0),Cm(2.5),SW,Cm(0.12),GOLD)
    ov(s,Cm(1.5),Cm(0.35),Cm(1.8),Cm(1.8),GOLD)
    tx(s,Cm(1.8),Cm(0.45),Cm(1.2),Cm(1.5),num,fs=24,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    tx(s,Cm(3.8),Cm(0.5),Cm(28),Cm(1.3),title,fs=28,fc=WHITE,b=True,fn='SimHei')
    if sub: tx(s,Cm(3.8),Cm(1.5),Cm(28),Cm(0.8),sub,fs=13,fc=RGBColor(0xBB,0xCC,0xDD))

def footer(s,n):
    """全PPT统一的底部脚注栏"""
    rr(s,Cm(0),Cm(18.15),SW,Cm(0.85),NAVY)
    tx(s,Cm(1.5),Cm(18.25),Cm(10),Cm(0.6),SCHOOL,fs=10,fc=RGBColor(0xAA,0xBB,0xCC))
    tx(s,Cm(27),Cm(18.25),Cm(6),Cm(0.6),f"{n}/{TOTAL}",fs=10,fc=RGBColor(0xAA,0xBB,0xCC),al=PP_ALIGN.RIGHT)
    tx(s,Cm(13),Cm(18.25),Cm(12),Cm(0.6),PROJ,fs=9,fc=RGBColor(0x88,0x99,0xAA),al=PP_ALIGN.CENTER)

def card(s,l,t,w,h,title,lines,tfs=18,bfs=15,tc=NAVY):
    rr(s,l,t,w,h,GRAY); rr(s,l,t,Cm(0.15),h,NAVY)
    tx(s,l+Cm(0.6),t+Cm(0.2),w-Cm(1),Cm(0.8),title,fs=tfs,fc=tc,b=True,fn='SimHei')
    y=t+Cm(1.1)
    for line in lines:
        if line: tx(s,l+Cm(0.8),y,w-Cm(1.2),Cm(0.7),line,fs=bfs,fc=BLACK); y+=Cm(0.75)

def data_box(s,l,t,w,h,num,label,clr=BLUE):
    """突出数据的大数字卡片"""
    rr(s,l,t,w,h,GRAY); rr(s,l,t,w,Cm(0.1),clr)
    tx(s,l+Cm(0.3),t+Cm(0.3),w-Cm(0.6),Cm(1.0),num,fs=30,fc=clr,b=True,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),t+Cm(1.5),w-Cm(0.6),Cm(1.2),label,fs=12,fc=BLACK,al=PP_ALIGN.CENTER)

# ╔══════════════════════════════════════╗
# SLIDE 1  封面
# ╚══════════════════════════════════════╝
s=ns(); bg(s,NAVY); rr(s,Cm(0),Cm(0),SW,Cm(0.1),GOLD)
tx(s,Cm(3),Cm(3.5),Cm(28),Cm(3),PROJ,fs=38,fc=WHITE,b=True,al=PP_ALIGN.CENTER,fn='SimHei')
rr(s,Cm(12),Cm(7.0),Cm(10),Cm(0.05),GOLD)
tx(s,Cm(3),Cm(7.8),Cm(28),Cm(1.5),"大学生创新创业训练计划  ·  创新训练项目",fs=16,fc=RGBColor(0xCC,0xDD,0xEE),al=PP_ALIGN.CENTER)
for i,(txt,fz) in enumerate([("所属院校：沧州交通学院",16),("团队成员：杨江涛  霍佳森  薛云飞",16),("指导教师：史伟伟",16),("答辩日期：2025年X月X日",14)]):
    tx(s,Cm(19),Cm(10.0+i*0.8),Cm(13),Cm(0.7),txt,fs=fz,fc=RGBColor(0xDD,0xDD,0xDD),al=PP_ALIGN.RIGHT)
footer(s,1)

# ╔══════════════════════════════════════╗
# SLIDE 2  目录 (也用统一标题栏)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"目","目  录","CONTENTS")
toc=[("01","项目背景与研究意义"),("02","国内外研究现状与创新点"),("03","系统总体方案与器件选型"),("04","核心硬件电路设计(上)·最小系统"),("05","硬件电路设计(下)+电源协议"),("06","系统软件逻辑与关键算法"),("07","系统调试与功能测试"),("08","项目创新点与技术指标"),("09","成果展示与竞品对比"),("10","不足与未来展望"),("11","经费使用与团队分工"),("12","Q&A预案")]
icons="🔍📊⚙🔌🔋💻🔧💡🏆🔮💰❓"
for i,(num,title) in enumerate(toc):
    col,row=i%2,i//2; l,t=Cm(1.5+col*16),Cm(2.8+row*2.4)
    ov(s,l,t,Cm(1.2),Cm(1.2),BLUE)
    tx(s,l+Cm(0.1),t+Cm(0.1),Cm(1.0),Cm(1.0),num,fs=16,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    ic=icons[i] if i<len(icons) else ""
    tx(s,l+Cm(1.6),t+Cm(0.05),Cm(13),Cm(0.8),f"{ic} {title}",fs=15,fc=NAVY,b=True)
footer(s,2)

# ╔══════════════════════════════════════╗
# SLIDE 3  项目背景与意义
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"01","项目背景与研究意义","智能家居市场机遇 · 传统晾衣架痛点 · 本项目核心定位")
# 数据卡片
for i,(n,lbl) in enumerate([("8000亿+","2024智能家居市场规模"),("3000万+","电动晾衣架年销量(台)"),("15%","年复合增长率")]):
    data_box(s,Cm(1.5+i*10.5),Cm(3.0),Cm(10),Cm(3.0),n,lbl,BLUE)
# 痛点
tx(s,Cm(1.5),Cm(6.5),Cm(31),Cm(0.8),"▎传统晾衣架四大痛点",fs=20,fc=NAVY,b=True,fn='SimHei')
for i,(t,d) in enumerate([("🔒 手动操作","老人儿童不便"),("🌧 天气盲区","突遇降雨被淋"),("📊 无环境感知","不能自动调整"),("🔧 功能单一","无法风干除湿")]):
    l=Cm(1.5+i*8); rr(s,l,Cm(7.5),Cm(7.5),Cm(2.8),GRAY); rr(s,l,Cm(7.5),Cm(7.5),Cm(0.08),RED)
    tx(s,l+Cm(0.5),Cm(7.8),Cm(6.5),Cm(0.6),t,fs=18,fc=RED,b=True,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.5),Cm(8.6),Cm(6.5),Cm(0.6),d,fs=15,fc=BLACK,al=PP_ALIGN.CENTER)
rr(s,Cm(1.5),Cm(10.8),Cm(30.8),Cm(3.5),NAVY)
tx(s,Cm(2.5),Cm(11.5),Cm(28.8),Cm(2.5),
   "▎本项目：200元硬件成本，打造「环境感知→智能决策→自动执行」全自动晾衣架\n"
   "   光照+雨滴+温湿度三合一传感 · 蓝牙直连手机 · 无人值守 · 论文五章完整论述",
   fs=16,fc=WHITE)
footer(s,3)

# ╔══════════════════════════════════════╗
# SLIDE 4  国内外研究现状
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"02","国内外研究现状与创新点","文献时间轴 · 五维差异化对比")
tx(s,Cm(1.5),Cm(3.0),Cm(16),Cm(0.7),"▎研究进展时间轴",fs=18,fc=NAVY,b=True,fn='SimHei')
# 时间轴——箭头串联
yrs=[("2019","基础伸缩"),("2020","TRIZ改良"),("2021","STM32+传感"),("2022","IoT WiFi"),("2023","51方案趋同"),("2024","翻转式")]
for i,(yr,d) in enumerate(yrs):
    l=Cm(1.5+i*5.4); clr=BLUE if i<3 else LGRAY
    rr(s,l,Cm(4.0),Cm(4.8),Cm(1.2),clr)
    tx(s,l,Cm(4.05),Cm(4.8),Cm(0.5),yr,fs=14,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    tx(s,l,Cm(4.7),Cm(4.8),Cm(1.2),d,fs=10,fc=BLACK,al=PP_ALIGN.CENTER)
    # 箭头
    if i<5: tx(s,l+Cm(4.8),Cm(4.45),Cm(0.8),Cm(0.6),"→",fs=16,fc=GOLD,b=True,al=PP_ALIGN.CENTER)
# 对比表
tx(s,Cm(1.5),Cm(6.5),Cm(31),Cm(0.7),"▎本项目 vs 现有方案",fs=18,fc=NAVY,b=True,fn='SimHei')
for j,h in enumerate(["维度","现有方案","本方案","🏆 优势"]):
    lp=Cm(1.5+j*8); rr(s,lp,Cm(7.4),Cm(7.8),Cm(0.7),NAVY)
    tx(s,lp+Cm(0.2),Cm(7.46),Cm(7.4),Cm(0.5),h,fs=12,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
for i,row in enumerate([("传感器","单一/无","三合一","独家"),("通信","无远程/WiFi","蓝牙直连","更快"),("安全","被动收衣","报警+风干","独家"),("成本","800-2000元","≤200元","低80%+"),("架构","封闭式","模块化","灵活")]):
    y=Cm(8.2+i*1.15)
    for j,cell in enumerate(row):
        lp=Cm(1.5+j*8); rr(s,lp,y,Cm(7.8),Cm(1.0),GRAY if i%2==0 else WHITE)
        tx(s,lp+Cm(0.2),y+Cm(0.12),Cm(7.4),Cm(0.7),cell,fs=11,fc=GREEN if j==3 else (BLUE if j==0 else BLACK),b=(j==3),al=PP_ALIGN.CENTER if j>0 else PP_ALIGN.LEFT)
footer(s,4)

# ╔══════════════════════════════════════╗
# SLIDE 5  方案与选型
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"03","系统总体方案与器件选型","功能需求 · 五层架构 · 6大器件实物展示")
card(s,Cm(1.2),Cm(3.0),Cm(14.5),Cm(5.0),"核心功能设计",
     ["① 光照检测·晴天伸出  ② 雨滴检测·雨天收回",
      "③ 温湿度监测·报警风干  ④ 蓝牙远程·手机操控",
      "⑤ OLED实时显示  ⑥ 手动/自动双模式"],tfs=18,bfs=15)
rr(s,Cm(16.5),Cm(3.0),Cm(16),Cm(5.0),GRAY)
tx(s,Cm(17),Cm(3.2),Cm(15),Cm(0.7),"五层系统架构",fs=18,fc=NAVY,b=True,fn='SimHei',al=PP_ALIGN.CENTER)
for i,lr in enumerate(["📡 感知层: DHT11+GL5516+LM393","  ⬇","🧠 控制层: STM32F103C8T6","  ⬇","⚡ 执行层: 电机/LED/风扇/蜂鸣","  ⬇","📱 交互层: OLED+按键+HC-05","  ⬇","🔌 供电层: AC220V→DC5V/3.3V"]):
    tx(s,Cm(18.5),Cm(4.1+i*0.8),Cm(13),Cm(0.6),lr,fs=14 if '⬇' not in lr else 12,fc=BLACK if '⬇' not in lr else LGRAY,al=PP_ALIGN.CENTER)
tx(s,Cm(1.2),Cm(8.5),Cm(31),Cm(0.7),"▎核心器件实物 (论文§2.3)",fs=18,fc=NAVY,b=True,fn='SimHei')
for i,(fn,lb) in enumerate([("word_img01.png","STM32主控"),("word_img02.jpg","OLED"),("word_img03.jpg","DHT11"),("word_img04.jpg","GL5516"),("word_img05.jpg","LM393"),("word_img08.jpg","HC-05")]):
    l=Cm(1.2+i*5.4); p=os.path.join(WIMG,fn)
    if os.path.exists(p): img_h(s,p,l,Cm(9.3),Cm(4.5))
    tx(s,l,Cm(14.0),Cm(5.0),Cm(0.8),lb,fs=12,fc=NAVY,b=True,al=PP_ALIGN.CENTER)
footer(s,5)

# ╔══════════════════════════════════════╗
# SLIDE 6  硬件电路(上)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"04","核心硬件电路设计(上)","STM32F103C8T6最小系统(§3.1) + 三级降压电源(§3.12)")
card(s,Cm(1.2),Cm(3.0),Cm(13),Cm(8.5),"STM32F103C8T6最小系统 (§3.1)",
     ["• 48引脚LQFP·Cortex-M3@72MHz",
      "• 晶振:8MHz外部+PLL→72MHz(§3.1.2)",
      "• 复位:10KΩ上拉+按键(§3.1.3)",
      "• SWD调试·SWCLK/SWDIO",
      "• 电源引脚:1/9/24/36/48(VDD)",
      "• GPIO全引出至排针"],tfs=18,bfs=15)
p1=os.path.join(WIMG,"word_img09.png"); p2=os.path.join(WIMG,"word_img12.emf")
if os.path.exists(p2): img_fit(s,p2,Cm(15.5),Cm(3.0),Cm(17))
elif os.path.exists(p1): img_fit(s,p1,Cm(15.5),Cm(3.0),Cm(17))
rr(s,Cm(1.2),Cm(12.0),Cm(31.4),Cm(3.0),GRAY)
tx(s,Cm(1.8),Cm(12.1),Cm(30),Cm(2.7),
   "▎三级降压电源 (§3.12)\n"
   "AC220V→变压器(9V)→整流桥→DC10.8V→LM7805→DC5V(外设)→TPRT9013→DC3.3V(MCU)\n"
   "⚡每级电解+陶瓷双电容滤波 | 模拟地/数字地0Ω单点连接 | 3.3V纹波实测<50mVpp",
   fs=14,fc=NAVY)
footer(s,6)

# ╔══════════════════════════════════════╗
# SLIDE 7  硬件电路(中)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"04","核心硬件电路设计(中)","传感器模块电路 (§3.2-3.5) · 图文并茂")
for i,(fn,title,desc) in enumerate([
    ("word_img13.emf","DHT11温湿度(§3.3)","DATA→PA7·单总线·上拉4.7KΩ\n40bit:湿度16+温度16+校验8"),
    ("word_img14.emf","GL5516光敏(§3.4)","AO→PA5·分压+ADC采集\n暗阻0.5M·亮阻5-10KΩ"),
    ("word_img15.emf","LM393雨滴(§3.5)","DO→PA4·比较器数字输出\n下降沿触发中断·即时响应"),
    ("word_img02.jpg","传感器实物参考","DHT11/GL5516/LM393\n模块实物接线展示")]):
    col,row=i%2,i//2; l,t=Cm(1.2+col*16.5),Cm(3.0+row*7.5)
    rr(s,l,t,Cm(15.8),Cm(7.0),GRAY); rr(s,l,t,Cm(0.15),Cm(7.0),BLUE)
    tx(s,l+Cm(0.6),t+Cm(0.15),Cm(10),Cm(0.6),title,fs=17,fc=BLUE,b=True,fn='SimHei')
    tx(s,l+Cm(0.6),t+Cm(1.0),Cm(9.5),Cm(1.5),desc,fs=13,fc=BLACK)
    p=os.path.join(WIMG,fn)
    if os.path.exists(p): img_h(s,p,l+Cm(10),t+Cm(0.6),Cm(5.2))
footer(s,7)

# ╔══════════════════════════════════════╗
# SLIDE 8  硬件电路(下)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"04","核心硬件电路设计(下)","执行模块+通信交互+总电路原理图 (§3.6-3.13)")
card(s,Cm(1.2),Cm(3.0),Cm(10),Cm(6.5),"执行模块",
     ["步进电机→PA0-3(电平切换)",
      "蜗杆电机→PB3/PA15(PWM)",
      "LED→PA11(NMOS驱动)",
      "风扇→PA12(NMOS驱动)",
      "蜂鸣器→PA6(高电平)"],tfs=16,bfs=14)
card(s,Cm(11.8),Cm(3.0),Cm(10),Cm(6.5),"通信交互",
     ["HC-05→PA9/PA10(UART1)",
      "  AT指令·9600bps·SPP透传",
      "OLED→PB8/PB9(I2C1)",
      "  地址0x3C·128x64分辨率",
      "按键→PB12-15·上拉+消抖"],tfs=16,bfs=14)
p_tot=os.path.join(WIMG,"word_img25.emf")
if os.path.exists(p_tot):
    img_fit(s,p_tot,Cm(22.5),Cm(3.0),Cm(10.5))
    tx(s,Cm(22.8),Cm(2.7),Cm(10),Cm(0.5),"系统总电路原理图(附录A)",fs=10,fc=LGRAY,al=PP_ALIGN.CENTER)
rr(s,Cm(1.2),Cm(9.5),Cm(31.4),Cm(1.8),GRAY)
tx(s,Cm(1.8),Cm(9.7),Cm(30),Cm(1.4),"引脚汇总：22个GPIO(ADC/PWM/I2C/UART/中断) | 5V/3.3V双轨 | 模块化·高低频双电容去耦",fs=14,fc=NAVY)
footer(s,8)

# ╔══════════════════════════════════════╗
# SLIDE 9  电源与协议
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"05","电源方案与通信协议","电源纹波分析 · I2C/UART/单总线关键参数")
card(s,Cm(1.2),Cm(3.0),Cm(15.5),Cm(5.0),"三级降压电源关键参数",
     ["AC220V→变压器9V→整流→DC10.8V(1000μF滤波)",
      "DC10.8V→LM7805→DC5V(PSRR 60dB·纹波×1/1000)",
      "DC5V→TPRT9013→DC3.3V(压差300mV·纹波<50mVpp)",
      "⚡ 每级双电容配置:电解(低频)+陶瓷(高频去耦)"],tfs=18,bfs=15)
card(s,Cm(17.5),Cm(3.0),Cm(15.5),Cm(5.0),"三种通信协议关键参数",
     ["I2C(OLED): SCL=PB8 SDA=PB9 · 100KHz · 7位地址0x3C",
      "UART(蓝牙): TXD=PA9 RXD=PA10 · 9600bps · 全双工",
      "One-Wire(DHT11): DATA=PA7 · 上拉4.7KΩ · 40bit帧",
      "⚠ DHT11失败主因:上拉缺失/中断打断/间隔<1s"],tfs=18,bfs=15)
rr(s,Cm(1.2),Cm(8.7),Cm(31.4),Cm(5.5),GRAY)
tx(s,Cm(1.8),Cm(8.8),Cm(30),Cm(5.2),
   "[DHT11时序关键参数] 主机拉低>18ms→释放→传感器响应→40bit(高位先出)| bit0:50μs+26μs | bit1:50μs+70μs\n"
   "[I2C写时序] START→地址(7bit)+R/W→ACK→命令→ACK→数据→ACK→STOP\n"
   "[UART帧] 1起始(低)+8数据(LSB)+1停止(高) | 9600bps每字节≈1.04ms | DMA+中断混合接收",
   fs=12,fc=BLACK)
footer(s,9)

# ╔══════════════════════════════════════╗
# SLIDE 10  软件逻辑
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"06","系统软件逻辑设计","主程序流程(§4.1) · 子程序模块(§4.2) · 自动控制决策")
card(s,Cm(1.2),Cm(3.0),Cm(15.5),Cm(5.5),"主程序流程(简化版)",
     ["① HAL/Clock/外设初始化 → ② OLED初始化+DHT11自检",
      "③ 进入while(1)主循环(10ms周期)",
      "   DHT11每2s·雨滴即时·光照ADC→DMA→均值滤波",
      "   按键扫描·OLED刷新·蓝牙指令comDeal()",
      "④ 模式裁决→电机PWM/LED/风扇/蜂鸣驱动"],tfs=17,bfs=14)
card(s,Cm(17.5),Cm(3.0),Cm(15.5),Cm(5.5),"子程序模块(§4.2·华为)" if False else "子程序模块(§4.2)",
     ["蓝牙(§4.2.1):UART1中断·环形缓冲·指令帧解析",
      "按键(§4.2.2):模式切换/参数±/返回·10ms消抖",
      "OLED(§4.2.2):I2C写入·实时刷新环境参数",
      "DHT11(§4.2.3):单总线协议·5次重试·超时保护",
      "ADC(§4.2.4):DMA搬运·100样本均值·消除工频干扰"],tfs=17,bfs=14)
tx(s,Cm(1.2),Cm(9.0),Cm(31),Cm(0.7),"▎自动控制决策规则表",fs=18,fc=NAVY,b=True,fn='SimHei')
for i,(cond,act,logic) in enumerate([("☀ 光照强+无雨","→ 晾衣架伸出","正常晾晒"),("🌧 检测到雨滴","→ 立即收回·中断触发","防雨保护"),("💧 湿度>阈值","→ 蜂鸣+10s倒计时","提示收衣"),("⏰ 超时无操作","→ 自动收衣+风扇","风干防霉")]):
    y=Cm(9.8+i*1.15); bg_c=NAVY if i==0 else (GRAY if i%2==0 else WHITE); tc_c=WHITE if i==0 else BLACK
    rr(s,Cm(1.2),y,Cm(31.4),Cm(1.0),bg_c)
    tx(s,Cm(1.6),y+Cm(0.1),Cm(9),Cm(0.7),cond,fs=14,fc=tc_c,b=(i==0))
    tx(s,Cm(11),y+Cm(0.1),Cm(9),Cm(0.7),act,fs=14,fc=tc_c)
    tx(s,Cm(20),y+Cm(0.1),Cm(11),Cm(0.7),logic,fs=13,fc=tc_c)
footer(s,10)

# ╔══════════════════════════════════════╗
# SLIDE 11  关键算法
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"06","关键算法与程序实现","ADC滤波 · DHT11协议 · 蓝牙透传 · 三态状态机")
algs=[("📊 ADC均值滤波(§4.2.4)","12位分辨率·连续转换·DMA循环→100样本均值→消除50Hz+随机噪声→归一化0-99光照等级",BLUE),
     ("🌡 DHT11协议(§4.2.3)","主机拉低>18ms→传感器响应83μs→40bit→关键:关中断+5次重试+1ms超时保护",GREEN),
     ("📡 蓝牙USART(§4.2.1)","UART1中断接收·环形缓冲→帧头0xAA→指令→参数→执行:升/降/光/风/模式/阈值",GOLD),
     ("🔄 状态机设计","SUNNY/RAIN/HUMID三态·连续3次确认防抖·优先级:雨滴中断>湿度>光照·<50ms响应",RED)]
for i,(t,desc,clr) in enumerate(algs):
    y=Cm(3.0+i*3.8); rr(s,Cm(1.2),y,Cm(31.4),Cm(3.4),GRAY); rr(s,Cm(1.2),y,Cm(0.15),Cm(3.4),clr)
    tx(s,Cm(1.8),y+Cm(0.15),Cm(30),Cm(0.6),t,fs=18,fc=clr,b=True,fn='SimHei')
    tx(s,Cm(1.8),y+Cm(1.0),Cm(30),Cm(2.0),desc,fs=13,fc=BLACK)
footer(s,11)

# ╔══════════════════════════════════════╗
# SLIDE 12  系统调试
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"07","系统调试与硬件实物","三阶段调试(§5.1) · 实物样机照片")
card(s,Cm(1.2),Cm(3.0),Cm(10),Cm(4.0),"三阶段调试(§5.1)",
     ["① 硬件(§5.1.1):断电查焊接·通电测电压",
      "② 软件(§5.1.2):Keil5·ST-Link烧录·断点调试",
      "③ 联调(§5.1.3):模块逐个验证·参数优化·72h老化"],tfs=17,bfs=14)
for i,(fn,lb) in enumerate([("word_img27.jpg","晾衣架实物样机(图5-2)"),("word_img28.jpg","系统运行实物展示")]):
    p=os.path.join(WIMG,fn)
    if os.path.exists(p):
        img_h(s,p,Cm(12)+Cm(11*i),Cm(3.0),Cm(5.5))
        tx(s,Cm(12)+Cm(11*i),Cm(8.7),Cm(10),Cm(0.5),lb,fs=10,fc=LGRAY)
p_db=os.path.join(WIMG,"word_img26.png")
rr(s,Cm(1.2),Cm(9.2),Cm(31.4),Cm(5.5),GRAY)
if os.path.exists(p_db):
    img_fit(s,p_db,Cm(2.0),Cm(9.5),Cm(14))
    tx(s,Cm(2.5),Cm(9.0),Cm(8),Cm(0.5),"程序调试流程图(图5-1)",fs=10,fc=LGRAY)
tx(s,Cm(17),Cm(9.8),Cm(14.5),Cm(4.5),
   "调试经验总结：\n"
   "• 硬件上电前万用表逐点检查\n"
   "• 软件分模块烧录·独立验证\n"
   "• 联调时OLED比对输出数据\n"
   "• 72h连续运行·记录异常日志\n"
   "• 最终误触发率<1%",
   fs=13,fc=NAVY)
footer(s,12)

# ╔══════════════════════════════════════╗
# SLIDE 13  功能测试
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"07","功能测试结果","7项功能实测(§5.2) · 每项配测试截图")
tests=[("✓ 初始化","上电自检通过","word_img30.png"),("✓ 模式切换","手动/自动流畅","word_img29.jpg"),
      ("✓ 晴天晾晒","衣架自动伸出","word_img31.png"),("✓ 雨天收衣","雨滴即时收回","word_img32.png"),
      ("✓ 湿度报警","蜂鸣+10s倒计时","word_img33.png"),("✓ 风干模式","风扇稳定运行","word_img34.png"),
      ("✓ 72h稳定性","误触发率<1%","word_img27.jpg")]
for i,(tst,desc,fn) in enumerate(tests):
    col,row=i%4,i//4; l,t=Cm(1.2+col*8),Cm(3.0+row*5.2)
    rr(s,l,t,Cm(7.5),Cm(4.8),GRAY); rr(s,l,t,Cm(7.5),Cm(0.06),GREEN)
    tx(s,l+Cm(0.3),t+Cm(0.1),Cm(7.0),Cm(0.5),tst,fs=15,fc=NAVY,b=True)
    tx(s,l+Cm(0.3),t+Cm(0.7),Cm(7.0),Cm(0.7),desc,fs=12,fc=BLACK)
    p=os.path.join(WIMG,fn)
    if os.path.exists(p): img_h(s,p,l+Cm(0.5),t+Cm(1.5),Cm(2.8))
    tx(s,l+Cm(0.3),t+Cm(4.4),Cm(7.0),Cm(0.4),desc,fs=9,fc=LGRAY)
footer(s,13)

# ╔══════════════════════════════════════╗
# SLIDE 14  故障记录
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"07","调试问题记录与解决","7个典型故障 · 原因分析 · 解决措施")
for i,(prob,cause,fix,cat) in enumerate([("DHT11数据全0","上拉电阻漏焊","补焊4.7KΩ","时序"),("ADC跳变大","电源纹波耦合","加0.1μF+均值滤波N=100","硬件"),("电机抖动","PWM频率过高","降至1KHz","参数"),("蓝牙断连","低功耗自动休眠","AT关闭休眠模式","配置"),("OLED花屏","I2C被中断打断","关中断→刷新→开中断","竞态"),("雨天误触发","比较阈值过敏感","R3:10K→100K","硬件"),("按键不灵敏","机械抖动","10ms软件消抖","软件")]):
    y=Cm(3.0+i*2.0); rr(s,Cm(1.2),y,Cm(31.4),Cm(1.8),GRAY if i%2==0 else WHITE)
    cat_clr=RED if i<3 else (GOLD if i<5 else GREEN)
    ov(s,Cm(1.5),y+Cm(0.3),Cm(1.2),Cm(1.2),cat_clr)
    tx(s,Cm(1.6),y+Cm(0.4),Cm(1.0),Cm(1.0),str(i+1),fs=16,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    tx(s,Cm(3.0),y+Cm(0.2),Cm(9),Cm(0.5),f"问题：{prob}",fs=14,fc=NAVY,b=True)
    tx(s,Cm(12),y+Cm(0.2),Cm(9),Cm(0.5),f"原因：{cause}",fs=12,fc=RED)
    tx(s,Cm(21),y+Cm(0.2),Cm(9),Cm(0.5),f"解决：{fix}",fs=12,fc=GREEN)
    tx(s,Cm(30),y+Cm(0.2),Cm(2),Cm(0.5),f"[{cat}]",fs=10,fc=cat_clr)
footer(s,14)

# ╔══════════════════════════════════════╗
# SLIDE 15  团队核心贡献
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"★","团队核心贡献与能力体现","我们做了什么 · 解决了什么 · 学到了什么")
# 三栏：设计贡献 | 技术攻关 | 能力成长
contribs=[("🔧 硬件设计贡献","• 独立完成STM32最小系统\n  原理图设计与PCB绘制\n• 6个传感器模块选型对比\n• 三级电源方案设计·纹波<50mVpp\n• 总电路集成与焊接调试",BLUE),
         ("💻 软件攻关贡献","• 主程序+5个子程序自主编写\n• DHT11协议攻克·20次迭代\n  成功率从60%→99.5%+\n• 三态状态机+防抖逻辑\n  误触发率从5%降至<1%\n• 蓝牙透传指令协议设计",GOLD),
         ("📈 综合能力成长","• 嵌入式全栈:硬件→驱动→应用\n• 故障排查方法论:定位→分析→修复\n• 团队协作:Git·16周里程碑管理\n• 科技写作:五章论文+专利申报\n• 从零基础到独立完成完整项目",GREEN)]
for i,(t,desc,clr) in enumerate(contribs):
    l=Cm(1.2+i*10.8)
    rr(s,l,Cm(3.0),Cm(10.3),Cm(12.0),GRAY); rr(s,l,Cm(3.0),Cm(10.3),Cm(0.15),clr)
    tx(s,l+Cm(0.5),Cm(3.2),Cm(9.3),Cm(0.8),t,fs=19,fc=clr,b=True,fn='SimHei',al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.5),Cm(4.3),Cm(9.3),Cm(10.0),desc,fs=13,fc=BLACK)
footer(s,15)

# ╔══════════════════════════════════════╗
# SLIDE 16  创新点 (强化版)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"08","项目创新点与技术指标","5大创新亮点 · 对比竞品 · 突出差异化")
for i,(t,desc,clr,ic,vs) in enumerate([
    ("多传感器融合\n智能决策","光照+雨滴+温湿度\n三合一环境感知\n实现无人值守",BLUE,"🔬","竞品：均无传感器"),
    ("蓝牙直连\n无网可用","无需WiFi/路由器\n手机直连·响应<50ms\n隐私数据不出家门",GOLD,"📡","竞品：需WiFi配网"),
    ("三级安全\n防护机制","雨滴中断即时收衣\n高湿10s倒计时\n超时自动风干防霉",GREEN,"🛡","竞品：仅被动通知"),
    ("极致\n性价比","硬件成本≤200元\n仅为市售均价1/5\n性能不减·价格亲民",RED,"💰","竞品：¥899-1299"),
    ("模块化\n架构设计","高内聚低耦合\n单模块独立升级\n维护成本仅1/3",NAVY,"🧩","竞品：封闭不可扩展")]):
    l=Cm(1.2+i*6.5)
    rr(s,l,Cm(3.0),Cm(6.1),Cm(9.2),GRAY); rr(s,l,Cm(3.0),Cm(6.1),Cm(0.15),clr)
    tx(s,l+Cm(0.3),Cm(3.2),Cm(5.5),Cm(1.0),f"{ic} {i+1}",fs=22,fc=clr,b=True,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(4.5),Cm(5.5),Cm(1.8),t,fs=15,fc=clr,b=True,fn='SimHei',al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(6.6),Cm(5.5),Cm(3.5),desc,fs=12,fc=BLACK,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(10.5),Cm(5.5),Cm(0.8),vs,fs=9,fc=RED,al=PP_ALIGN.CENTER)
rr(s,Cm(1.2),Cm(12.8),Cm(31.4),Cm(2.5),NAVY)
mtx(s,Cm(2.0),Cm(13.0),Cm(30),Cm(0.6),
    [("🏆 我们的核心优势：只有本项目同时具备这5项能力",True,15)],
    fs=15,fc=WHITE)
tx(s,Cm(2.0),Cm(13.7),Cm(30),Cm(1.2),
   "响应<50ms | 成本≤200元(竞品1/5) | 三合一传感(竞品全无) | 蓝牙无网可用 | 72h零误触发 | 专利1项",
   fs=13,fc=GOLD,al=PP_ALIGN.CENTER)
footer(s,16)

# ╔══════════════════════════════════════╗
# SLIDE 17  成果+对比
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"09","成果展示与竞品对比","项目交付成果 · 应用场景 · 技术参数正面PK")
# 成果清单 — 彩色标记卡片
rr(s,Cm(1.2),Cm(3.0),Cm(31.4),Cm(3.0),GRAY); rr(s,Cm(1.2),Cm(3.0),Cm(31.4),Cm(0.08),GREEN)
tx(s,Cm(1.8),Cm(3.1),Cm(30),Cm(0.6),"📦 项目交付成果",fs=18,fc=GREEN,b=True,fn='SimHei')
for i,(item,icon) in enumerate([("实物样机 1 台 · 全部功能测试通过","🔧"),("控制代码 ≈1500 行 (C语言 / Keil5 / HAL库)","💻"),("完整原理图 + PCB版图设计文件","📐"),("项目设计报告 1 份 (五章 · 参考文献20篇)","📄"),("实用新型专利 1 项 (已受理)","📜")]):
    col=i%3; row=i//3; l=Cm(1.8+col*10.2)
    tx(s,l,Cm(4.0+row*1.1),Cm(9.5),Cm(0.7),f"{icon}  {item}",fs=13,fc=BLACK)

# 数据高亮条
for i,(n,lbl) in enumerate([("≤200元","硬件成本"),("<50ms","控制响应"),("≈1500行","代码量"),("1项","已申请专利")]):
    l=Cm(1.5+i*8); rr(s,l,Cm(6.5),Cm(7.5),Cm(2.2),NAVY); rr(s,l,Cm(6.5),Cm(7.5),Cm(0.08),GOLD)
    tx(s,l,Cm(6.7),Cm(7.5),Cm(1.0),n,fs=22,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    tx(s,l,Cm(7.8),Cm(7.5),Cm(0.7),lbl,fs=11,fc=RGBColor(0xBB,0xCC,0xDD),al=PP_ALIGN.CENTER)

# 应用场景
tx(s,Cm(1.2),Cm(9.2),Cm(31),Cm(0.7),"🎯 应用场景",fs=18,fc=BLUE,b=True,fn='SimHei')
for i,(sc,desc) in enumerate([("🏠 普通家庭","免打孔安装"),("🏫 学生宿舍","百元级价位"),("🏢 出租屋公寓","蓝牙无需布网"),("🏨 酒店民宿","ODM批量合作")]):
    l=Cm(1.2+i*8); rr(s,l,Cm(10.0),Cm(7.5),Cm(1.7),GRAY); rr(s,l,Cm(10.0),Cm(7.5),Cm(0.06),BLUE)
    tx(s,l+Cm(0.3),Cm(10.2),Cm(7.0),Cm(0.6),sc,fs=14,fc=NAVY,b=True,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(10.8),Cm(7.0),Cm(0.5),desc,fs=11,fc=LGRAY,al=PP_ALIGN.CENTER)

# 技术参数对比表
tx(s,Cm(1.2),Cm(12.2),Cm(31),Cm(0.7),"▎技术参数对比  —  🟠 橙色=本项目  🟢 绿色=独家优势",fs=14,fc=NAVY,b=True,fn='SimHei')
for j,h in enumerate(["指标","好太太GW-1299","米家智能","█ 本项目","🏆 优势"]):
    lp=Cm(1.2+j*6.5); rr(s,lp,Cm(13.1),Cm(6.2),Cm(0.65),NAVY)
    tx(s,lp+Cm(0.1),Cm(13.16),Cm(6.0),Cm(0.45),h,fs=11,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
for i,row in enumerate([("环境传感器","无","无","3种(光+雨+湿)","🏆 独家"),("控制响应","~500ms","~300ms","<50ms","🏆 快10倍"),("雨天收衣","✗","仅通知","✓ 即时收回","🏆 独家"),("待机功耗","~3W","~2W","~0.5W","🏆 低6倍"),("硬件成本","~500元","~400元","≤200元","🏆 低60%")]):
    y=Cm(13.85+i*0.8)
    for j,cell in enumerate(row):
        lp=Cm(1.2+j*6.5); is_last=(j>=3)
        rr(s,lp,y,Cm(6.2),Cm(0.7),GRAY if i%2==0 else WHITE)
        tx(s,lp+Cm(0.15),y+Cm(0.05),Cm(5.9),Cm(0.55),cell,fs=10,
           fc=GREEN if j==4 else (GOLD if j==3 else (NAVY if j==0 else BLACK)),
           b=is_last,al=PP_ALIGN.CENTER if j>0 else PP_ALIGN.LEFT)
footer(s,17)

# ╔══════════════════════════════════════╗
# SLIDE 17  不足+展望
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"10","不足与未来展望","坦诚面对局限 · 务实规划迭代")
tx(s,Cm(1.5),Cm(3.0),Cm(15),Cm(0.7),"⚠ 现有不足",fs=22,fc=RED,b=True,fn='SimHei')
for i,(t,d) in enumerate([("能耗偏高","待机≈0.5W·目标<0.1W"),("环境适应性","极端高湿精度略降"),("控制局限","仅蓝牙<10m范围")]):
    y=Cm(3.8+i*1.6); rr(s,Cm(1.5),y,Cm(15.5),Cm(1.3),GRAY); rr(s,Cm(1.5),y,Cm(0.12),Cm(1.3),RED)
    tx(s,Cm(2.0),y+Cm(0.1),Cm(14.5),Cm(0.5),t,fs=15,fc=RED,b=True)
    tx(s,Cm(2.0),y+Cm(0.6),Cm(14.5),Cm(0.5),d,fs=12,fc=BLACK)
tx(s,Cm(17.5),Cm(3.0),Cm(15),Cm(0.7),"🚀 未来迭代路线",fs=22,fc=GREEN,b=True,fn='SimHei')
for i,(t,d) in enumerate([("☀ 太阳能供电","光伏板+锂电池·免布线"),("🌐 IoT云平台","ESP8266→OneNET·全球远程"),("🗣 AI语音交互","离线语音+红外人体感应"),("🔧 结构升级","铝合金骨架·承重30kg"),("📱 专属APP","React Native·参数个性化")]):
    y=Cm(3.8+i*1.6); rr(s,Cm(17.5),y,Cm(15.5),Cm(1.3),GRAY); rr(s,Cm(17.5),y,Cm(0.12),Cm(1.3),GREEN)
    tx(s,Cm(18.0),y+Cm(0.1),Cm(14.5),Cm(0.5),t,fs=15,fc=GREEN,b=True)
    tx(s,Cm(18.0),y+Cm(0.6),Cm(14.5),Cm(0.5),d,fs=12,fc=BLACK)
footer(s,18)

# ╔══════════════════════════════════════╗
# SLIDE 18  经费
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"11","经费使用明细","总额5000元 · 6大类别 · 占比可视化")
budget=[("元器件采购","¥1,200","24%",BLUE),("电路板制作","¥800","16%",GOLD),("机械加工","¥1,500","30%",NAVY),("测试耗材","¥500","10%",GREEN),("专利申请","¥700","14%",RED),("其他","¥300","6%",LGRAY)]
for i,(item,amt,pct,clr) in enumerate(budget):
    col,row=i%3,i//3; l,t=Cm(1.2+col*10.8),Cm(3.0+row*3.2)
    rr(s,l,t,Cm(10.2),Cm(2.8),GRAY); rr(s,l,t,Cm(10.2),Cm(0.1),clr)
    tx(s,l+Cm(0.4),t+Cm(0.2),Cm(9.5),Cm(0.5),item,fs=15,fc=NAVY,b=True)
    tx(s,l+Cm(0.4),t+Cm(0.9),Cm(5),Cm(0.7),amt,fs=24,fc=clr,b=True)
    tx(s,l+Cm(5.5),t+Cm(1.0),Cm(4),Cm(0.6),f"占比{pct}",fs=16,fc=clr,b=True)
# 简易柱状图
tx(s,Cm(1.5),Cm(9.5),Cm(31),Cm(0.7),"▎经费占比可视化",fs=18,fc=NAVY,b=True,fn='SimHei')
bar_data=[("元器件",24,BLUE),("电路板",16,GOLD),("机械加工",30,NAVY),("测试耗材",10,GREEN),("专利",14,RED),("其他",6,LGRAY)]
bar_max_w=Cm(24)
for i,(lbl,pct,clr) in enumerate(bar_data):
    y=Cm(10.5+i*1.15); barl=Cm(4)
    rr(s,Cm(4),y,Cm(float(pct)/30*24),Cm(0.85),clr)
    tx(s,Cm(0.5),y+Cm(0.05),Cm(3.2),Cm(0.7),lbl,fs=13,fc=NAVY,b=True,al=PP_ALIGN.RIGHT)
    tx(s,Cm(4)+Cm(float(pct)/30*24)+Cm(0.3),y+Cm(0.05),Cm(3),Cm(0.7),f"{pct}%",fs=13,fc=clr,b=True)
footer(s,19)

# ╔══════════════════════════════════════╗
# SLIDE 19  团队
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"11","团队分工与协作","4人各司其职 · 16周紧密配合")
for i,(role,name,duties,clr,ic) in enumerate([("项目负责人·软件","杨江涛","总体方案·软件编程\n系统调试·蓝牙通信\n文档·专利撰写",BLUE,"👨‍💻"),("硬件工程师","霍佳森","电路设计·PCB绘制\n元器件选型·焊接\n硬件调试·电源设计",GOLD,"🔌"),("机械工程师","薛云飞","结构设计·3D建模\n实物装配·力学校核\n功能测试·迭代优化",GREEN,"🔧"),("综合管理","薛云飞(兼)","文档撰写·PPT制作\n市场调研·经费报销\n竞品收集·答辩准备",RED,"📋")]):
    l=Cm(1.2+i*8.1); rr(s,l,Cm(3.0),Cm(7.7),Cm(8.5),GRAY); rr(s,l,Cm(3.0),Cm(7.7),Cm(0.12),clr)
    tx(s,l+Cm(0.3),Cm(3.2),Cm(7.0),Cm(0.8),f"{ic} {name}",fs=20,fc=clr,b=True,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(4.2),Cm(7.0),Cm(0.7),role,fs=13,fc=LGRAY,al=PP_ALIGN.CENTER)
    tx(s,l+Cm(0.3),Cm(5.2),Cm(7.0),Cm(5.5),duties,fs=12,fc=BLACK,al=PP_ALIGN.CENTER)
rr(s,Cm(1.2),Cm(12.0),Cm(31.4),Cm(1.8),GRAY)
tx(s,Cm(2.0),Cm(12.2),Cm(30),Cm(1.5),"协作：每周三/周日晚线上同步 · Git版本管理 · 飞书看板 · 第4/8/12/16周里程碑评审",fs=13,fc=NAVY)
footer(s,20)

# ╔══════════════════════════════════════╗
# SLIDE 20  Q&A(上) — 精简版3点式
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"12","Q&A预案(一)","评委高频问题 · 精简要点式回答")
qa1=[("Q1: 为什么选STM32而不是STC89C51？",
      ["① 性能:32位ARM M3@72MHz vs 8位8051@12MHz · 10倍差异",
       "② 外设:内置12位ADC+DMA+多路定时器 · STC无ADC",
       "③ 成本:仅差5元(8元 vs 3元)·换来10倍性能+丰富外设"],BLUE),
     ("Q2: 为什么用蓝牙而不用WiFi？",
      ["① 成本:HC-05≈8元 vs ESP8266≈12元+云平台年费",
       "② 场景:阳台<10m覆盖90%使用场景·无网也能用",
       "③ 隐私:数据本地传输不出家门·无云端泄露风险"],GOLD),
     ("Q3: 传感器精度如何？做过标定吗？",
      ["① DHT11标称±2°C/±5%RH·实测偏差<1.5°C/<4%RH",
       "② 光照:标准照度计校准分压曲线·R²>0.97",
       "③ 雨滴:分压电阻(R3)可调灵敏度·连续3次确认防抖"],GREEN),
     ("Q4: 雨天误触发概率多大？",
      ["① 硬件:LM393分压电阻(R3)设定合适检测阈值",
       "② 软件:连续3次采样(300ms)确认·防瞬时波动",
       "③ 结果:72h连续运行零误触发·误触发率<1%"],RED)]
for i,(q,bullets,clr) in enumerate(qa1):
    y=Cm(3.0+i*3.8); rr(s,Cm(1.2),y,Cm(31.4),Cm(3.4),GRAY); rr(s,Cm(1.2),y,Cm(0.15),Cm(3.4),clr)
    tx(s,Cm(1.8),y+Cm(0.15),Cm(30),Cm(0.6),q,fs=17,fc=clr,b=True,fn='SimHei')
    for j,bul in enumerate(bullets):
        tx(s,Cm(2.5),y+Cm(1.0+j*0.7),Cm(28),Cm(0.6),bul,fs=13,fc=BLACK)
footer(s,21)

# ╔══════════════════════════════════════╗
# SLIDE 21  Q&A(下)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"12","Q&A预案(二)","更多技术细节问题")
qa2=[("Q5: 实测功耗数据？",
      ["① 待机≈0.5W(100mA@5V)·风干≈8W·伸缩峰值≈15W",
       "② 日均耗电≈0.1kWh·电费≈0.05元/天·极低成本运行",
       "③ 后续太阳能方案可完全自给·无需市电"],BLUE),
     ("Q6: 为什么选TB6612而不是L298N？",
      ["① TB6612:MOSFET驱动·导通电阻0.5Ω·比L298N(双极型)发热小",
       "② 体积仅L298N的1/3·PWM支持高达100KHz",
       "③ 内置过温/过流/欠压保护·价格接近≈5元"],GOLD),
     ("Q7: 样机承重和安全性？",
      ["① M3铝合金框架·静态承重15kg(约30件湿衣)",
       "② 蜗杆减速增扭至3Nm·满足满载升降需求",
       "③ 三重保护:限位开关+堵转检测(>1.5A停机)+蜗杆自锁(断电不下坠)"],GREEN),
     ("Q8: 最大技术难点？怎么克服？",
      ["① DHT11微秒级时序是最大挑战·HAL库延时精度不足",
       "② 方案:关中断+定时器微秒延时+5次重试+超时保护",
       "③ 结果:约20次迭代·成功率从60%→99.5%+"],RED)]
for i,(q,bullets,clr) in enumerate(qa2):
    y=Cm(3.0+i*3.8); rr(s,Cm(1.2),y,Cm(31.4),Cm(3.4),GRAY); rr(s,Cm(1.2),y,Cm(0.15),Cm(3.4),clr)
    tx(s,Cm(1.8),y+Cm(0.15),Cm(30),Cm(0.6),q,fs=17,fc=clr,b=True,fn='SimHei')
    for j,bul in enumerate(bullets):
        tx(s,Cm(2.5),y+Cm(1.0+j*0.7),Cm(28),Cm(0.6),bul,fs=13,fc=BLACK)
footer(s,22)

# ╔══════════════════════════════════════╗
# SLIDE 22  总结
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"★","项目总结","五问复盘 · 核心价值提炼")
for i,(lbl,cnt,clr) in enumerate([("做了什么","设计并实现完整智能晾衣架控制系统:硬件+软件+蓝牙三大模块",BLUE),("怎么做的","STM32主控+6传感器/执行器·模块化架构·三阶段调试验证",GOLD),("做到哪了","实物样机1台·代码≈1500行·8项测试全过·72h稳定·专利1项",GREEN),("好在哪","多传感融合·蓝牙无网·三级安全·成本≤200元·模块化可扩展",RED),("去哪了","太阳能·WiFi物联网·AI语音·结构升级·专属APP",NAVY)]):
    y=Cm(3.0+i*3.0); rr(s,Cm(1.2),y,Cm(31.4),Cm(2.6),GRAY); rr(s,Cm(1.2),y,Cm(0.15),Cm(2.6),clr)
    ov(s,Cm(2.0),y+Cm(0.3),Cm(1.8),Cm(1.8),clr)
    tx(s,Cm(2.1),y+Cm(0.4),Cm(1.5),Cm(1.5),str(i+1),fs=22,fc=WHITE,b=True,al=PP_ALIGN.CENTER)
    tx(s,Cm(4.3),y+Cm(0.3),Cm(5),Cm(1.0),lbl,fs=20,fc=clr,b=True,fn='SimHei')
    tx(s,Cm(4.3),y+Cm(1.3),Cm(27),Cm(1.0),cnt,fs=14,fc=BLACK)
footer(s,23)

# ╔══════════════════════════════════════╗
# SLIDE 23  参考文献(精简)
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"Ref","主要参考文献","论文引用20篇·节选展示")
for i,ref in enumerate(["Touray H(2019)自动可伸缩晾衣架","Lin Y H等(2020)TRIZ理论智能晾衣架","Zhang S等(2021)基于STM32智能晾衣架","Xing X等(2021)物联网智能晾衣架","熊辉(2019)STC89C52RC智能晾衣架","张丽娟等(2020)STC89C52防雨晾衣架","魏中通等(2023)STC89C51晾衣架控制系统","韦子新等(2023)单片机智能晾衣架","吴昊等(2023)智能晾衣架系统","皇甫凯龙等(2024)改进晒衣架系统"]):
    col,row=i%2,i//2; l,t=Cm(1.5+col*16),Cm(3.0+row*1.3)
    tx(s,l,t,Cm(15),Cm(1.0),f"[{i+1}] {ref}",fs=11,fc=NAVY if i<5 else LGRAY)
footer(s,24)

# ╔══════════════════════════════════════╗
# SLIDE 24  总电路图附录
# ╚══════════════════════════════════════╝
s=ns(); bg(s,WHITE)
header(s,"App","附录：系统总电路原理图","完整电路设计一览")
p_total=os.path.join(WIMG,"word_img25.emf")
if os.path.exists(p_total):
    img_fit(s,p_total,Cm(1.5),Cm(3.0),Cm(31))
    tx(s,Cm(1.8),Cm(2.7),Cm(20),Cm(0.5),"系统总电路原理图 (论文附录A)",fs=12,fc=LGRAY)
footer(s,25)

# ╔══════════════════════════════════════╗
# SLIDE 25  致谢
# ╚══════════════════════════════════════╝
s=ns(); bg(s,NAVY); rr(s,Cm(0),Cm(0),SW,Cm(0.1),GOLD)
tx(s,Cm(0),Cm(2.5),Cm(34),Cm(2),"致  谢",fs=48,fc=WHITE,b=True,al=PP_ALIGN.CENTER,fn='SimHei')
rr(s,Cm(13),Cm(5.0),Cm(8),Cm(0.05),GOLD)
for i,(t,d) in enumerate([("恩师指引","感谢指导老师史伟伟的悉心指导"),("薪火相传","感谢沧州交通学院提供的科研环境"),("志同道合","感谢杨江涛·霍佳森·薛云飞的共同努力"),("拨冗莅临","感谢各位评委老师莅临指导")]):
    y=Cm(5.8+i*2.4)
    tx(s,Cm(4),y,Cm(26),Cm(0.6),t,fs=18,fc=GOLD,b=True,fn='SimHei',al=PP_ALIGN.CENTER)
    tx(s,Cm(4),y+Cm(0.8),Cm(26),Cm(1.0),d,fs=14,fc=RGBColor(0xCC,0xCC,0xCC),al=PP_ALIGN.CENTER)
footer(s,26)

# ╔══════════════════════════════════════╗
# SLIDE 26  Q&A
# ╚══════════════════════════════════════╝
s=ns(); bg(s,NAVY); rr(s,Cm(0),Cm(0),SW,Cm(0.1),GOLD)
tx(s,Cm(0),Cm(4),Cm(34),Cm(3),"Q & A",fs=72,fc=WHITE,b=True,al=PP_ALIGN.CENTER,fn='SimHei')
tx(s,Cm(0),Cm(7.5),Cm(34),Cm(1.5),"敬请各位评委老师批评指正",fs=22,fc=RGBColor(0xCC,0xDD,0xEE),al=PP_ALIGN.CENTER)
rr(s,Cm(13),Cm(9.5),Cm(8),Cm(0.05),GOLD)
tx(s,Cm(0),Cm(10.5),Cm(34),Cm(1.5),"THANK YOU",fs=20,fc=RGBColor(0x99,0xAA,0xBB),al=PP_ALIGN.CENTER)
footer(s,27)

# ── 保存 ──
out="d:/C/大创/智能晾衣架答辩PPT_v6最终版.pptx"
prs.save(out)
print(f"OK: {out}")
print(f"Slides: {len(prs.slides)}")
