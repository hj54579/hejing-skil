# -*- coding: utf-8 -*-
"""Fill the course-paper template with new content, preserving all formatting."""
import copy
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

SRC = 'unpacked/word/document.xml'

# ---------------- Paper content ----------------
TITLE_CN = '从隔离到共融：协作机器人的技术体系、应用现状与发展趋势'
ABSTRACT_CN = ('传统工业机器人需要在安全围栏内与人隔离作业，难以适应小批量、多品种的柔性生产需求。'
               '协作机器人的出现打破了这一界限，推动制造业迈向人机共融的新范式。'
               '本文通过查阅相关文献，系统梳理了协作机器人的发展脉络与国内外现状，'
               '剖析了支撑人机共融的核心技术体系，包括本质安全设计、感知与传感系统、力控制与编程方式；'
               '分析了协作机器人在3C电子、汽车制造、医疗服务等领域的典型应用；'
               '探讨了其与人工智能深度融合的发展趋势及面临的挑战，并结合专业学习谈了对人机共融时代的认识与思考。')
KEYWORDS_CN = '协作机器人；人机共融；本质安全；力控制；智能制造'

TITLE_EN = 'From Isolation to Collaboration: Technology System, Application Status and Development Trends of Collaborative Robots'
AUTHOR_EN = 'LI XX'
AFFIL_EN = ('(School of Advanced Manufacturing Engineering, Guangxi Science & Technology '
            'Normal University, Liuzhou, Guangxi 545000, China)')
ABSTRACT_EN = (' Traditional industrial robots must work behind safety fences, isolated from human operators, '
               'which makes it difficult to meet the demand of flexible production with small batches and high variety. '
               'The emergence of collaborative robots (cobots) is breaking this barrier and driving manufacturing '
               'toward a new paradigm of human-robot collaboration. Based on a review of related literature, '
               'this paper sorts out the development of cobots at home and abroad, analyzes the core technologies '
               'supporting human-robot collaboration, including intrinsic safety design, perception and sensor '
               'systems, force control and programming methods, and discusses typical applications in 3C electronics, '
               'automobile manufacturing and medical services. Finally, the development trend of cobots deeply '
               'integrated with artificial intelligence and the challenges ahead are discussed.')
KEYWORDS_EN = '  collaborative robot; human-robot collaboration; intrinsic safety; force control; intelligent manufacturing'

# Body: list of items: ('h', heading) | ('s', subheading) | ('p', paragraph)
BODY = [
    ('h', '一、引言'),
    ('p', '当前，全球制造业正经历着以智能制造为核心的深刻变革。在“工业4.0”和“中国制造2025”战略的推动下，'
          '工业机器人作为智能制造的关键装备，其装机量连续多年保持高速增长。然而，传统工业机器人大多需要在'
          '安全围栏内独立作业，与人严格隔离，这种“人机隔离”模式虽然保障了安全，却也限制了生产的柔性，'
          '难以适应如今小批量、多品种、定制化的市场需求。'),
    ('p', '在这样的背景下，协作机器人（Collaborative Robot，简称Cobot）应运而生。它不需要安全围栏，'
          '能够与人在同一空间内并肩工作，把机器人的精准高效与人的灵活智能结合起来，代表了机器人技术演进的'
          '重要方向。作为机器人工程专业的大一新生，笔者通过专业导论课的学习和文献查阅，以协作机器人为研究'
          '对象，系统梳理其发展脉络、核心技术体系、典型应用及发展趋势，以期建立对专业知识体系的整体认识，'
          '并思考人机共融时代对机器人工程人才提出的新要求。'),
    ('h', '二、协作机器人的发展脉络与现状'),
    ('p', '协作机器人的概念最早可追溯到1996年，美国西北大学的Colgate等人提出了“协作机器人”这一概念并'
          '申请了相关专利，其初衷是设计一种能够与人直接物理交互、共同完成任务的机器人。2008年，丹麦优傲'
          '机器人公司（Universal Robots）推出首台商业化协作机器人UR5，凭借免围栏、易编程、可快速部署的'
          '特点迅速打开市场，被视为协作机器人产业化的起点。此后，ABB于2015年推出双臂协作机器人YuMi，'
          '发那科、库卡、安川等工业机器人“四大家族”也相继推出各自的协作机器人产品。'),
    ('p', '我国协作机器人产业虽然起步稍晚，但发展迅猛。遨博、节卡、大族、越疆等一批本土企业快速成长，'
          '在核心零部件国产化和细分场景应用上不断取得突破。据相关行业报告，中国已连续多年成为全球最大的'
          '工业机器人市场，而协作机器人凭借其安全、柔性、易部署的优势，在工业机器人整体市场中的占比持续'
          '提升，成为增长最快的细分领域之一。特别是在3C电子、半导体、新能源等新兴行业，协作机器人正在'
          '加速渗透。'),
    ('p', '与传统工业机器人相比，协作机器人在设计目标上有着本质区别。传统工业机器人追求高速度、高精度、'
          '高负载，强调在隔离环境中替代人完成重复性作业；协作机器人则以安全协作为首要目标，强调轻量化、'
          '易部署和灵活换产。两者并非相互替代的关系，而是互补共存：在大批量、节拍要求极高的生产线上，'
          '传统工业机器人仍是主力；而在小批量、多品种、人机配合工序复杂的场合，协作机器人则展现出独特'
          '优势。'),
    ('h', '三、协作机器人的核心技术体系'),
    ('p', '协作机器人之所以能够实现人机共融，背后是一整套区别于传统工业机器人的技术体系。通过文献梳理，'
          '笔者认为其核心技术主要体现在以下三个方面。'),
    ('s', '1. 本质安全设计'),
    ('p', '安全是人机共融的前提。协作机器人在机械设计上普遍采用轻量化结构和圆润无棱角的外形，避免夹伤和'
          '磕碰；在驱动上限制输出功率，使机器人即使与人发生碰撞也不会造成严重伤害。更重要的是，国际标准化'
          '组织发布的ISO/TS 15066技术规范明确了四种人机协作模式：安全级监控停止、手动引导、速度与分离'
          '监控、功率与力限制，并对人体各部位可承受的碰撞力和压强给出了量化阈值，为协作机器人的安全设计'
          '提供了依据。'),
    ('s', '2. 感知与传感系统'),
    ('p', '要与人安全协作，机器人必须先“感知”人的存在和意图。协作机器人普遍在关节内集成力矩传感器，'
          '或在末端安装六维力/力矩传感器，一旦检测到异常接触力便立即减速或停止；机器视觉系统（包括2D相机'
          '和3D深度相机）用于识别工件、定位操作对象并监控人的位置；部分产品还采用安全皮肤、激光扫描仪等'
          '构建多层次的安全防护。多传感器信息融合，使协作机器人具备了感知非结构化环境的能力，这是它区别于'
          '传统“示教再现”机器人的关键。'),
    ('s', '3. 力控制与编程方式'),
    ('p', '在控制层面，协作机器人广泛采用阻抗控制、导纳控制等柔顺控制算法，使机器人在与人或环境接触时'
          '表现出类似“弹簧”的柔顺特性，而不是刚性对抗。在编程方式上，协作机器人普遍支持拖动示教，'
          '即操作者直接牵引机械臂末端沿期望轨迹运动，机器人记录轨迹并复现，配合图形化编程界面，使没有'
          '编程经验的一线工人也能在几十分钟内完成部署。近年来，基于深度学习的技能学习、视觉伺服等方法'
          '进一步降低了编程门槛。'),
    ('h', '四、协作机器人的典型应用场景分析'),
    ('p', '协作机器人“安全、易用、灵活”的特性，使其在多个领域找到了合适的落地点。在3C电子行业，'
          '产品更新换代快、装配工序精细，协作机器人可承担螺丝锁付、点胶、检测、上下料等任务，与工人混线'
          '作业，快速换型以适应多品种生产。在汽车制造领域，协作机器人用于零部件拧紧、涂胶、装配和质检，'
          '填补了全人工与全自动化之间的空白地带。在机床加工行业，协作机器人配合移动底盘组成复合机器人，'
          '可实现多台机床之间的自动上下料，显著提高设备利用率。此外，协作机器人还在打磨抛光、焊接等恶劣'
          '工序中替代人工，保护工人身体健康。在新能源行业，锂电池、光伏组件的生产对洁净度和一致性'
          '要求高，协作机器人被广泛应用于电芯搬运、模组装配、检测等环节，有效降低了人工接触带来的污染'
          '与误差。'),
    ('p', '值得关注的是，协作机器人的应用正在突破工业边界。在医疗领域，协作机器人被用于手术辅助、康复'
          '训练和药品分拣；在新零售领域，咖啡机器人、冰淇淋机器人等成为消费新热点；在科研教育领域，'
          '协作机器人也成为高校机器人教学与实验的重要平台。这些新兴应用虽然规模尚小，但展现了人机共融'
          '技术的广阔前景。'),
    ('h', '五、协作机器人的发展趋势与面临的挑战'),
    ('p', '展望未来，笔者认为协作机器人将沿着三个方向持续演进。一是与人工智能深度融合。随着机器视觉、'
          '深度学习乃至大模型技术的发展，协作机器人正从“按程序做事”走向“理解任务做事”，具备更强的自主'
          '感知、决策与学习能力，具身智能的兴起更使人们对通用型协作机器人充满期待。二是移动协作一体化。'
          '协作机械臂与自主移动机器人（AMR）结合形成的复合机器人，把“手”与“腿”结合起来，可在更大范围内'
          '自主作业，是智能工厂物流与操作一体化的重要形态。三是核心零部件国产化。谐波减速器、关节力矩'
          '传感器等关键部件的国产替代正在加速，有望进一步降低成本，推动协作机器人在广大中小企业普及。'),
    ('p', '与此同时，也必须清醒地看到协作机器人面临的挑战。其一，安全与性能之间存在固有矛盾：为了保证'
          '人机协作安全，协作机器人普遍牺牲了负载、速度和精度，如何在安全前提下提升性能是长期课题。其二，'
          '安全标准与认证体系仍需完善，不同场景下的风险评估方法有待细化。其三，高端传感器等核心部件在精度'
          '和可靠性上与国际先进水平仍有差距。这些问题的突破，有赖于机械、控制、计算机、材料等多学科的协同'
          '创新，也正是我们机器人工程专业学生未来大有可为之处。'),
    ('p', '通过对协作机器人技术体系的梳理，我也对后续的专业学习有了更清晰的规划。协作机器人是机械'
          '设计、传感检测、控制理论与计算机技术深度融合的产物，这要求我在低年级阶段夯实高等数学、'
          '大学物理、机械制图与程序设计等基础课程，在高年级阶段重点学习机器人学、自动控制原理、机器'
          '视觉与人工智能等核心课程，并积极参加机器人竞赛和科创项目，在实践中加深对理论知识的理解，'
          '努力使自己的知识结构与产业发展需求相匹配。'),
    ('h', '六、结语'),
    ('p', '从“人机隔离”到“人机共融”，协作机器人的发展折射出机器人技术从单纯追求效率走向追求与人和谐'
          '共处的重要转变。通过本次课程论文的文献调研，笔者系统认识了协作机器人的发展脉络、本质安全设计、'
          '感知与传感系统、力控制与编程方式及其应用与趋势，深刻体会到机器人工程是一个高度交叉融合的专业，'
          '既需要扎实的机械与控制功底，也离不开计算机视觉、人工智能等前沿知识。人机共融的时代刚刚开启，'
          '作为机器人工程专业的学生，我将保持对技术的好奇与敬畏，坚持理论与实践并重，夯实基础、紧跟前沿，'
          '努力成长为适应这一时代需求的高素质工程人才，为我国智能制造的发展贡献自己的力量。'),
]

REFS = [
    '[1] 王田苗, 陶永. 我国工业机器人技术现状与产业化发展战略[J]. 机械工程学报, 2014, 50(9): 1-13.',
    '[2] 谭民, 王硕. 机器人技术研究进展[J]. 自动化学报, 2013, 39(7): 963-972.',
    '[3] 蔡自兴, 谢斌. 机器人学[M]. 3版. 北京: 清华大学出版社, 2015.',
    '[4] 约翰·J·克雷格. 机器人学导论[M]. 4版. 贠超, 王伟, 译. 北京: 机械工业出版社, 2018.',
    '[5] Siciliano B, Khatib O. Springer handbook of robotics[M]. 2nd ed. Cham: Springer, 2016.',
    '[6] Villani V, Pini F, Leali F, et al. Survey on human-robot collaboration in industrial settings: Safety, intuitive interfaces and applications[J]. Mechatronics, 2018, 55: 248-266.',
    '[7] International Organization for Standardization. ISO/TS 15066:2016 Robots and robotic devices—Collaborative robots[S]. Geneva: ISO, 2016.',
]

# ---------------- helpers ----------------
def is_red(run):
    c = run.find('w:rPr/w:color', NS)
    return c is not None and c.get(f'{{{W}}}val') == 'FF0000'

def drop_red_runs(p):
    for r in p.findall('w:r', NS):
        if is_red(r):
            p.remove(r)

def set_run_text(run, text):
    """Replace run content with a single w:t, keeping rPr."""
    for child in list(run):
        if child.tag != f'{{{W}}}rPr':
            run.remove(child)
    t = etree.SubElement(run, f'{{{W}}}t')
    t.text = text
    t.set(XML_SPACE, 'preserve')

def rewrite_para(p, keep_n, text):
    """Keep first keep_n runs, set text on run[keep_n], drop the rest."""
    runs = p.findall('w:r', NS)
    keep = runs[:keep_n]
    target = runs[keep_n]
    for r in runs[keep_n + 1:]:
        p.remove(r)
    set_run_text(target, text)
    return target

def clone_with_text(donor, text):
    """Deep-copy donor paragraph, keep pPr, replace runs with one run styled like donor's first non-red run."""
    newp = copy.deepcopy(donor)
    runs = newp.findall('w:r', NS)
    style_run = None
    for r in runs:
        if not is_red(r):
            style_run = r
            break
    rpr = None
    if style_run is not None:
        rpr = style_run.find('w:rPr', NS)
    for r in runs:
        newp.remove(r)
    r = etree.SubElement(newp, f'{{{W}}}r')
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, f'{{{W}}}t')
    t.text = text
    t.set(XML_SPACE, 'preserve')
    return newp

# ---------------- transform ----------------
tree = etree.parse(SRC)
body = tree.getroot().find('w:body', NS)
paras = [p for p in body if p.tag == f'{{{W}}}p']

# 1. delete instruction page (paras 0..9 incl. first sectPr)
for p in paras[0:10]:
    body.remove(p)

# 2. front matter
# title
p = paras[10]; drop_red_runs(p)
runs = p.findall('w:r', NS)
for r in runs[1:]:
    p.remove(r)
set_run_text(runs[0], TITLE_CN)

# author (keep placeholder, drop red)
drop_red_runs(paras[11])
# affiliation: keep as-is

# abstract CN
p = paras[13]; drop_red_runs(p)
rewrite_para(p, 3, ABSTRACT_CN)   # keep 摘要 + two spaces runs

# keywords CN
p = paras[14]; drop_red_runs(p)
rewrite_para(p, 2, KEYWORDS_CN)

# title EN
p = paras[15]; drop_red_runs(p)
runs = p.findall('w:r', NS)
for r in runs[1:]:
    p.remove(r)
set_run_text(runs[0], TITLE_EN)

# author EN
p = paras[16]; drop_red_runs(p)
runs = p.findall('w:r', NS)
for r in runs[1:]:
    p.remove(r)
set_run_text(runs[0], AUTHOR_EN)

# affiliation EN
p = paras[17]
runs = p.findall('w:r', NS)
for r in runs[1:]:
    p.remove(r)
set_run_text(runs[0], AFFIL_EN)

# abstract EN
p = paras[19]; drop_red_runs(p)
rewrite_para(p, 2, ABSTRACT_EN)

# keywords EN
p = paras[20]; drop_red_runs(p)
rewrite_para(p, 1, KEYWORDS_EN)

# 3. delete red note para (22) and old body (24..79)
donor_h = paras[24]   # 黑体小四 heading
donor_s = paras[29]   # bold subheading
donor_b = paras[25]   # body text
body.remove(paras[22])
for p in paras[24:80]:
    body.remove(p)

# insert new body before 参考文献 heading (paras[80])
anchor = paras[80]
for kind, text in BODY:
    donor = {'h': donor_h, 's': donor_s, 'p': donor_b}[kind]
    anchor.addprevious(clone_with_text(donor, text))

# 4. references heading: drop red runs
drop_red_runs(anchor)

# replace refs 81..84 with new list
for p in paras[81:85]:
    body.remove(p)
next_anchor = paras[85]
for ref in REFS:
    next_anchor.addprevious(clone_with_text(paras[81], ref))

# 5. global sweep: remove any remaining red runs
for p in body.iter(f'{{{W}}}p'):
    drop_red_runs(p)

tree.write(SRC, xml_declaration=True, encoding='UTF-8', standalone=True)

# ---------------- stats ----------------
cn_chars = sum(len(t) for k, t in BODY) + len(ABSTRACT_CN) + len(TITLE_CN) + len(KEYWORDS_CN)
print('abstract chars:', len(ABSTRACT_CN))
print('total CN chars (title+abstract+keywords+body):', cn_chars)
print('body-only chars:', sum(len(t) for k, t in BODY))
print('OK')
