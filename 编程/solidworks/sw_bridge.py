"""
SolidWorks COM 桥梁 —— 让 Claude Code 能操作 SolidWorks 画图
"""
import win32com.client
import pythoncom
import os

# 图纸输出目录
DRAWINGS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "drawings")
os.makedirs(DRAWINGS_DIR, exist_ok=True)

TEMPLATES = {
    "part": r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot",
    "assembly": r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_assembly.asmdot",
    "drawing_a4": r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_a4.drwdot",
}

# ─── 单位换算 ──────────────────────────────────────
# SolidWorks API 默认用米(m)，下面提供常用单位换算
MM = 0.001
CM = 0.01
M = 1.0


def get_sw():
    """获取或启动 SolidWorks"""
    try:
        sw = win32com.client.GetObject(None, "SldWorks.Application")
    except:
        sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = True
    return sw


def new_part(sw=None):
    """创建新零件"""
    if sw is None:
        sw = get_sw()
    sw.NewDocument(TEMPLATES["part"], 0, 0, 0)
    return sw.ActiveDoc


def new_assembly(sw=None):
    """创建新装配体"""
    if sw is None:
        sw = get_sw()
    sw.NewDocument(TEMPLATES["assembly"], 0, 0, 0)
    return sw.ActiveDoc


def new_drawing(sw=None, size="a4"):
    """创建新工程图"""
    if sw is None:
        sw = get_sw()
    key = f"drawing_{size}"
    tpl = TEMPLATES.get(key, TEMPLATES["drawing_a4"])
    sw.NewDocument(tpl, 0, 0, 0)
    return sw.ActiveDoc


# ─── 草图操作 ──────────────────────────────────────

# 中文版SW基准面名称
PLANE_NAMES = {
    "front": "前视基准面",
    "top": "上视基准面",
    "right": "右视基准面",
}


def start_sketch(doc, plane="front"):
    """开始草图。plane: front/top/right"""
    name = PLANE_NAMES.get(plane, "前视基准面")
    doc.SelectByID(name, "PLANE", 0, 0, 0)
    doc.SketchManager.InsertSketch(True)
    return doc.SketchManager


def exit_sketch(doc):
    doc.SketchManager.InsertSketch(True)


def sketch_line(sm, x1, y1, z1, x2, y2, z2):
    """画直线"""
    sm.CreateLine(x1, y1, z1, x2, y2, z2)


def sketch_circle(sm, cx, cy, cz, radius):
    """画圆"""
    sm.CreateCircle(cx, cy, cz, cx + radius, cy, cz)


def sketch_arc(sm, cx, cy, cz, sx, sy, sz, ex, ey, ez, direction=1):
    """画圆弧 (圆心, 起点, 终点, 方向)"""
    sm.CreateArc(cx, cy, cz, sx, sy, sz, ex, ey, ez, direction)


def sketch_rectangle(sm, x1, y1, z1, x2, y2, z2):
    """画矩形 (对角两点)"""
    sketch_line(sm, x1, y1, z1, x2, y1, z1)
    sketch_line(sm, x2, y1, z1, x2, y2, z1)
    sketch_line(sm, x2, y2, z1, x1, y2, z1)
    sketch_line(sm, x1, y2, z1, x1, y1, z1)


def sketch_polygon(sm, n_sides, cx, cy, cz, radius, start_angle=0):
    """画正多边形"""
    import math
    points = []
    for i in range(n_sides):
        a = start_angle + 2 * math.pi * i / n_sides
        points.append((cx + radius * math.cos(a), cy + radius * math.sin(a), cz))
    for i in range(n_sides):
        j = (i + 1) % n_sides
        sketch_line(sm, points[i][0], points[i][1], points[i][2],
                     points[j][0], points[j][1], points[j][2])


def sketch_centerline(sm, x1, y1, z1, x2, y2, z2):
    """画中心线"""
    sm.CreateCenterLine(x1, y1, z1, x2, y2, z2)


# ─── 特征操作 ──────────────────────────────────────

def extrude(doc, depth, reverse=False, draft=0):
    """拉伸凸台（从草图）"""
    fm = doc.FeatureManager
    return fm.FeatureExtrusion2(True, False, reverse, 0, 0, depth, 0, False, False, False,
                                False, draft, draft, False, False, False, False, True, True, True,
                                0, 0, False)


def extrude_cut(doc, depth, reverse=False):
    """拉伸切除"""
    fm = doc.FeatureManager
    return fm.FeatureCut3(True, False, reverse, 0, 0, depth, 0, False, False, False,
                          False, 0, 0, False, False, False, False, True, True, True, True,
                          0, 0, False)


def revolve(doc, angle=360):
    """旋转凸台"""
    fm = doc.FeatureManager
    a = angle / 180 * 3.14159
    return fm.FeatureRevolve(a, False, False, True, False, False)


def fillet(doc, edges, radius):
    """倒圆角。edges: [(x,y,z), ...] 选中边"""
    for ex, ey, ez in edges:
        doc.SelectByID("", "EDGE", ex, ey, ez)
    fm = doc.FeatureManager
    return fm.FeatureFillet(1, radius, 1, 0, 0, 0, 0)


def chamfer(doc, edges, distance, angle=45):
    """倒角"""
    for ex, ey, ez in edges:
        doc.SelectByID("", "EDGE", ex, ey, ez)
    fm = doc.FeatureManager
    return fm.FeatureChamfer(4, distance, angle / 180 * 3.14159, 0, 0, 0, 0, 0)


def mirror_feature(doc, plane="右视基准面"):
    """镜像所选特征。plane: 前视基准面/上视基准面/右视基准面"""
    doc.SelectByID(plane, "PLANE", 0, 0, 0)
    fm = doc.FeatureManager
    return fm.InsertMirrorFeature(False, False, False, False)


def linear_pattern(doc, instances=2, spacing=10*MM):
    """线性阵列（需先选中方向和特征）"""
    fm = doc.FeatureManager
    return fm.FeatureLinearPattern2(instances, spacing, 1, False, False, 0, 0, False, False, False)


def circular_pattern(doc, instances=4, angle=360):
    """圆周阵列（需先选中轴和特征）"""
    fm = doc.FeatureManager
    return fm.FeatureCircularPattern2(instances, angle / 180 * 3.14159, False, "", False, False, False)


# ─── 参考几何体 ────────────────────────────────────

def create_plane(doc, offset_mm=10, from_plane="前视基准面"):
    """创建偏移参考面"""
    doc.SelectByID(from_plane, "PLANE", 0, 0, 0)
    fm = doc.FeatureManager
    return fm.InsertRefPlane(8, offset_mm * MM, 0, 0, 0, 0)


# ─── 文件操作 ──────────────────────────────────────

def save(doc, path):
    """保存文件"""
    return doc.SaveAs(path)


def export_step(doc, path):
    """导出 STEP 文件"""
    return doc.Extension.SaveAs(path, 0, 0, None, 0, 0, 10)


def export_dxf(doc, path):
    """导出 DXF"""
    return doc.Extension.SaveAs(path, 0, 0, None, 0, 0, 4)


def close(doc):
    """关闭文档"""
    doc.Close(False)


# ─── Gear Generator ──────────────────────────────

def make_gear(sw, doc, module=2, teeth=20, thickness=10, pressure_angle=20):
    """生成渐开线齿轮（简化版用梯形齿近似）"""
    import math
    pa_rad = pressure_angle / 180 * math.pi
    pd = module * teeth                           # 分度圆直径
    od = module * (teeth + 2)                      # 齿顶圆直径
    rd = module * (teeth - 2.5)                    # 齿根圆直径
    br = pd / 2 * math.cos(pa_rad)                 # 基圆半径
    half_thick = (module * math.pi / 2) / (pd / 2) / 2  # 半齿厚角度

    start_sketch(doc, "front")
    sm = doc.SketchManager

    for i in range(teeth):
        angle = 2 * math.pi * i / teeth
        # 齿形简化：梯形近似
        p1 = ((pd/2 - rd/2) * math.cos(angle - half_thick), (pd/2 - rd/2) * math.sin(angle - half_thick), 0)
        p2 = ((od/2) * math.cos(angle), (od/2) * math.sin(angle), 0)
        p3 = ((pd/2 - rd/2) * math.cos(angle + half_thick), (pd/2 - rd/2) * math.sin(angle + half_thick), 0)
        sketch_line(sm, p1[0], p1[1], 0, p2[0], p2[1], 0)
        sketch_line(sm, p2[0], p2[1], 0, p3[0], p3[1], 0)
        # 齿根连接
        next_a = 2 * math.pi * (i + 1) / teeth
        np1 = ((pd/2 - rd/2) * math.cos(next_a - half_thick), (pd/2 - rd/2) * math.sin(next_a - half_thick), 0)
        sketch_line(sm, p3[0], p3[1], 0, np1[0], np1[1], 0)

    exit_sketch(doc)
    extrude(doc, thickness * MM)
    print(f"✅ 齿轮已生成: m={module}, z={teeth}, 厚度={thickness}mm")


if __name__ == "__main__":
    print("SolidWorks Bridge 就绪")
    print("  from sw_bridge import *")
    print("  sw = get_sw()")
    print("  doc = new_part(sw)")
