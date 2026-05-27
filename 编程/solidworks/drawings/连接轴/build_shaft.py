"""连接轴 —— SolidWorks 全参数建模 (参考面法)
轴结构: φ17h7(20) → φ20(25)+φ28肩(5) → φ22h8(65) → φ18h7(20) → M12(15)
总长: 150mm
"""
import sys, time
import win32com.client

sw = win32com.client.dynamic.Dispatch('SldWorks.Application')
sw.Visible = True

TPL = r'C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2025\templates\gb_part.prtdot'
doc = sw.NewDocument(TPL, 0, 0, 0)
time.sleep(0.3)

sm = doc.SketchManager
fm = doc.FeatureManager
sketch_id = 0
MM = 0.001

def make_sketch_on_plane(plane_name, radius_mm):
    """在指定基准面上画圆心在原点的圆"""
    doc.ClearSelection2(True)
    doc.SelectByID(plane_name, "PLANE", 0, 0, 0)
    doc.SketchManager.InsertSketch(True)
    sm.CreateCircle(0, 0, 0, radius_mm * MM, 0, 0)
    doc.SketchManager.InsertSketch(True)

def extrude_sketch(sketch_name, height_mm):
    """选中草图并拉伸"""
    doc.ClearSelection2(True)
    doc.SelectByID(sketch_name, "SKETCH", 0, 0, 0)
    d = height_mm * MM
    fm.FeatureExtrusion2(
        True, False, False, 0, 0, d, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        True, True, True, 0, 0, False
    )

def make_offset_plane(from_plane, offset_mm):
    """从基准面偏移创建新参考面，返回名称"""
    doc.ClearSelection2(True)
    doc.SelectByID(from_plane, "PLANE", 0, 0, 0)
    result = fm.InsertRefPlane(8, offset_mm * MM, 0, 0, 0, 0)
    # 新平面的名字由 SW 自动分配 (平面1, 平面2...)
    # 遍历特征找到最新平面
    feat = doc.FirstFeature()
    last_plane = None
    while feat:
        if feat.GetTypeName() == "RefPlane":
            last_plane = feat
        feat = feat.GetNextFeature()
    return last_plane.Name if last_plane else None

# ─── 1. φ17h7 ──────────────────────────────────
make_sketch_on_plane("上视基准面", 8.5)
extrude_sketch("草图1", 20)
print("[1] φ17h7 x 20mm")

# ─── 2. 创建所有需要的参考面 ────────────────────
# 轴段端面位置: Z=20, Z=45, Z=50, Z=115, Z=135
planes = {}
for label, z_mm in [("P20", 20), ("P45", 45), ("P50", 50), ("P115", 115), ("P135", 135)]:
    name = make_offset_plane("上视基准面", z_mm)
    planes[label] = name
    print(f"  参考面 {label} @ Z={z_mm}mm → {name}")

# ─── 3. φ20 ────────────────────────────────────
make_sketch_on_plane(planes["P20"], 10)
extrude_sketch(f"草图2", 25)
print("[2] φ20 x 25mm")

# ─── 4. φ28肩 ──────────────────────────────────
make_sketch_on_plane(planes["P45"], 14)
extrude_sketch(f"草图3", 5)
print("[3] φ28肩 x 5mm")

# ─── 5. φ22h8 ──────────────────────────────────
make_sketch_on_plane(planes["P50"], 11)
extrude_sketch(f"草图4", 65)
print("[4] φ22h8 x 65mm")

# ─── 6. φ18h7 ──────────────────────────────────
make_sketch_on_plane(planes["P115"], 9)
extrude_sketch(f"草图5", 20)
print("[5] φ18h7 x 20mm")

# ─── 7. M12 ────────────────────────────────────
make_sketch_on_plane(planes["P135"], 6)
extrude_sketch(f"草图6", 15)
print("[6] M12 x 15mm")

# ─── 8. 圆角 R0.5 ──────────────────────────────
print("添加圆角 R0.5...")
try:
    doc.ClearSelection2(True)
    doc.SelectByID("", "EDGE", 8.5*MM, 0, 20*MM)
    doc.SelectByID("", "EDGE", 6*MM, 0, 135*MM)
    fm.FeatureFillet(1, 0.5*MM, 1, 0, 0, 0, 0)
    print("  R0.5 OK")
except Exception as e:
    print(f"  跳过: {e}")

# ─── 9. 两端倒角 C1 ────────────────────────────
print("添加倒角 C1...")
try:
    doc.ClearSelection2(True)
    doc.SelectByID("", "EDGE", 8.5*MM, 0, 0)
    doc.SelectByID("", "EDGE", 6*MM, 0, 150*MM)
    fm.FeatureChamfer(4, 1*MM, 45/180.0*3.14159, 0, 0, 0, 0, 0)
    print("  C1 OK")
except Exception as e:
    print(f"  跳过: {e}")

# ─── 保存 ──────────────────────────────────────
path = r'd:\C\编程\solidworks\drawings\连接轴\连接轴.SLDPRT'
doc.SaveAs(path)
print(f"\n✅ 已保存: {path}")
print("  轴主体完成，请检查 SolidWorks 窗口")
