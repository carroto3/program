from kompas import Drawing, Style

print("=" * 50)
print("KOMPAS Drawing Test")
print("=" * 50)

d = Drawing("test_part")

# A4图纸中央位置
cx, cy = 100, 150

print("\n[Drawing]")

# 矩形轮廓 100x60
d.rect(cx-50, cy-30, 100, 60)
print("  rect OK")

# 中心圆孔 R20
d.circle(cx, cy, 20)
print("  circle OK")

# 四个安装孔 R5
for dx, dy in [(-35, -18), (35, -18), (-35, 18), (35, 18)]:
    d.circle(cx + dx, cy + dy, 5)
    d.center_mark(cx + dx, cy + dy, 3)
print("  holes OK")

# 轴线
d.cross_axis(cx, cy, 120, 80)
print("  axis OK")

# 虚线
d.dashed_line(cx-20, cy-30, cx-20, cy+30)
print("  dashed OK")

# 文字
d.text(cx-25, cy-50, "TEST-001", 5, 0)
print("  text OK")

print("\n[Saving]")
fp = d.save()
d.zoom_all()

print("\n" + "=" * 50)
print("DONE!")
print("File:", fp)
print("=" * 50)