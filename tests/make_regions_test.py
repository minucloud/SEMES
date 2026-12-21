"""시험용: designation 표 + circuit diagram 네모가 있는 도면
  python tests/make_regions_test.py tests/data/sample.pdf tests/data/regions.pdf
  python tests/make_regions_test.py tests/data/sample.pdf tests/data/regions_short.pdf 330   (designation 표 오른쪽 끝을 기준 좌표보다 짧게)"""
import pymupdf, sys
src = sys.argv[1]; out = sys.argv[2]
right = float(sys.argv[3]) if len(sys.argv) > 3 else 405.59                # designation 표 오른쪽 끝 (기준 좌표 x1 = 405.59)
doc = pymupdf.open(src); p = doc[0]
p.draw_rect(pymupdf.Rect(25, 20.15, 808.21, 575), width=1.0)               # 도면 경계선 (오른쪽 변 = part list 오른쪽 끝)
p.draw_rect(pymupdf.Rect(10, 8, 832, 587), width=0.5)                      # 바깥 여백 테두리
r1 = pymupdf.Rect(421.5, 300, 429.5, 309); p.draw_rect(r1, width=0.5)      # part list 왼쪽 끝보다 왼쪽에 있는 번호 네모 (예전엔 못 찾음)
p.insert_text((423.5, 307.5), "1", fontsize=6)
cd = pymupdf.Rect(38.9, 25.7, 419.7, 460.0); p.draw_rect(cd, width=0.8)  # circuit diagram 네모
p.insert_text((45, 40), "CIRCUIT DIAGRAM", fontsize=8)
for y in (120, 180, 240): p.draw_line((60, y), (300, y), width=0.5)        # 안쪽 전선(가로)
p.draw_line((150, 380), (150, 460), width=0.5)                             # 밑변에 닿는 전선(세로)
p.draw_line((60, 300), (290, 300), width=0.5)
p.draw_line((38.9, 200), (245, 200), width=0.5); p.draw_line((255, 200), (419.7, 200), width=0.5)  # 가운데가 끊어진 가로선 (윗변으로 보면 안 됨)
# designation 표: 제목 줄 y 497.44~506.69, 위로 2행
xs = [34.26, 80, 200, 300 if right > 320 else right - 30, right]; ys = [506.69, 497.44, 488.19, 478.94]
for x in xs: p.draw_line((x, ys[-1]), (x, ys[0]), width=0.5)
for y in ys: p.draw_line((xs[0], y), (xs[-1], y), width=0.5)
for i, t in enumerate(["NO.", "DESIGNATION", "FROM", "TO"]): p.insert_text((xs[i] + 2, ys[0] - 2.2), t, fontsize=5.5)
for r, vals in enumerate([["1", "SIG-A", "PUMP", "CTRL"], ["2", "SIG-B", "PUMP", "CTRL"]], 1):
    for i, t in enumerate(vals): p.insert_text((xs[i] + 2, ys[r] - 2.2), t, fontsize=5.5)
doc.save(out)
