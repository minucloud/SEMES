# 시험용: part list 번호와 맞지 않는 숫자의 사유가 경우마다 다르게 나오는 도면
# python tests/make_loose_reasons_test.py tests/data/loose_reasons.pdf
# 1 = 정상 번호 네모 / 2 = 왼쪽 변이 반쯤 끊긴 네모 + 치수 '2 mm' / 3 = 동그라미 안 / 4 = 테두리 없이 채운 네모 위
# 5 = 'PIN 5' (네모 없음) / 6 = 'NOTE' 와 같은 네모 / 7 = 도면 영역 밖에만 있음 / 8 = 어디에도 없음
import pymupdf, sys
doc = pymupdf.open(); page = doc.new_page(width=841.89, height=595.28)
xs = [431.04, 451, 501, 661, 711, 741, 808.21]
hdr = ["No.", "Type", "Specification", "Maker", "Q'ty", "Remark"]
items = [("A", "PART-A"), ("B", "PART-B"), ("C", "PART-C"), ("D", "PART-D"), ("E", "PART-E"), ("F", "PART-F"), ("G", "PART-G"), ("H", "PART-H")]
y1, rh = 506.69, 9.25
ys = [y1 - rh * k for k in range(len(items) + 2)]
for x in xs: page.draw_line((x, ys[-1]), (x, y1), width=0.5)
for y in ys: page.draw_line((xs[0], y), (xs[-1], y), width=0.5)
def row_text(r, vals):
    for i, v in enumerate(vals): page.insert_text((xs[i] + 1.5, ys[r] - 2.2), v, fontsize=5.5)
row_text(0, hdr)
for k, (t, s) in enumerate(items, 1): row_text(k, [str(k), t, s, "", "1", ""])
def txt(x, y, t, fs=8): page.insert_text((x, y), t, fontsize=fs)
page.draw_rect(pymupdf.Rect(460, 50, 474, 64), width=0.6); txt(464.5, 60, "1")                      # 1 정상
r = pymupdf.Rect(500, 50, 514, 64)
page.draw_line(r.tl, r.tr, width=0.6); page.draw_line(r.tr, r.br, width=0.6); page.draw_line(r.br, r.bl, width=0.6)
page.draw_line((r.x0, r.y0 + 7), r.bl, width=0.6); txt(504.5, 60, "2")                                # 2 왼쪽 변 반만
txt(600, 120, "2"); txt(606, 120, "mm")                                                               # 치수 '2 mm'
page.draw_circle((547, 57), 7, width=0.6); txt(544.5, 60, "3")                                        # 3 동그라미
page.draw_rect(pymupdf.Rect(580, 50, 594, 64), color=None, fill=(0.85, 0.85, 0.85)); txt(584.5, 60, "4")  # 4 채운 네모
txt(620, 60, "PIN"); txt(636, 60, "5")                                                                # 5 PIN 5
page.draw_rect(pymupdf.Rect(660, 48, 720, 66), width=0.6); txt(665, 60, "6"); txt(680, 60, "NOTE")   # 6 NOTE 와 같은 네모
page.draw_rect(pymupdf.Rect(200, 50, 214, 64), width=0.6); txt(204.5, 60, "7")                      # 7 도면 영역 밖
doc.save(sys.argv[1])
