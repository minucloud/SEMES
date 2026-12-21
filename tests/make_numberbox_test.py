# 시험용: 여러 크기·모양의 번호 네모가 든 도면 (python tests/make_numberbox_test.py tests/data/numberbox_sizes.pdf)
# 1~6 = 숫자 하나만 든 네모(아주 작음·큼·가로로 긺·세로로 긺·선 4개·보통) → 모두 찾아야 함
# 7 = 숫자+다른 글자 칸, 8 = 네모 없는 숫자, "9 10" = 숫자 둘 든 칸 → 번호 네모 아님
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
def box(r, n, fs, sep=False):
    r = pymupdf.Rect(r)
    if sep:
        for a, b in ((r.tl, r.tr), (r.tr, r.br), (r.br, r.bl), (r.bl, r.tl)): page.draw_line(a, b, width=0.6)
    else:
        page.draw_rect(r, width=0.6)
    tw = pymupdf.get_text_length(n, fontsize=fs)
    page.insert_text((r.x0 + (r.width - tw) / 2, r.y0 + (r.height + fs * 0.7) / 2), n, fontsize=fs)
box((450, 60, 457, 67), "1", 5)                    # 아주 작은 네모
box((480, 50, 560, 100), "2", 20)                  # 큰 네모 80x50
box((580, 60, 680, 74), "3", 8)                    # 가로로 긴 네모 (7:1)
box((700, 40, 714, 100), "4", 8)                   # 세로로 긴 네모
box((450, 130, 495, 165), "5", 12, sep=True)       # 선 4개로 그린 45x35
box((520, 140, 532, 152), "6", 7)                  # 보통 네모
r = pymupdf.Rect(560, 130, 640, 160); page.draw_rect(r, width=0.6)   # 숫자 + 다른 글자 → 번호 네모 아님
page.insert_text((565, 148), "7", fontsize=8); page.insert_text((580, 148), "NOTE", fontsize=8)
page.insert_text((670, 150), "8", fontsize=8)       # 네모 없는 숫자
r = pymupdf.Rect(450, 200, 520, 230); page.draw_rect(r, width=0.6)   # 숫자 둘 → 아님
page.insert_text((460, 220), "9", fontsize=8); page.insert_text((490, 220), "10", fontsize=8)
doc.save(sys.argv[1])
