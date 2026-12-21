# 시험용: 숫자에 딱 붙은 아주 작은 번호 네모 16개 (글꼴 4~8pt, 숫자와 선 사이 여백 0.4~2.5pt) → 모두 찾아야 함
# python tests/make_numberbox_tight_test.py tests/data/numberbox_tight.pdf
import pymupdf, sys
doc = pymupdf.open(); page = doc.new_page(width=841.89, height=595.28)
cases=[]; x=450; y=60
for fs in (4,5,6,8):
    gh = fs*0.72   # 숫자 글자 높이 대략
    gw = pymupdf.get_text_length("8", fontsize=fs)
    for pad in (0.4, 0.8, 1.5, 2.5):
        w = gw+2*pad; h = gh+2*pad
        r = pymupdf.Rect(x, y, x+w, y+h); page.draw_rect(r, width=0.3)
        n=str(len(cases)%9+1)
        page.insert_text((x+pad, y+pad+gh), n, fontsize=fs)
        cases.append((fs,pad,round(w,2),round(h,2)))
        x += 25; y += 13
        if x>780: x=450
doc.save(sys.argv[1])
