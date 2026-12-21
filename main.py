import ezdxf
import json
from collections import Counter
from ezdxf import path

doc = ezdxf.readfile("sample.dxf")
msp = doc.modelspace()

GEOM = {"LINE", "LWPOLYLINE", "POLYLINE", "ARC", "CIRCLE", "ELLIPSE", "SPLINE"}
objects = []
skipped = Counter()


def handle(e, block=None):
    t = e.dxftype()
    base = {"type": t, "layer": e.dxf.layer, "block": block}

    if t in GEOM:
        # 선/폴리라인(bulge 포함)/호/원/스플라인을 점 목록으로 통일
        try:
            pts = [[v.x, v.y] for v in path.make_path(e).flattening(0.05)]
        except Exception:
            skipped[t] += 1
            return
        objects.append({**base, "points": pts})

    elif t == "TEXT":
        objects.append({**base, "text": e.dxf.text,
                        "position": list(e.dxf.insert)[:2],
                        "height": e.dxf.height,
                        "rotation": e.dxf.get("rotation", 0)})

    elif t == "MTEXT":
        objects.append({**base, "text": e.plain_text(),
                        "position": list(e.dxf.insert)[:2],
                        "height": e.dxf.get("char_height", 2.5),
                        "rotation": e.dxf.get("rotation", 0)})

    elif t == "INSERT":
        attribs = {a.dxf.tag: a.dxf.text for a in e.attribs}
        objects.append({**base, "name": e.dxf.name,
                        "position": list(e.dxf.insert)[:2],
                        "rotation": e.dxf.get("rotation", 0),
                        "attribs": attribs})
        # 블록 내부를 변환(위치/회전/스케일) 적용된 상태로 펼침
        for v in e.virtual_entities():
            handle(v, block=e.dxf.name)

    else:
        skipped[t] += 1


for entity in msp:
    handle(entity)

with open("cad_data.json", "w", encoding="utf-8") as f:
    json.dump(objects, f, ensure_ascii=False, indent=2)

print(f"추출 완료: {len(objects)}개")
print("타입별:", dict(Counter(o["type"] for o in objects)))
print("미처리:", dict(skipped))
