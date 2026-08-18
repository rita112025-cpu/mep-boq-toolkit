"""
dxf_takeoff.py — 從 DXF 圖檔清點機電圖塊數量與管線長度（數量估算 / 清圖輔助）

環境需求: pip install ezdxf pandas
限制:
  - ezdxf 只能直接讀 DXF。DWG 需先用 ODA File Converter 轉成 DXF
    （ezdxf.addons.odafc 需另外安裝 ODA File Converter 執行檔，本檔未使用）。
  - 只統計圖面上實際存在的圖元，無法判斷設計意圖，結果須與圖說核對。
"""

from __future__ import annotations

import math
from collections import Counter, defaultdict
from pathlib import Path

import ezdxf
import pandas as pd


def _segment_length(p0: tuple[float, float], p1: tuple[float, float], bulge: float) -> float:
    """LWPOLYLINE 單一線段長度。bulge 非 0 代表這段是弧線
    （bulge = tan(夾角/4)，夾角 = 4*atan(|bulge|)），要算弧長而非直線弦長，
    否則彎頭/弧形轉彎段的長度會被低估。"""
    chord = math.hypot(p1[0] - p0[0], p1[1] - p0[1])
    if not bulge:
        return chord
    theta = 4 * math.atan(abs(bulge))
    if theta == 0:
        return chord
    radius = chord / (2 * math.sin(theta / 2))
    return abs(radius * theta)


def count_blocks(path: str | Path, layer_filter: str | None = None) -> pd.DataFrame:
    """統計 INSERT（圖塊）數量，依 圖塊名稱 × 圖層 分組。

    layer_filter: 只統計圖層名稱含此字串者（不分大小寫）。None 表示全部。
    """
    doc = ezdxf.readfile(str(path))
    msp = doc.modelspace()

    counter: Counter[tuple[str, str]] = Counter()
    for e in msp.query("INSERT"):
        layer = e.dxf.layer
        if layer_filter and layer_filter.lower() not in layer.lower():
            continue
        # 陣列插入 (MINSERT) 要乘上列數×行數，否則會少算
        n = max(1, getattr(e.dxf, "row_count", 1)) * max(1, getattr(e.dxf, "column_count", 1))
        counter[(e.dxf.name, layer)] += n

    rows = [{"block": b, "layer": l, "count": c} for (b, l), c in counter.items()]
    return pd.DataFrame(rows).sort_values(["layer", "block"]).reset_index(drop=True)


def sum_line_length(path: str | Path, layer_filter: str | None = None) -> pd.DataFrame:
    """依圖層統計 LINE / LWPOLYLINE 總長度（單位＝圖檔繪圖單位，需自行確認是 mm 或 m）。"""
    doc = ezdxf.readfile(str(path))
    msp = doc.modelspace()

    total: defaultdict[str, float] = defaultdict(float)
    cnt: Counter[str] = Counter()

    for e in msp.query("LINE LWPOLYLINE"):
        layer = e.dxf.layer
        if layer_filter and layer_filter.lower() not in layer.lower():
            continue
        if e.dxftype() == "LINE":
            length = (e.dxf.end - e.dxf.start).magnitude
        else:
            raw = list(e.get_points())          # (x, y, start_width, end_width, bulge)
            pts = [(p[0], p[1]) for p in raw]
            bulges = [p[4] for p in raw]
            if e.closed and len(pts) > 2:
                pts.append(pts[0])               # 收尾段的弧度用最後一個頂點的 bulge（DXF 規格）
            length = sum(
                _segment_length(pts[i], pts[i + 1], bulges[i])
                for i in range(len(pts) - 1)
            )
        total[layer] += length
        cnt[layer] += 1

    rows = [{"layer": k, "entities": cnt[k], "length_drawing_unit": round(v, 2)}
            for k, v in total.items()]
    return pd.DataFrame(rows).sort_values("layer").reset_index(drop=True)


# ------------------------------------------------------------- 合成測試資料

def build_sample_dxf(path: str | Path) -> Path:
    """產生一份含燈具/插座圖塊與管線的測試 DXF。"""
    doc = ezdxf.new("R2010", setup=True)

    for name, w in (("LIGHT-2X2", 600.0), ("RECEPT", 200.0)):
        blk = doc.blocks.new(name=name)
        blk.add_lwpolyline([(0, 0), (w, 0), (w, w / 2), (0, w / 2)], close=True)

    msp = doc.modelspace()
    for i in range(12):
        msp.add_blockref("LIGHT-2X2", (i * 1500, 0), dxfattribs={"layer": "E-LIGHT"})
    for i in range(7):
        msp.add_blockref("RECEPT", (i * 1200, 3000), dxfattribs={"layer": "E-POWER"})
    for i in range(4):
        msp.add_blockref("RECEPT", (i * 1200, 6000), dxfattribs={"layer": "E-POWER-EMG"})

    msp.add_line((0, 0), (18000, 0), dxfattribs={"layer": "E-CONDUIT"})
    msp.add_line((0, 3000), (9600, 3000), dxfattribs={"layer": "E-CONDUIT"})
    msp.add_lwpolyline([(0, 9000), (5000, 9000), (5000, 12000)],
                       dxfattribs={"layer": "P-WATER"})

    doc.saveas(str(path))
    return Path(path)


if __name__ == "__main__":
    import os
    out = Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo")
    out.mkdir(parents=True, exist_ok=True)
    f = build_sample_dxf(out / "sample_mep.dxf")

    print("圖塊清點（全部）")
    print(count_blocks(f).to_string(index=False))

    print("\n圖塊清點（只看圖層含 'E-POWER'）")
    print(count_blocks(f, layer_filter="E-POWER").to_string(index=False))

    print("\n線段長度統計（繪圖單位）")
    print(sum_line_length(f).to_string(index=False))
