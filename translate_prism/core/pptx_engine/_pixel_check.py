"""画像領域の内容判定 — テキスト×画像の重なりが「実際に何かを隠すか」を
埋め込み画像のピクセルから直接判定する(レンダリング不要・決定論的)。

スライド座標の交差矩形を、配置枠(left/top/width/height)と切り抜き
(crop_left 等)を考慮して元画像のピクセル座標へ写像し、当該領域の
グレースケール標準偏差で内容有無を判定する(ほぼ均一=空白)。
"""

from __future__ import annotations

import io
from typing import Any, Optional

CONTENT_STD_THRESHOLD = 12.0  # 0-255 灰度std;dev 集校准值
MIN_REGION_PX = 2


def picture_region_has_content(pic: Any, region: tuple) -> Optional[bool]:
    """region=(x1,y1,x2,y2) スライドEMU(画像枠と交差済み想定)。

    Returns: True=内容あり / False=空白 / None=判定不能(EMF等)。
    """
    try:
        from PIL import Image
        blob = pic.image.blob
        im = Image.open(io.BytesIO(blob))
        if im.mode in ("RGBA", "LA", "P"):
            from PIL import Image as _I
            bg = _I.new("RGB", im.size, (255, 255, 255))
            bg.paste(im.convert("RGBA"), mask=im.convert("RGBA").split()[-1])
            im = bg
        im = im.convert("L")
    except Exception:
        return None

    left, top = pic.left, pic.top
    pw, ph = pic.width, pic.height
    if not pw or not ph or pw <= 0 or ph <= 0:
        return None
    W, H = im.size
    cl = getattr(pic, "crop_left", 0) or 0
    cr = getattr(pic, "crop_right", 0) or 0
    ct = getattr(pic, "crop_top", 0) or 0
    cb = getattr(pic, "crop_bottom", 0) or 0
    sx0, sx1 = cl * W, (1 - cr) * W
    sy0, sy1 = ct * H, (1 - cb) * H
    if sx1 <= sx0 or sy1 <= sy0:
        return None

    rx0 = max(0.0, (region[0] - left) / pw)
    rx1 = min(1.0, (region[2] - left) / pw)
    ry0 = max(0.0, (region[1] - top) / ph)
    ry1 = min(1.0, (region[3] - top) / ph)
    if rx1 <= rx0 or ry1 <= ry0:
        return None
    box = (int(sx0 + rx0 * (sx1 - sx0)), int(sy0 + ry0 * (sy1 - sy0)),
           int(sx0 + rx1 * (sx1 - sx0)), int(sy0 + ry1 * (sy1 - sy0)))
    if box[2] - box[0] < MIN_REGION_PX or box[3] - box[1] < MIN_REGION_PX:
        return None
    crop = im.crop(box)
    if max(crop.size) > 256:
        crop.thumbnail((256, 256))
    px = list(crop.getdata())
    if not px:
        return None
    mean = sum(px) / len(px)
    std = (sum((p - mean) ** 2 for p in px) / len(px)) ** 0.5
    return std > CONTENT_STD_THRESHOLD
