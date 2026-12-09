# -*- coding: utf-8 -*-
"""图片压缩：对 OOXML 包内 word/media 下的 JPEG / PNG 进行缩放与重编码。"""

from __future__ import annotations

import io
from dataclasses import dataclass

from PIL import Image, ImageOps

# 防止异常超大图片拖垮内存（超过 2 亿像素直接拒绝）
Image.MAX_IMAGE_PIXELS = 200_000_000

# 清晰度档位：最长边像素上限、JPEG 质量
PRESETS = {
    "high": (2560, 90),
    "balanced": (1920, 85),
    "small": (1280, 75),
}

PRESET_LABELS = {
    "high": "高质量",
    "balanced": "均衡",
    "small": "小体积",
}

SUPPORTED_EXT = {"jpg", "jpeg", "png"}


@dataclass
class ImageResult:
    data: bytes
    changed: bool
    width: int = 0
    height: int = 0
    note: str = ""


def _ext_of(name: str) -> str:
    base = name.rsplit("/", 1)[-1]
    return base.rsplit(".", 1)[-1].lower() if "." in base else ""


def optimize_image_bytes(data: bytes, filename: str, preset: str = "balanced") -> ImageResult:
    """压缩单张图片字节；不支持或失败时抛出异常，由调用方跳过。"""
    ext = _ext_of(filename)
    if ext not in SUPPORTED_EXT:
        return ImageResult(data=data, changed=False, note="不支持的图片格式")

    max_edge, quality = PRESETS.get(preset, PRESETS["balanced"])

    with Image.open(io.BytesIO(data)) as im:
        im.load()

        # 按 EXIF 方向摆正（输出不保留 EXIF）
        try:
            im = ImageOps.exif_transpose(im)
        except Exception:
            pass

        width, height = im.size
        long_edge = max(width, height) or 1
        if long_edge > max_edge:
            scale = max_edge / float(long_edge)
            new_size = (max(1, int(width * scale)), max(1, int(height * scale)))
            im = im.resize(new_size, Image.LANCZOS)

        final_width, final_height = im.size
        out = io.BytesIO()
        if ext in ("jpg", "jpeg"):
            if im.mode != "RGB" and im.mode != "L":
                im = im.convert("RGB")
            # 使用基线 JPEG，兼容性最好
            im.save(out, format="JPEG", quality=quality, optimize=True, progressive=False)
        else:  # png
            im.save(out, format="PNG", optimize=True)

    new_data = out.getvalue()
    changed = len(new_data) < len(data)
    return ImageResult(
        data=new_data if changed else data,
        changed=changed,
        width=final_width,
        height=final_height,
    )
