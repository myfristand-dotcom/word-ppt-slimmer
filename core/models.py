# -*- coding: utf-8 -*-
"""共享数据模型：Word / PPT / PDF 共用。"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Optional

WORD_SUFFIX = {".docx", ".docm"}
PPT_SUFFIX = {".pptx", ".pptm"}
PDF_SUFFIX = {".pdf"}
SUPPORTED_SUFFIX = WORD_SUFFIX | PPT_SUFFIX | PDF_SUFFIX


@dataclass
class OptimizeOptions:
    compress_images: bool = True
    clean_redundant: bool = True
    image_preset: str = "balanced"


@dataclass
class OptimizeResult:
    success: bool
    input_path: str
    output_path: Optional[str] = None
    original_size: int = 0
    new_size: int = 0
    images_total: int = 0
    images_optimized: int = 0
    warning: str = ""
    error: str = ""

    @property
    def saved_bytes(self) -> int:
        return max(0, self.original_size - self.new_size)

    @property
    def saved_ratio(self) -> float:
        if self.original_size <= 0:
            return 0.0
        return (self.original_size - self.new_size) / float(self.original_size)


def resolve_output_path(src: Path, out_dir: Optional[Path] = None) -> Path:
    """生成不覆盖原文件、也不覆盖已有输出的目标路径。"""
    target_dir = Path(out_dir) if out_dir else src.parent
    stem = src.stem + "_瘦身"
    candidate = target_dir / (stem + src.suffix)
    index = 2
    while candidate.exists():
        candidate = target_dir / ("%s(%d)%s" % (stem, index, src.suffix))
        index += 1
    return candidate
