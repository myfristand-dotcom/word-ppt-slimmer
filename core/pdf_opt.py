# -*- coding: utf-8 -*-
"""PDF 瘦身：结构无损压缩（qpdf）+ 可选图片重采样重编码。"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Callable, Optional, Tuple

from PIL import Image, ImageOps

from .image_opt import PRESETS
from .models import OptimizeOptions, OptimizeResult, resolve_output_path

Image.MAX_IMAGE_PIXELS = 200_000_000

try:  # pikepdf 依赖 qpdf 的二进制扩展，导入失败时由调用方给出友好提示
    import pikepdf
    from pikepdf import ObjectStreamMode, StreamDecodeLevel
except Exception:  # pragma: no cover - 仅环境缺失时触发
    pikepdf = None


def _noop_log(_msg: str) -> None:
    pass


def _iter_image_streams(pdf):
    for obj in pdf.objects:
        if obj is None:
            continue
        try:
            if not isinstance(obj, pikepdf.Stream):
                continue
            if str(obj.get("/Subtype", "")) != "/Image":
                continue
        except Exception:
            continue
        yield obj


def _single_filter(obj) -> str:
    filt = obj.get("/Filter")
    if filt is None:
        return ""
    if isinstance(filt, pikepdf.Array):
        if len(filt) != 1:
            return ""
        filt = filt[0]
    return str(filt)


def _has_signature(pdf) -> bool:
    """检测文档是否含数字签名域（修改会使签名失效）。"""
    try:
        acro = pdf.Root.get("/AcroForm")
        if acro is None:
            return False
        fields = acro.get("/Fields")
        if fields is None:
            return False
        stack = list(fields)
        while stack:
            field = stack.pop()
            try:
                if str(field.get("/FT", "")) == "/Sig":
                    return True
                kids = field.get("/Kids")
                if kids is not None:
                    stack.extend(list(kids))
            except Exception:
                continue
    except Exception:
        return False
    return False


def _resize_jpeg(data: bytes, preset: str) -> Optional[Tuple[bytes, int, int]]:
    """对 JPEG 原始字节重采样并重编码；无法处理或不划算时返回 None。"""
    max_edge, quality = PRESETS.get(preset, PRESETS["balanced"])
    try:
        with Image.open(io.BytesIO(data)) as im:
            im.load()
            if im.mode not in ("RGB", "L"):
                return None
            width, height = im.size
            if width <= 0 or height <= 0:
                return None
            try:
                im = ImageOps.exif_transpose(im)
            except Exception:
                pass
            long_edge = max(im.size)
            need_resize = long_edge > max_edge
            if need_resize:
                scale = max_edge / float(long_edge)
                new_size = (max(1, int(im.size[0] * scale)), max(1, int(im.size[1] * scale)))
                im = im.resize(new_size, Image.LANCZOS)
            out = io.BytesIO()
            im.save(out, format="JPEG", quality=quality, optimize=True, progressive=False)
            new_data = out.getvalue()
            new_w, new_h = im.size
    except Exception:
        return None
    return new_data, new_w, new_h


def _replace_stream(obj, data: bytes, width: int, height: int) -> None:
    obj.write(data, filter=pikepdf.Name.DCTDecode)
    obj.Width = width
    obj.Height = height
    obj.BitsPerComponent = 8
    for key in ("/DecodeParms", "/ColorTransform", "/SMaskInData", "/Interpolate"):
        if key in obj:
            del obj[key]


def _compress_images(pdf, preset: str, log: Callable[[str], None]):
    total = 0
    optimized = 0
    saved = 0
    for obj in _iter_image_streams(pdf):
        total += 1
        try:
            if obj.get("/SMask") is not None or obj.get("/Mask") is not None:
                continue
            if _single_filter(obj) != "/DCTDecode":
                continue
            if str(obj.get("/ColorSpace", "")) not in ("/DeviceRGB", "/DeviceGray"):
                continue
            if int(obj.get("/BitsPerComponent", 8)) != 8:
                continue
            if int(obj.get("/Width", 0)) <= 0 or int(obj.get("/Height", 0)) <= 0:
                continue
            raw = obj.read_raw_bytes()
        except Exception:
            continue
        result = _resize_jpeg(raw, preset)
        if not result:
            continue
        new_data, new_w, new_h = result
        # 仅在体积明显变小（≥8%）时才替换，避免画质损失却几乎无收益
        if len(new_data) >= len(raw) * 0.92:
            continue
        try:
            _replace_stream(obj, new_data, new_w, new_h)
        except Exception:
            continue
        saved += len(raw) - len(new_data)
        optimized += 1
    if total:
        log(
            "  图片：共 %d 张，压缩 %d 张，节省 %.1f MB"
            % (total, optimized, saved / 1024.0 / 1024.0)
        )
    return total, optimized


def _save_pdf(pdf, out: Path) -> None:
    tmp = out.with_name(out.name + ".tmp")
    try:
        pdf.save(
            str(tmp),
            compress_streams=True,
            stream_decode_level=StreamDecodeLevel.generalized,
            object_stream_mode=ObjectStreamMode.generate,
            recompress_flate=True,
            linearize=False,
            preserve_pdfa=True,
            qdf=False,
        )
        tmp.replace(out)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def _verify_pdf(path: Path, expected_pages: int) -> None:
    with pikepdf.open(str(path)) as check:
        pages = len(check.pages)
        if expected_pages and pages != expected_pages:
            raise ValueError("页数不一致（%d → %d）" % (expected_pages, pages))


def optimize_pdf_file(
    input_path,
    output_path=None,
    options: Optional[OptimizeOptions] = None,
    log: Optional[Callable[[str], None]] = None,
    result: Optional[OptimizeResult] = None,
) -> OptimizeResult:
    """瘦身单个 PDF；不会修改原文件。"""
    options = options or OptimizeOptions()
    log = log or _noop_log
    src = Path(input_path)
    result = result or OptimizeResult(success=False, input_path=str(src))
    result.input_path = str(src)

    if pikepdf is None:
        result.error = "缺少 PDF 处理组件（pikepdf），无法处理 PDF"
        return result
    if not src.is_file():
        result.error = "文件不存在"
        return result

    result.original_size = src.stat().st_size
    out = Path(output_path) if output_path else resolve_output_path(src)
    result.output_path = str(out)
    out.parent.mkdir(parents=True, exist_ok=True)

    try:
        pdf = pikepdf.open(str(src))
    except pikepdf.PasswordError:
        result.error = "PDF 已加密，请先解除密码保护"
        return result
    except Exception as exc:
        result.error = "无法读取 PDF（可能已损坏或格式异常）"
        log("  PDF 读取失败：%s" % exc)
        return result

    with pdf:
        if _has_signature(pdf):
            result.error = "文件含数字签名，已跳过（修改会使签名失效）"
            return result
        try:
            page_count = len(pdf.pages)
        except Exception:
            page_count = 0

        # 1. 结构无损清理：移除未被引用的对象
        if options.clean_redundant:
            try:
                before = len(pdf.objects)
                pdf.remove_unreferenced_resources()
                after = len(pdf.objects)
                if before > after:
                    log("  已移除 %d 个未引用对象" % (before - after))
            except Exception as exc:
                result.warning = "结构清理失败，已跳过该步骤：%s" % exc
                log("  " + result.warning)

        # 2. 图片重采样
        if options.compress_images:
            try:
                total, optimized = _compress_images(pdf, options.image_preset, log)
                result.images_total = total
                result.images_optimized = optimized
            except Exception as exc:
                note = "图片压缩失败，已保留原图：%s" % exc
                result.warning = (result.warning + "；" if result.warning else "") + note
                log("  " + note)

        try:
            _save_pdf(pdf, out)
        except Exception as exc:
            result.error = "写入失败：%s" % exc
            if out.exists():
                try:
                    out.unlink()
                except OSError:
                    pass
            return result

    try:
        _verify_pdf(out, page_count)
    except Exception as exc:
        note = "输出校验未通过：%s" % exc
        result.warning = (result.warning + "；" if result.warning else "") + note
        log("  " + note)

    result.new_size = out.stat().st_size
    result.success = True
    return result
