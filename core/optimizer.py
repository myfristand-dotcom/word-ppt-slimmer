# -*- coding: utf-8 -*-
"""Word / PPT 瘦身引擎：按 OOXML 包结构清理冗余、压缩图片并重建 ZIP。"""

from __future__ import annotations

import os
import posixpath
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

from lxml import etree

from .image_opt import optimize_image_bytes

NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REL_TAG = "{%s}Relationship" % NS_REL

# w:rsidR / w:rsidRPr / w:rsidTr ... 等修订会话 ID
RSID_RE = re.compile(rb'\s+w:rsid[A-Za-z]*="[0-9A-Fa-f]+"')
# <w:proofState .../>
PROOF_STATE_RE = re.compile(rb"\s*<w:proofState\b[^>]*/>")
THUMBNAIL_PREFIX = "docProps/thumbnail."
MEDIA_PREFIXES = ("word/media/", "ppt/media/")
WORD_SUFFIX = {".docx", ".docm"}
PPT_SUFFIX = {".pptx", ".pptm"}
SUPPORTED_SUFFIX = WORD_SUFFIX | PPT_SUFFIX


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


def _noop_log(_msg: str) -> None:
    pass


def _load_entries(src: Path):
    entries = {}
    infos = {}
    with zipfile.ZipFile(src, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            entries[info.filename] = zf.read(info)
            infos[info.filename] = info
    return entries, infos


def _rels_base_dir(rels_name: str) -> str:
    """word/_rels/document.xml.rels -> word；_rels/.rels -> ''。"""
    parent = posixpath.dirname(rels_name)  # word/_rels
    return posixpath.dirname(parent)       # word


def _collect_referenced_media(entries) -> set:
    referenced = set()
    for name, data in entries.items():
        if not name.lower().endswith(".rels"):
            continue
        base = _rels_base_dir(name)
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            raise
        for rel in root.iter(REL_TAG):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            target = rel.get("Target")
            if not target:
                continue
            target = target.replace("\\", "/")
            if target.startswith("/"):
                full = target.lstrip("/")
            else:
                full = posixpath.normpath(posixpath.join(base, target))
            if full.lower().startswith(MEDIA_PREFIXES):
                referenced.add(full.lower())
    return referenced


def _strip_thumbnail_relationship(data: bytes) -> bytes:
    root = etree.fromstring(data)
    changed = False
    for rel in list(root):
        rel_type = rel.get("Type") or ""
        if rel_type.endswith("/thumbnail"):
            root.remove(rel)
            changed = True
    if not changed:
        return data
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _strip_thumbnail_override(data: bytes) -> bytes:
    root = etree.fromstring(data)
    changed = False
    for node in list(root):
        part_name = (node.get("PartName") or "").lower()
        if part_name.startswith("/docprops/thumbnail."):
            root.remove(node)
            changed = True
    if not changed:
        return data
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _clean_package(entries, log: Callable[[str], None], kind: str = "word") -> set:
    """就地清理冗余条目，返回被修改的 XML/rels 名称；XML 异常由上层回退。"""
    removed = 0
    modified = set()

    # 1. 删除缩略图文件及其关系
    thumbnail_removed = False
    for name in list(entries):
        if name.startswith(THUMBNAIL_PREFIX):
            del entries[name]
            removed += 1
            thumbnail_removed = True
    if "_rels/.rels" in entries:
        new_rels = _strip_thumbnail_relationship(entries["_rels/.rels"])
        if new_rels != entries["_rels/.rels"]:
            entries["_rels/.rels"] = new_rels
            modified.add("_rels/.rels")
    if thumbnail_removed and "[Content_Types].xml" in entries:
        new_types = _strip_thumbnail_override(entries["[Content_Types].xml"])
        if new_types != entries["[Content_Types].xml"]:
            entries["[Content_Types].xml"] = new_types
            modified.add("[Content_Types].xml")

    # 2. 清理 Word 的 rsid / proofState（PPT 无此类冗余）
    for name in list(entries):
        if kind != "word" or not name.startswith("word/") or not name.lower().endswith(".xml"):
            continue
        data = entries[name]
        new_data = RSID_RE.sub(b"", data)
        if name == "word/settings.xml":
            new_data = PROOF_STATE_RE.sub(b"", new_data)
        if new_data != data:
            entries[name] = new_data
            modified.add(name)

    # 3. 删除未被任何关系引用的媒体文件
    referenced = _collect_referenced_media(entries)
    for name in list(entries):
        if name.startswith(MEDIA_PREFIXES) and name.lower() not in referenced:
            del entries[name]
            removed += 1

    # 4. 校验所有 XML 仍可解析（只做校验，不改写）
    for name, data in entries.items():
        if name.lower().endswith(".xml") or name.lower().endswith(".rels"):
            etree.fromstring(data)

    if removed:
        log("  已删除 %d 个冗余文件（缩略图 / 未使用媒体）" % removed)
    return modified


def _compress_images(entries, preset: str, log: Callable[[str], None]):
    total = 0
    optimized = 0
    saved = 0
    for name in list(entries):
        if not name.lower().startswith(MEDIA_PREFIXES):
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        if ext not in ("jpg", "jpeg", "png"):
            continue
        total += 1
        try:
            result = optimize_image_bytes(entries[name], name, preset)
        except Exception as exc:
            log("  跳过图片 %s：%s" % (posixpath.basename(name), exc))
            continue
        if result.changed:
            old_len = len(entries[name])
            entries[name] = result.data
            saved += old_len - len(result.data)
            optimized += 1
    if total:
        log(
            "  图片：共 %d 张，压缩 %d 张，节省 %.1f MB"
            % (total, optimized, saved / 1024.0 / 1024.0)
        )
    return total, optimized


def _write_package(entries, infos, output_path: Path) -> None:
    order = [name for name in infos.keys() if name in entries]
    if "[Content_Types].xml" in order:
        order.remove("[Content_Types].xml")
        order.insert(0, "[Content_Types].xml")

    tmp_path = output_path.with_name(output_path.name + ".tmp")
    try:
        with zipfile.ZipFile(
            tmp_path, "w", zipfile.ZIP_DEFLATED, compresslevel=9
        ) as zf:
            for name in order:
                info = infos[name]
                zi = zipfile.ZipInfo(name, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = info.external_attr
                zi.create_system = info.create_system
                zf.writestr(
                    zi,
                    entries[name],
                    compress_type=zipfile.ZIP_DEFLATED,
                    compresslevel=9,
                )
        os.replace(str(tmp_path), str(output_path))
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _verify_output(
    output_path: Path, check_names=(), required_part="word/document.xml"
) -> None:
    with zipfile.ZipFile(output_path, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            raise ValueError("ZIP 校验失败：%s" % bad)
        names = set(zf.namelist())
        for required in ("[Content_Types].xml", required_part):
            if required not in names:
                raise ValueError("输出缺少必要部件：%s" % required)
        for name in check_names:
            if name in names:
                etree.fromstring(zf.read(name))


def optimize_file(
    input_path,
    output_path=None,
    options: Optional[OptimizeOptions] = None,
    log: Optional[Callable[[str], None]] = None,
) -> OptimizeResult:
    """瘦身单个 Word 文件，返回结果；不会修改原文件。"""
    options = options or OptimizeOptions()
    log = log or _noop_log
    src = Path(input_path)
    result = OptimizeResult(success=False, input_path=str(src))

    if not src.is_file():
        result.error = "文件不存在"
        return result

    result.original_size = src.stat().st_size
    suffix = src.suffix.lower()
    if suffix in (".doc", ".ppt"):
        result.error = "不支持旧版 %s，请先另存为 %s" % (
            suffix,
            ".docx" if suffix == ".doc" else ".pptx",
        )
        return result
    if suffix not in SUPPORTED_SUFFIX:
        result.error = "仅支持 .docx / .docm / .pptx / .pptm 文件"
        return result

    kind = "word" if suffix in WORD_SUFFIX else "ppt"
    required_part = "word/document.xml" if kind == "word" else "ppt/presentation.xml"

    if output_path is None:
        output_path = resolve_output_path(src)
    out = Path(output_path)
    result.output_path = str(out)

    try:
        with zipfile.ZipFile(src, "r") as zf:
            names = zf.namelist()
    except (zipfile.BadZipFile, OSError):
        result.error = "不是有效的 Word/PPT 文档（可能已加密或损坏）"
        return result

    if required_part not in names or "[Content_Types].xml" not in names:
        result.error = "不是有效的 Word/PPT 文档（缺少必要部件）"
        return result
    if any(name.startswith("_xmlsignatures/") for name in names):
        result.error = "文件含数字签名，已跳过（修改会使签名失效）"
        return result

    entries, infos = _load_entries(src)
    modified = set()

    # 清理冗余；失败则回退为不改 XML
    if options.clean_redundant:
        try:
            modified = _clean_package(entries, log, kind)
        except Exception as exc:
            result.warning = "冗余清理失败，已跳过该步骤：%s" % exc
            log("  " + result.warning)
            entries, infos = _load_entries(src)
            modified = set()

    # 图片压缩
    if options.compress_images:
        try:
            total, optimized = _compress_images(entries, options.image_preset, log)
            result.images_total = total
            result.images_optimized = optimized
        except Exception as exc:
            result.warning = (result.warning + "；" if result.warning else "") + (
                "图片压缩失败，已保留原图：%s" % exc
            )
            log("  " + result.warning)

    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        _write_package(entries, infos, out)
        _verify_output(out, modified, required_part)
    except Exception as exc:
        # 回退：用原始内容仅重压缩，不做任何 XML / 图片改动
        try:
            if out.exists():
                out.unlink()
            raw_entries, raw_infos = _load_entries(src)
            _write_package(raw_entries, raw_infos, out)
            _verify_output(out, (), required_part)
            result.images_total = 0
            result.images_optimized = 0
            note = "输出校验失败，已回退为仅重压缩：%s" % exc
            result.warning = (result.warning + "；" if result.warning else "") + note
            log("  " + note)
        except Exception as exc2:
            result.error = "写入失败：%s" % exc2
            if out.exists():
                try:
                    out.unlink()
                except OSError:
                    pass
            return result

    result.new_size = out.stat().st_size
    result.success = True
    return result
