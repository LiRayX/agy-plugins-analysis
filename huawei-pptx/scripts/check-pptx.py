#!/usr/bin/env python3
"""检查 PPTX 封装、实际幻灯片顺序和原生对象数量。"""
import argparse
import posixpath
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def check(path, expect_native_text):
    if path.suffix.lower() != ".pptx":
        raise ValueError("交付文件扩展名必须为 .pptx。")
    with ZipFile(path) as package:
        failed = package.testzip()
        if failed:
            raise ValueError(f"封装文件损坏：{failed}")
        content_types = ET.fromstring(package.read("[Content_Types].xml"))
        content_type = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
        if not any(node.get("PartName") == "/ppt/presentation.xml"
                   and node.get("ContentType") == content_type for node in content_types):
            raise ValueError("封装中没有 PPTX 主演示文稿。")
        presentation = ET.fromstring(package.read("ppt/presentation.xml"))
        size = presentation.find(f"{{{P}}}sldSz")
        if size is None:
            raise ValueError("封装中缺少幻灯片尺寸。")
        width, height = int(size.attrib["cx"]), int(size.attrib["cy"])
        if width <= 0 or height <= 0:
            raise ValueError("幻灯片尺寸无效。")
        print(f"画布比例 {width / height:.3f}（16:9 ≈ 1.778）")
        relationships = ET.fromstring(package.read("ppt/_rels/presentation.xml.rels"))
        targets = {
            node.get("Id"): node.attrib["Target"]
            for node in relationships.findall(f"{{{PKG}}}Relationship")
            if node.get("Type") == f"{R}/slide" and node.get("TargetMode") != "External"
        }
        slides = presentation.findall(f"{{{P}}}sldIdLst/{{{P}}}sldId")
        if not slides:
            raise ValueError("演示文稿没有幻灯片。")
        native_pages = 0
        for i, slide_id in enumerate(slides, 1):
            target = unquote(targets[slide_id.attrib[f"{{{R}}}id"]])
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath("ppt/" + target)
            slide = ET.fromstring(package.read(part))
            text = sum(bool(node.text and node.text.strip()) for node in slide.iter(f"{{{A}}}t"))
            tables = sum(1 for _ in slide.iter(f"{{{A}}}tbl"))
            pictures = sum(1 for _ in slide.iter(f"{{{P}}}pic"))
            native_pages += bool(text)
            print(f"第 {i} 页 · 原生文本段 {text} · 表格 {tables} · 图片 {pictures}")
        if expect_native_text and not native_pages:
            raise ValueError("成品中没有找到原生文字。")
        print(f"已检查 {len(slides)} 页，其中 {native_pages} 页含原生文字。")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--expect-native-text", action="store_true")
    args = parser.parse_args()
    try:
        check(args.pptx, args.expect_native_text)
    except (OSError, BadZipFile, KeyError, ValueError, ET.ParseError) as exc:
        print(f"检查失败：{exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
