"""生成带表格和图片的合成 .docx，用于与真实语料混合压力测试（覆盖表格样式、图片宽度、提取图片等步骤）。

只写入 --output 指定的本地目录；生成文件不入库、不上传。图片为脚本内生成的简单 PNG，不涉及任何外部素材。
"""
from __future__ import annotations

import argparse
import io
import os
import random
import struct
import sys
import zlib
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def make_png(width: int, height: int, seed: int) -> bytes:
    """生成一张简单的渐变 PNG（不依赖 Pillow）。"""
    rnd = random.Random(seed)
    base = (rnd.randint(40, 200), rnd.randint(40, 200), rnd.randint(40, 200))
    rows = []
    for y in range(height):
        row = bytearray([0])
        for x in range(width):
            r = (base[0] + x * 3 + y) % 256
            g = (base[1] + y * 5) % 256
            b = (base[2] + x ^ y) % 256
            row += bytes((r, g, b))
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    signature = b"\x89PNG\r\n\x1a\n"
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return signature + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b"")


def set_font(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "SimSun"
    style.font.size = Pt(10.5)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "SimSun")


def build_one(index: int, output_dir: str) -> None:
    rnd = random.Random(9000 + index)
    doc = Document()
    set_font(doc)
    doc.core_properties.author = f"合成作者{index % 37}"
    doc.core_properties.title = f"合成压力样本 {index:05d}"
    doc.core_properties.company = "本地合成"
    doc.add_heading(f"混合压力样本 {index:05d}", level=0)

    # 正文段落：包含可替换的标记词与多段落长文本
    for para in range(12):
        doc.add_paragraph(
            f"第 {para + 1} 段：这是本地合成的压力测试文本，包含 ALPHA_TOKEN 标记词，用于验证深度替换与极速替换的链路。"
            f"随机编号 {rnd.randint(1000, 9999)}，补充若干文字以模拟真实段落长度。"
        )

    # 2 个表格（其中一个带合并单元格的简单情况）
    for table_index in range(2):
        rows = rnd.randint(4, 8)
        cols = rnd.randint(3, 5)
        table = doc.add_table(rows=rows, cols=cols)
        for r in range(rows):
            for c in range(cols):
                cell = table.cell(r, c)
                cell.text = f"表{table_index + 1} 行{r + 1}列{c + 1} 数据 {rnd.randint(1, 999)}"
        doc.add_paragraph("")

    # 嵌入式图片两张，宽度不一（用于验证图片宽度统一与阈值）
    for image_index in range(2):
        png = make_png(rnd.randint(48, 72), rnd.randint(32, 48), seed=index * 10 + image_index)
        paragraph = doc.add_paragraph()
        run = paragraph.add_run()
        run.add_picture(io.BytesIO(png), width=Cm(4.0 + image_index * 5.0))

    path = os.path.join(output_dir, f"mixed_{index:05d}.docx")
    doc.save(path)


def worker(batch: list[tuple[int, str]]) -> int:
    for index, output_dir in batch:
        build_one(index, output_dir)
    return len(batch)


def main() -> int:
    parser = argparse.ArgumentParser(description="生成本地合成混合样本（带表格与图片的 docx）")
    parser.add_argument("--output", required=True)
    parser.add_argument("--count", type=int, default=500)
    parser.add_argument("--workers", type=int, default=min(16, os.cpu_count() or 4))
    parser.add_argument("--start", type=int, default=0)
    args = parser.parse_args()
    output_dir = str(Path(args.output).resolve())
    os.makedirs(output_dir, exist_ok=True)
    batches = []
    batch = []
    for index in range(args.start, args.start + args.count):
        batch.append((index, output_dir))
        if len(batch) >= 64:
            batches.append(batch)
            batch = []
    if batch:
        batches.append(batch)
    done = 0
    with ProcessPoolExecutor(max_workers=args.workers) as pool:
        for count in pool.map(worker, batches):
            done += count
            print(f"已生成 {done}/{args.count} 份合成混合样本", flush=True)
    print(f"完成：{output_dir} 共 {done} 份")
    return 0


if __name__ == "__main__":
    sys.exit(main())
