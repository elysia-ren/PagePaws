"""把本地 JSON 语料聚合转换为大量 .docx（每份约 5–10 页），供大样本压力测试使用。

只读取 --input 指定的本地语料、只写入 --output 指定的本地目录；脚本本身不包含任何语料内容，
生成的文件不入库、不打包、不上传。

两种结构自动识别：
  * JSON Lines（每行一个对象，如 人民日报2023.json：pub_time / title / content）
  * JSON 数组（如 JournalArticle*.json：title_c / title_e / showwriter / showorgan / remark_c / remark_e ...）

每份 Word 连续排版多条记录（标题 + 来源/作者等信息 + 正文），默认约 6–9 页，最大不超过 10 页。
多条记录长度差异大，因此先读取记录、按“有效字符权重”分组到约 7.5 页的目标，再交给多个进程并行渲染。
特别长的单条记录会在段落边界拆成“（续）”，避免单份文档超过页数上限。

用法：
  python tools/CorpusToWord/convert_corpus.py --input 测试文档库 --output stress-output/corpus \
      --news-docs 30000 --journal-docs 30000 --journal-files 1 --workers 16
"""
from __future__ import annotations

import argparse
import json
import os
import random
import sys
import time
from concurrent.futures import ProcessPoolExecutor, wait, FIRST_COMPLETED
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

# 经过 Word 实际排版校准的粗略参数：按 10.5 磅宋体、默认页面估算，
# 每页约可排 1250 个字符，另外每个段落（标题、元信息行、正文段）会额外占约 32 个字符的行距/段距。
# 这不是精确排版模型，只用于让每份文档大致落在 5–10 页。
CHARS_PER_PAGE = 1250
PARAGRAPH_OVERHEAD = 32
DEFAULT_TARGET_PAGES = 7.5
DEFAULT_MAX_PAGES = 9.6
DEFAULT_MIN_PAGES = 5.2


def clean_text(value) -> str:
    """去掉 XML 1.0 不允许的控制字符，保留制表/换行。"""
    if value is None:
        return ""
    if not isinstance(value, str):
        value = str(value)
    return "".join(
        ch for ch in value if ch in "\t\n\r" or (ord(ch) >= 0x20 and ord(ch) not in (0xFFFE, 0xFFFF))
    ).strip()


def set_document_font(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "SimSun"
    style.font.size = Pt(10.5)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "SimSun")


def add_body(doc: Document, text: str) -> None:
    for line in text.split("\n"):
        line = line.strip()
        if line:
            doc.add_paragraph(line)


def record_weight(title: str, lines: list[str], body: str) -> int:
    """估算一条记录占用的有效字符数（含标题、元信息、正文以及每个段落的固定开销）。"""
    weight = len(title) * 2 + PARAGRAPH_OVERHEAD
    weight += sum(len(line) + PARAGRAPH_OVERHEAD for line in lines)
    paragraphs = [p for p in body.split("\n") if p.strip()]
    weight += sum(len(p) + PARAGRAPH_OVERHEAD for p in paragraphs)
    return weight


def add_heading_block(doc: Document, title: str, lines: list[str], *, first: bool) -> None:
    if not first:
        p = doc.add_paragraph("— — —")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph = doc.add_heading(title, level=1)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for line in lines:
        if line:
            meta = doc.add_paragraph(line)
            meta.alignment = WD_ALIGN_PARAGRAPH.CENTER


def news_parts(record: dict) -> tuple[str, list[str], str] | None:
    title = clean_text(record.get("title")) or "无标题新闻"
    content = clean_text(record.get("content"))
    if not content:
        return None
    pub_time = clean_text(record.get("pub_time"))
    lines = [pub_time, "来源：人民日报"] if pub_time else ["来源：人民日报"]
    return title, lines, content


def journal_parts(record: dict) -> tuple[str, list[str], str] | None:
    title_c = clean_text(record.get("title_c")) or "无标题论文"
    title_e = clean_text(record.get("title_e"))
    remark_c = clean_text(record.get("remark_c"))
    remark_e = clean_text(record.get("remark_e"))
    if not (title_c or remark_c):
        return None

    author = clean_text(record.get("showwriter"))
    organ = clean_text(record.get("showorgan"))
    media = clean_text(record.get("media_c"))
    years = clean_text(record.get("years"))
    vol = clean_text(record.get("vol"))
    num = clean_text(record.get("num"))
    begin = clean_text(record.get("beginpage"))
    end = clean_text(record.get("endpage"))
    citation = "，".join(x for x in [
        media,
        f"{years}年" if years else "",
        f"第{vol}卷" if vol else "",
        f"第{num}期" if num else "",
        f"{begin}-{end}页" if begin or end else "",
    ] if x)

    lines: list[str] = []
    if title_e:
        lines.append(title_e)
    if author:
        lines.append(author)
    if organ:
        lines.append(organ)
    if citation:
        lines.append(citation)
    keyword_c = clean_text(record.get("keyword_c"))
    if keyword_c:
        lines.append("关键词：" + keyword_c)
    keyword_e = clean_text(record.get("keyword_e"))
    cls = clean_text(record.get("class"))
    if cls:
        lines.append("分类号：" + cls)

    body_parts: list[str] = []
    if remark_c:
        body_parts.append("摘要")
        body_parts.extend(clean_text(remark_c).split("\n"))
    if keyword_e:
        body_parts.append("关键词（英文）：" + keyword_e)
    if remark_e:
        body_parts.append("Abstract")
        body_parts.extend(clean_text(remark_e).split("\n"))
    return title_c, lines, "\n".join(x for x in body_parts if x.strip())


def split_oversized(title: str, lines: list[str], body: str, maximum: int) -> list[tuple[str, list[str], str]]:
    """把超过单份上限的记录按段落拆开（标题加“（续）”），每段仍受页数上限约束。"""
    paragraphs = [p for p in body.split("\n") if p.strip()]
    chunks: list[tuple[str, list[str], str]] = []
    current: list[str] = []
    current_len = 0
    budget = maximum - len(title) * 2 - sum(len(x) for x in lines) - 160
    for para in paragraphs:
        if current and current_len + len(para) > budget:
            chunks.append((title, lines, "\n".join(current)))
            lines = [x for x in lines if not x.startswith("来源")]
            title = title + "（续）"
            current = []
            current_len = 0
        if len(para) > budget:
            step = max(200, budget)
            for start in range(0, len(para), step):
                chunks.append((title, lines, para[start:start + step]))
                lines = [x for x in lines if not x.startswith("来源")]
                title = title + "（续）"
            current = []
            current_len = 0
            continue
        current.append(para)
        current_len += len(para)
    if current:
        chunks.append((title, lines, "\n".join(current)))
    return chunks or [(title, lines, body)]


class DocGrouper:
    """把记录流分组为一份份文档；只做纯文本分组，不创建 Word 对象，因此很快。"""

    def __init__(self, target_pages: float, max_pages: float, kind: str):
        self.target = int(target_pages * CHARS_PER_PAGE)
        self.maximum = int(max_pages * CHARS_PER_PAGE)
        self.kind = kind

    def iter_docs(self, parts_iter):
        """产出 (kind, doc_index, parts, estimated_weight)。"""
        index = 0
        parts: list[tuple[str, list[str], str]] = []
        weight_in_doc = 0

        def flush():
            nonlocal index, parts, weight_in_doc
            if parts:
                index += 1
                yield self.kind, index, parts, weight_in_doc
                parts = []
                weight_in_doc = 0

        for title, lines, body in parts_iter:
            weight = record_weight(title, lines, body)
            if weight > self.maximum - 300:
                for chunk in split_oversized(title, lines, body, self.maximum):
                    yield from flush()
                    parts = [chunk]
                    weight_in_doc += record_weight(*chunk)
                    yield from flush()
                continue
            if parts and weight_in_doc + weight > self.maximum:
                yield from flush()
            parts.append((title, lines, body))
            weight_in_doc += weight
            if weight_in_doc >= self.target:
                yield from flush()
        yield from flush()


def render_doc(kind: str, doc_index: int, parts: list[tuple[str, list[str], str]], output_dir: str) -> float:
    """在子进程中渲染一份文档并保存；返回估算页数。"""
    doc = Document()
    set_document_font(doc)
    doc.core_properties.author = "本地语料测试"
    doc.core_properties.title = f"语料聚合文档（{kind}）"
    weight = 0
    for i, (title, lines, body) in enumerate(parts):
        add_heading_block(doc, title, lines, first=(i == 0))
        add_body(doc, body)
        weight += record_weight(title, lines, body)
    path = os.path.join(output_dir, f"{kind}_{doc_index:05d}.docx")
    doc.save(path)
    return weight / CHARS_PER_PAGE


def render_batch(batch: list[tuple[str, int, list, str]]) -> list[float]:
    return [render_doc(kind, index, parts, out_dir) for kind, index, parts, out_dir in batch]


def load_news(input_dir: Path) -> list[tuple[str, list[str], str]]:
    source = input_dir / "人民日报2023.json"
    if not source.exists():
        print(f"[skip] 找不到 {source}")
        return []
    parts_list: list[tuple[str, list[str], str]] = []
    with source.open("r", encoding="utf-8") as stream:
        for line in stream:
            line = line.strip()
            if not line:
                continue
            try:
                record = json.loads(line)
            except json.JSONDecodeError:
                continue
            if not isinstance(record, dict):
                continue
            parts = news_parts(record)
            if parts is not None:
                parts_list.append(parts)
    print(f"人民日报：读取 {len(parts_list)} 条记录", flush=True)
    return parts_list


def iter_news_groups(news_parts_list: list, docs_needed: int, grouper: DocGrouper, seed: int):
    produced_docs = 0
    pass_index = 0
    while produced_docs < docs_needed:
        pass_index += 1
        order = list(news_parts_list)
        if pass_index > 1:
            random.Random(seed + pass_index).shuffle(order)
        for kind, index, parts, weight in grouper.iter_docs(order):
            if produced_docs >= docs_needed:
                return
            produced_docs += 1
            yield kind, produced_docs, parts, weight
        print(f"  人民日报第 {pass_index} 轮分组完成，累计 {produced_docs} 份文档", flush=True)


def load_journal(input_dir: Path, files: int) -> list[tuple[str, list[str], str]]:
    journal_files = sorted(input_dir.glob("JournalArticle*.json"))
    if not journal_files:
        print("[skip] 找不到 JournalArticle*.json")
        return []
    parts_list: list[tuple[str, list[str], str]] = []
    for path in journal_files[:files] if files > 0 else journal_files:
        try:
            with path.open("r", encoding="utf-8") as stream:
                records = json.load(stream)
        except Exception as exc:  # noqa: BLE001
            print(f"[warn] 读取 {path.name} 失败：{exc}", file=sys.stderr)
            continue
        if not isinstance(records, list):
            continue
        for record in records:
            if not isinstance(record, dict):
                continue
            parts = journal_parts(record)
            if parts is not None:
                parts_list.append(parts)
        print(f"期刊：从 {path.name} 读取 {len(parts_list)} 条记录", flush=True)
    return parts_list


def main() -> int:
    parser = argparse.ArgumentParser(description="把本地 JSON 语料聚合转换为大量 .docx（每份约 5–10 页）")
    parser.add_argument("--input", required=True, help="语料目录（本地，不入库）")
    parser.add_argument("--output", required=True, help="输出目录（本地，不入库）")
    parser.add_argument("--news-docs", type=int, default=300, help="生成多少份人民日报聚合文档（0=不生成）")
    parser.add_argument("--journal-docs", type=int, default=300, help="生成多少份期刊聚合文档（0=不生成）")
    parser.add_argument("--journal-files", type=int, default=1, help="最多读取多少个 JournalArticle 文件（每个文件很大）")
    parser.add_argument("--target-pages", type=float, default=DEFAULT_TARGET_PAGES)
    parser.add_argument("--max-pages", type=float, default=DEFAULT_MAX_PAGES)
    parser.add_argument("--workers", type=int, default=min(16, os.cpu_count() or 4), help="并行渲染进程数")
    parser.add_argument("--seed", type=int, default=20261218)
    parser.add_argument("--news-only", action="store_true")
    parser.add_argument("--journal-only", action="store_true")
    args = parser.parse_args()

    input_dir = Path(args.input).resolve()
    output_dir = Path(args.output).resolve()
    if not input_dir.exists():
        print(f"输入目录不存在：{input_dir}", file=sys.stderr)
        return 2
    output_dir.mkdir(parents=True, exist_ok=True)

    started = time.time()
    pending = set()
    max_pending = max(1, args.workers) * 3
    page_estimates: list[float] = []
    completed = 0

    def submit_batches(jobs, pool):
        nonlocal completed
        batch = []
        for kind, index, parts, _weight in jobs:
            batch.append((kind, index, parts, str(output_dir / kind)))
            if len(batch) >= 64:
                pending.add(pool.submit(render_batch, batch))
                batch = []
                while len(pending) >= max_pending:
                    done, pending_now = wait(pending, return_when=FIRST_COMPLETED)
                    pending.clear()
                    pending.update(pending_now)
                    for future in done:
                        page_estimates.extend(future.result())
                        completed += len(done)
            if len(pending) >= max_pending:
                done, pending_now = wait(pending, return_when=FIRST_COMPLETED)
                pending.clear()
                pending.update(pending_now)
                for future in done:
                    page_estimates.extend(future.result())
        if batch:
            pending.add(pool.submit(render_batch, batch))

    with ProcessPoolExecutor(max_workers=args.workers) as pool:
        if not args.journal_only and args.news_docs > 0:
            (output_dir / "news").mkdir(parents=True, exist_ok=True)
            news_list = load_news(input_dir)
            if news_list:
                grouper = DocGrouper(args.target_pages, args.max_pages, "news")
                submit_batches(iter_news_groups(news_list, args.news_docs, grouper, args.seed), pool)
                print(f"人民日报：已提交 {args.news_docs} 份文档的渲染任务", flush=True)
        if not args.news_only and args.journal_docs > 0:
            (output_dir / "journal").mkdir(parents=True, exist_ok=True)
            journal_list = load_journal(input_dir, args.journal_files)
            if journal_list:
                grouper = DocGrouper(args.target_pages, args.max_pages, "journal")
                jobs = []
                count = 0
                for kind, index, parts, _weight in grouper.iter_docs(journal_list):
                    if count >= args.journal_docs:
                        break
                    count += 1
                    jobs.append((kind, count, parts, None))
                    if len(jobs) >= 256:
                        submit_batches(jobs, pool)
                        jobs = []
                        print(f"  期刊已提交 {count} 份", flush=True)
                if jobs:
                    submit_batches(jobs, pool)
                print(f"期刊：已提交 {count} 份文档的渲染任务", flush=True)
        for future in list(pending):
            page_estimates.extend(future.result())

    total_files = sum(len(list((output_dir / kind).glob("*.docx"))) for kind in ("news", "journal"))
    print(f"完成：输出目录 {output_dir} 共 {total_files} 个 .docx，耗时 {time.time() - started:.1f}s")
    if page_estimates:
        print(f"估算页数：最小 {min(page_estimates):.1f}，中位 {sorted(page_estimates)[len(page_estimates)//2]:.1f}，"
              f"最大 {max(page_estimates):.1f}，平均 {sum(page_estimates)/len(page_estimates):.1f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
