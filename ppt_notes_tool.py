"""
Export and import PowerPoint speaker notes on Windows.

This tool reads and writes the notes text inside a .pptx file without changing
slide content. It uses only the Python standard library.

Text format:

===== Slide 1 =====
Speaker notes for slide 1.

Second paragraph.

===== Slide 2 =====
Speaker notes for slide 2.

Usage:
  python ppt_notes_tool.py export
  python ppt_notes_tool.py export input.pptx
  python ppt_notes_tool.py import
  python ppt_notes_tool.py import notes.txt input.pptx output.pptx
"""

from __future__ import annotations

import argparse
from copy import deepcopy
from pathlib import Path
import re
import sys
import zipfile
import xml.etree.ElementTree as ET


NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

for _prefix, _uri in NS.items():
    if _prefix != "rel":
        ET.register_namespace(_prefix, _uri)


SLIDE_HEADER_RE = re.compile(r"^={5}\s*Slide\s+(\d+)\s*={5}\s*$", re.IGNORECASE)


def log(message: str) -> None:
    print(f"[PPT备注工具] {message}")


def script_dir() -> Path:
    return Path(__file__).resolve().parent


def unique_file(directory: Path, pattern: str, label: str, exclude_names: set[str] | None = None) -> Path:
    exclude_names = {name.lower() for name in (exclude_names or set())}
    matches = sorted(p for p in directory.glob(pattern) if p.is_file() and p.name.lower() not in exclude_names)
    if not matches:
        raise ValueError(f"未在目录中找到{label}：{directory}")
    if len(matches) > 1:
        names = "\n".join(f"  - {p.name}" for p in matches)
        raise ValueError(f"目录中存在多个{label}，请手动输入完整路径：\n{names}")
    return matches[0]


def prompt_path(prompt: str) -> str:
    return input(prompt).strip().strip('"')


def pause_if_needed(enabled: bool) -> None:
    if enabled:
        input("\n按回车键退出...")


def read_part_rels(pptx: zipfile.ZipFile, part_path: str) -> dict[str, tuple[str, str]]:
    folder, base = part_path.rsplit("/", 1)
    rels_path = f"{folder}/_rels/{base}.rels"
    if rels_path not in pptx.namelist():
        return {}

    root = ET.fromstring(pptx.read(rels_path))
    rels: dict[str, tuple[str, str]] = {}
    for rel in root.findall("rel:Relationship", NS):
        rels[rel.attrib["Id"]] = (rel.attrib.get("Type", ""), rel.attrib["Target"])
    return rels


def normalize_target(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")

    raw = (str(Path(base_part).parent / target)).replace("\\", "/")
    parts: list[str] = []
    for part in raw.split("/"):
        if part == "..":
            if parts:
                parts.pop()
        elif part != ".":
            parts.append(part)
    return "/".join(parts)


def ordered_slide_paths(pptx: zipfile.ZipFile) -> list[str]:
    presentation = ET.fromstring(pptx.read("ppt/presentation.xml"))
    presentation_rels = read_part_rels(pptx, "ppt/presentation.xml")

    paths: list[str] = []
    for slide_id in presentation.findall(".//p:sldIdLst/p:sldId", NS):
        rel_id = slide_id.attrib[f"{{{NS['r']}}}id"]
        target = presentation_rels[rel_id][1]
        paths.append(normalize_target("ppt/presentation.xml", target))
    return paths


def notes_path_for_slide(pptx: zipfile.ZipFile, slide_path: str) -> str | None:
    for _rel_id, (rel_type, target) in read_part_rels(pptx, slide_path).items():
        if rel_type.endswith("/notesSlide") or "notesSlides/notesSlide" in target:
            return normalize_target(slide_path, target)
    return None


def notes_body(root: ET.Element) -> ET.Element | None:
    for shape in root.findall(".//p:sp", NS):
        placeholder = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if placeholder is not None and placeholder.attrib.get("type") == "body":
            return shape.find("./p:txBody", NS)
    return None


def extract_body_paragraphs(note_xml: bytes) -> list[str]:
    root = ET.fromstring(note_xml)
    body = notes_body(root)
    if body is None:
        return []

    paragraphs: list[str] = []
    for para in body.findall("a:p", NS):
        text = "".join(node.text or "" for node in para.findall(".//a:t", NS)).strip()
        if text:
            paragraphs.append(text)
    return paragraphs


def export_notes(pptx_path: Path, txt_path: Path) -> None:
    sections: list[str] = []
    log(f"正在读取PPT：{pptx_path}")
    with zipfile.ZipFile(pptx_path, "r") as pptx:
        slide_paths = ordered_slide_paths(pptx)
        log(f"共检测到 {len(slide_paths)} 张PPT，开始导出备注。")
        for index, slide_path in enumerate(slide_paths, 1):
            note_path = notes_path_for_slide(pptx, slide_path)
            paragraphs = extract_body_paragraphs(pptx.read(note_path)) if note_path else []
            body = "\n\n".join(paragraphs).strip()
            sections.append(f"===== Slide {index} =====\n{body}".rstrip())
            log(f"已导出第 {index} 页备注，共 {len(paragraphs)} 段。")

    txt_path.parent.mkdir(parents=True, exist_ok=True)
    txt_path.write_text("\n\n".join(sections) + "\n", encoding="utf-8")
    log(f"导出完成：{txt_path}")


def parse_notes_txt(txt_path: Path) -> dict[int, list[str]]:
    log(f"正在读取备注TXT：{txt_path}")
    lines = txt_path.read_text(encoding="utf-8-sig").splitlines()
    notes: dict[int, list[str]] = {}
    current_slide: int | None = None
    buffer: list[str] = []

    def flush() -> None:
        nonlocal buffer, current_slide
        if current_slide is None:
            return
        raw = "\n".join(buffer).strip()
        paragraphs = [part.strip() for part in re.split(r"\n\s*\n", raw) if part.strip()]
        notes[current_slide] = paragraphs
        buffer = []

    for line in lines:
        match = SLIDE_HEADER_RE.match(line.strip())
        if match:
            flush()
            current_slide = int(match.group(1))
            if current_slide in notes:
                raise ValueError(f"Duplicate section for Slide {current_slide}.")
            buffer = []
        else:
            if current_slide is None and line.strip():
                raise ValueError("Text found before the first '===== Slide N =====' header.")
            buffer.append(line)
    flush()

    if not notes:
        raise ValueError("No slide sections found. Expected headers like '===== Slide 1 ====='.")
    log(f"TXT中共识别到 {len(notes)} 个页面备注区块。")
    return notes


def make_text_paragraph(text: str, template_para: ET.Element | None) -> ET.Element:
    if template_para is not None:
        para = deepcopy(template_para)
        for child in list(para):
            para.remove(child)
        p_pr = template_para.find("a:pPr", NS)
        if p_pr is not None:
            para.append(deepcopy(p_pr))
    else:
        para = ET.Element(f"{{{NS['a']}}}p")

    run = ET.SubElement(para, f"{{{NS['a']}}}r")
    r_pr = ET.SubElement(run, f"{{{NS['a']}}}rPr")
    r_pr.set("lang", "en-US")
    t = ET.SubElement(run, f"{{{NS['a']}}}t")
    t.text = text
    return para


def update_note_xml(note_xml: bytes, paragraphs: list[str]) -> bytes:
    root = ET.fromstring(note_xml)
    body = notes_body(root)
    if body is None:
        raise ValueError("Could not find the speaker notes body placeholder.")

    body_pr = body.find("a:bodyPr", NS)
    lst_style = body.find("a:lstStyle", NS)
    existing = body.findall("a:p", NS)
    template = existing[0] if existing else None

    for child in list(body):
        body.remove(child)
    if body_pr is not None:
        body.append(deepcopy(body_pr))
    if lst_style is not None:
        body.append(deepcopy(lst_style))
    for paragraph in paragraphs:
        body.append(make_text_paragraph(paragraph, template))
    if not paragraphs:
        body.append(make_text_paragraph("", template))

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def import_notes(input_pptx: Path, txt_path: Path, output_pptx: Path) -> None:
    notes_by_slide = parse_notes_txt(txt_path)

    log(f"正在读取目标PPT：{input_pptx}")
    with zipfile.ZipFile(input_pptx, "r") as zin:
        slide_paths = ordered_slide_paths(zin)
        slide_count = len(slide_paths)
        log(f"目标PPT共 {slide_count} 页。")
        expected = set(range(1, slide_count + 1))
        actual = set(notes_by_slide)

        missing = sorted(expected - actual)
        extra = sorted(actual - expected)
        if missing or extra:
            raise ValueError(
                f"Slide count mismatch. Missing in txt: {missing or 'none'}; "
                f"extra in txt: {extra or 'none'}."
            )

        replacements: dict[str, bytes] = {}
        for index, slide_path in enumerate(slide_paths, 1):
            note_path = notes_path_for_slide(zin, slide_path)
            if note_path is None:
                raise ValueError(
                    f"Slide {index} has no notes part in the PPTX. "
                    "Open the deck in PowerPoint, add any note to that slide once, save it, and try again."
                )
            replacements[note_path] = update_note_xml(zin.read(note_path), notes_by_slide[index])
            log(f"已更新第 {index} 页备注，共 {len(notes_by_slide[index])} 段。")

        output_pptx.parent.mkdir(parents=True, exist_ok=True)
        log(f"正在写入新PPT：{output_pptx}")
        with zipfile.ZipFile(output_pptx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = replacements.get(item.filename)
                if data is None:
                    data = zin.read(item.filename)
                zout.writestr(item, data)
    log(f"导入完成：{output_pptx}")


def resolve_export_paths(pptx_arg: Path | None, txt_arg: Path | None) -> tuple[Path, Path]:
    if pptx_arg is None:
        raw = prompt_path("请输入需要导出备注的PPT完整路径；直接回车则使用当前脚本目录下唯一的PPT：")
        if raw:
            pptx_path = Path(raw)
        else:
            log("未输入PPT路径，开始查找当前脚本目录下唯一的PPT文件。")
            pptx_path = unique_file(script_dir(), "*.pptx", "PPT文件")
    else:
        pptx_path = pptx_arg

    if not pptx_path.exists():
        raise ValueError(f"PPT文件不存在：{pptx_path}")
    if pptx_path.suffix.lower() != ".pptx":
        raise ValueError(f"请输入.pptx文件：{pptx_path}")

    txt_path = txt_arg if txt_arg is not None else pptx_path.with_name(f"{pptx_path.stem}_备注.txt")
    return pptx_path, txt_path


def resolve_import_paths(
    pptx_arg: Path | None,
    txt_arg: Path | None,
    output_arg: Path | None,
) -> tuple[Path, Path, Path]:
    if txt_arg is None:
        raw = prompt_path("请输入备注TXT完整路径；直接回车则使用当前脚本目录下唯一的TXT：")
        if raw:
            txt_path = Path(raw)
        else:
            log("未输入TXT路径，开始查找当前脚本目录下唯一的TXT文件。")
            txt_path = unique_file(script_dir(), "*.txt", "TXT文件", exclude_names={"README.txt"})
    else:
        txt_path = txt_arg

    if pptx_arg is None:
        raw = prompt_path("请输入导入目标PPT完整路径；直接回车则使用当前脚本目录下唯一的PPT：")
        if raw:
            pptx_path = Path(raw)
        else:
            log("未输入PPT路径，开始查找当前脚本目录下唯一的PPT文件。")
            pptx_path = unique_file(script_dir(), "*.pptx", "PPT文件")
    else:
        pptx_path = pptx_arg

    if not txt_path.exists():
        raise ValueError(f"TXT文件不存在：{txt_path}")
    if not pptx_path.exists():
        raise ValueError(f"PPT文件不存在：{pptx_path}")
    if txt_path.suffix.lower() != ".txt":
        raise ValueError(f"请输入.txt文件：{txt_path}")
    if pptx_path.suffix.lower() != ".pptx":
        raise ValueError(f"请输入.pptx文件：{pptx_path}")

    output_pptx = output_arg
    if output_pptx is None:
        output_pptx = pptx_path.with_name(f"{pptx_path.stem}_备注已导入.pptx")
        log(f"未指定输出PPT，自动输出为：{output_pptx}")
    return pptx_path, txt_path, output_pptx


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Export PPTX speaker notes to txt, or import correctly formatted txt back into PPTX."
    )
    sub = parser.add_subparsers(dest="command", required=True)

    export_cmd = sub.add_parser("export", help="Export PPTX notes to txt.")
    export_cmd.add_argument("pptx", type=Path, nargs="?", help="Input .pptx file.")
    export_cmd.add_argument("txt", type=Path, nargs="?", help="Optional output .txt file.")

    import_cmd = sub.add_parser("import", help="Import txt notes into a PPTX copy.")
    import_cmd.add_argument("txt", type=Path, nargs="?", help="Input .txt file in exported format.")
    import_cmd.add_argument("pptx", type=Path, nargs="?", help="Input .pptx file.")
    import_cmd.add_argument("output_pptx", type=Path, nargs="?", help="Optional output .pptx file.")

    parser.add_argument("--pause", action="store_true", help="Wait for Enter before exiting.")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "export":
            pptx_path, txt_path = resolve_export_paths(args.pptx, args.txt)
            export_notes(pptx_path, txt_path)
        elif args.command == "import":
            pptx_path, txt_path, output_pptx = resolve_import_paths(args.pptx, args.txt, args.output_pptx)
            import_notes(pptx_path, txt_path, output_pptx)
        pause_if_needed(args.pause)
        return 0
    except Exception as exc:
        print(f"[PPT备注工具] 错误：{exc}", file=sys.stderr)
        pause_if_needed(args.pause)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
