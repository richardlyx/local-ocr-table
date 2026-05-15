#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import math
import re
import os
import shutil
import subprocess
import sys
from dataclasses import dataclass, asdict
from pathlib import Path
from statistics import median

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image


DEFAULT_HEADERS = [
    "子系统",
    "楼层/区域",
    "序号",
    "SKU名称",
    "接入方式",
    "型号",
    "产品简介/规格参数",
    "SKU编码/连接方式",
    "RRP（元）",
    "单位",
    "数量",
    "小计",
    "备注",
    "来源图片",
    "核对状态",
]

HEADER_ALIASES = {
    "序号": "序号",
    "sku名称": "SKU名称",
    "SKU名称": "SKU名称",
    "接入方式": "接入方式",
    "型号": "型号",
    "产品简介": "产品简介/规格参数",
    "规格参数": "产品简介/规格参数",
    "SKU编码": "SKU编码/连接方式",
    "连接方式": "SKU编码/连接方式",
    "RRP": "RRP（元）",
    "单价": "RRP（元）",
    "单位": "单位",
    "数量": "数量",
    "小计": "小计",
    "总价": "小计",
    "备注": "备注",
}

GENERIC_HEADER_ALIASES = {
    **HEADER_ALIASES,
    "项目名称": "项目名称",
    "合同金额": "合同金额",
    "客户状态": "客户状态",
    "收款金额": "收款金额",
    "提成点位": "提成点位",
    "提成金额": "提成金额",
    "品牌": "品牌",
    "品类": "品类",
    "总价": "总价",
}

SECTION_RE = re.compile(r"^(负?[一二三四五六七八九十\d]+楼|[一二三四五六七八九十\d]+层|负[一二三四五六七八九十\d]+层|负一层|负二层|一层|二层|三层|四层|五层)$")
ROW_NO_RE = re.compile(r"^\d{1,3}$")
MONEY_RE = re.compile(r"^¥?\s*\d+(?:\.\d{1,2})?$|^¥\s*0\.00$")


@dataclass
class OCRToken:
    image: str
    text: str
    confidence: float
    x: float
    y: float
    width: float
    height: float

    @property
    def cx(self) -> float:
        return self.x + self.width / 2

    @property
    def cy_top(self) -> float:
        return 1 - (self.y + self.height / 2)


@dataclass
class OCRLine:
    image: str
    text: str
    min_confidence: float
    avg_confidence: float
    x: float
    y: float
    width: float
    height: float
    tokens: list[OCRToken]


def run(cmd: list[str], cwd: Path | None = None, env: dict[str, str] | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, cwd=cwd, env=env, text=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)


def _find_bundled_binary() -> Path | None:
    """Find pre-compiled swift_vision_ocr binary in bundled .app or development layout."""
    candidates = []

    # 1. PyInstaller: .app/Contents/Resources/server/_internal/../../bin/
    if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
        meipass = Path(sys._MEIPASS)
        candidates.append(meipass.parent.parent / "bin" / "swift_vision_ocr")

    # 2. Development layout: scripts/../../bin/
    candidates.append(Path(__file__).resolve().parent.parent.parent / "bin" / "swift_vision_ocr")

    for p in candidates:
        if p.exists() and p.is_file():
            return p
    return None


def compile_swift_ocr(script_path: Path, bin_path: Path) -> Path:
    # First, check for a pre-compiled binary bundled with the app
    # This avoids requiring swiftc / Xcode CLI Tools on end-user machines
    bundled_bin = _find_bundled_binary()
    if bundled_bin:
        try:
            import stat
            bundled_bin.chmod(bundled_bin.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
        except OSError:
            pass
        return bundled_bin

    if bin_path.exists() and bin_path.stat().st_mtime >= script_path.stat().st_mtime:
        return bin_path
    bin_path.parent.mkdir(parents=True, exist_ok=True)
    cache_dir = bin_path.parent / "swift_module_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    env = os.environ.copy()
    env["CLANG_MODULE_CACHE_PATH"] = str(cache_dir)
    compiler = shutil.which("xcrun")
    cmd = [compiler, "swiftc", str(script_path), "-o", str(bin_path)] if compiler else ["swiftc", str(script_path), "-o", str(bin_path)]
    result = run(cmd, env=env)
    if result.returncode != 0:
        raise RuntimeError(f"Swift OCR 编译失败:\n{result.stderr}")
    return bin_path


def ocr_with_swift(images: list[Path], script_dir: Path) -> list[OCRToken]:
    script_path = script_dir / "swift_vision_ocr.swift"
    runtime_root = Path(os.environ.get("LOCAL_OCR_RUNTIME_DIR", script_dir.parent)).expanduser()
    bin_path = runtime_root / "bin" / "swift_vision_ocr"
    exe = compile_swift_ocr(script_path, bin_path)
    normalized = normalize_images_for_ocr(images, runtime_root / "tmp" / "normalized")
    result = run([str(exe), *[str(p) for p in normalized]])
    if result.returncode != 0:
        raise RuntimeError(f"Vision OCR 执行失败:\n{result.stderr}")

    tokens: list[OCRToken] = []
    for line in result.stdout.splitlines():
        if not line.strip():
            continue
        item = json.loads(line)
        tokens.append(OCRToken(**item))
    return tokens


def normalize_images_for_ocr(images: list[Path], output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    normalized: list[Path] = []
    for index, image_path in enumerate(images, start=1):
        out = output_dir / f"{index:03d}_{image_path.stem}.png"
        with Image.open(image_path) as img:
            # macOS Vision is pickier than Preview; strip unusual profiles/alpha/palette modes.
            rgb = img.convert("RGB")
            rgb.save(out, "PNG", optimize=False)
        normalized.append(out)
    return normalized


def ocr_with_tesseract(images: list[Path]) -> list[OCRToken]:
    if not shutil.which("tesseract"):
        raise RuntimeError("未找到 tesseract")
    tokens: list[OCRToken] = []
    for image in images:
        result = run(["tesseract", str(image), "stdout", "-l", "chi_sim+eng", "tsv"])
        if result.returncode != 0:
            raise RuntimeError(f"tesseract OCR 失败: {image}\n{result.stderr}")
        rows = result.stdout.splitlines()
        if len(rows) < 2:
            continue
        header = rows[0].split("\t")
        index = {name: idx for idx, name in enumerate(header)}
        # Tesseract TSV uses pixel positions. Normalize by max observed right/bottom.
        parsed = []
        max_right = 1
        max_bottom = 1
        for raw in rows[1:]:
            cols = raw.split("\t")
            if len(cols) <= max(index.values()):
                continue
            text = cols[index["text"]].strip()
            if not text:
                continue
            left = int(cols[index["left"]])
            top = int(cols[index["top"]])
            width = int(cols[index["width"]])
            height = int(cols[index["height"]])
            conf = float(cols[index["conf"]]) / 100 if cols[index["conf"]] != "-1" else 0
            parsed.append((text, conf, left, top, width, height))
            max_right = max(max_right, left + width)
            max_bottom = max(max_bottom, top + height)
        for text, conf, left, top, width, height in parsed:
            tokens.append(
                OCRToken(
                    image=image.name,
                    text=text,
                    confidence=conf,
                    x=left / max_right,
                    y=1 - ((top + height) / max_bottom),
                    width=width / max_right,
                    height=height / max_bottom,
                )
            )
    return tokens


def group_lines(tokens: list[OCRToken]) -> list[OCRLine]:
    lines: list[OCRLine] = []
    by_image: dict[str, list[OCRToken]] = {}
    for token in tokens:
        by_image.setdefault(token.image, []).append(token)

    for image, image_tokens in by_image.items():
        sorted_tokens = sorted(image_tokens, key=lambda t: (t.cy_top, t.x))
        heights = [t.height for t in sorted_tokens if t.height > 0]
        tolerance = max(0.009, (median(heights) if heights else 0.012) * 0.8)
        buckets: list[list[OCRToken]] = []
        for token in sorted_tokens:
            placed = False
            for bucket in buckets:
                bucket_y = median([t.cy_top for t in bucket])
                if abs(token.cy_top - bucket_y) <= tolerance:
                    bucket.append(token)
                    placed = True
                    break
            if not placed:
                buckets.append([token])

        for bucket in buckets:
            bucket.sort(key=lambda t: t.x)
            text = " ".join(t.text for t in bucket).strip()
            if not text:
                continue
            xs = [t.x for t in bucket]
            ys = [t.cy_top for t in bucket]
            rights = [t.x + t.width for t in bucket]
            heights = [t.height for t in bucket]
            confs = [t.confidence for t in bucket]
            lines.append(
                OCRLine(
                    image=image,
                    text=text,
                    min_confidence=min(confs),
                    avg_confidence=sum(confs) / len(confs),
                    x=min(xs),
                    y=sum(ys) / len(ys),
                    width=max(rights) - min(xs),
                    height=max(heights),
                    tokens=bucket,
                )
            )
    return sorted(lines, key=lambda l: (l.image, l.y, l.x))


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def detect_system_name(lines: list[OCRLine], image: str) -> str:
    image_lines = [l for l in lines if l.image == image]
    if not image_lines:
        return Path(image).stem
    candidates = [l for l in image_lines[:8] if l.width > 0.15 and len(l.text) <= 30]
    if candidates:
        return normalize_text(max(candidates, key=lambda l: (l.avg_confidence, -l.y)).text)
    return Path(image).stem


def header_positions(lines: list[OCRLine], image: str) -> dict[str, float]:
    positions: dict[str, float] = {}
    for line in [l for l in lines if l.image == image][:25]:
        for token in line.tokens:
            clean = token.text.replace(" ", "")
            for alias, header in HEADER_ALIASES.items():
                if alias in clean and header not in positions:
                    positions[header] = token.cx
    return positions


def generic_header_positions(lines: list[OCRLine], image: str) -> tuple[dict[str, float], float | None]:
    found: dict[str, tuple[float, float]] = {}
    image_lines = [l for l in lines if l.image == image]
    for line in image_lines[:35]:
        for token in line.tokens:
            clean = token.text.replace(" ", "")
            for alias, header in GENERIC_HEADER_ALIASES.items():
                if alias in clean and header not in found:
                    found[header] = (token.cx, line.y)
    if len(found) < 2:
        # Fallback: use the first line with many short tokens as a header row.
        for line in image_lines[:20]:
            short_tokens = [t for t in line.tokens if 1 <= len(t.text.strip()) <= 12]
            if len(short_tokens) >= 3:
                found = {t.text.strip(): (t.cx, line.y) for t in short_tokens}
                break
    if not found:
        return {}, None
    header_y = median([y for _, y in found.values()])
    return {header: x for header, (x, _) in sorted(found.items(), key=lambda item: item[1][0])}, header_y


def column_for_token(token: OCRToken, positions: dict[str, float]) -> str | None:
    if not positions:
        return None
    ordered = sorted(positions.items(), key=lambda item: item[1])
    best_header, best_dist = None, math.inf
    for header, x in ordered:
        dist = abs(token.cx - x)
        if dist < best_dist:
            best_header, best_dist = header, dist
    # Avoid assigning centered title/section text to an arbitrary data column.
    if best_dist > 0.13 and token.width > 0.25:
        return None
    return best_header


def is_section_line(text: str) -> bool:
    clean = text.replace(" ", "")
    if SECTION_RE.match(clean):
        return True
    return bool(re.fullmatch(r"负?[一二三四五六七八九十\d]+楼", clean))


def is_header_line(text: str) -> bool:
    clean = text.replace(" ", "")
    hits = sum(1 for alias in HEADER_ALIASES if alias in clean)
    return hits >= 3


def starts_record(line: OCRLine, positions: dict[str, float]) -> bool:
    if is_header_line(line.text) or is_section_line(line.text):
        return False
    if re.match(r"^\s*\d{1,3}\b", line.text):
        return True
    left_tokens = sorted(line.tokens, key=lambda t: t.x)[:2]
    for token in left_tokens:
        if ROW_NO_RE.match(token.text.strip()):
            if not positions or token.cx < 0.12 or abs(token.cx - positions.get("序号", token.cx)) < 0.08:
                return True
    return False


def assign_line_to_record(record: dict[str, object], line: OCRLine, positions: dict[str, float]) -> None:
    field_values: dict[str, list[str]] = record.setdefault("_field_values", {})  # type: ignore[assignment]
    field_confs: dict[str, list[float]] = record.setdefault("_field_confs", {})  # type: ignore[assignment]

    if positions:
        for token in line.tokens:
            header = column_for_token(token, positions)
            if not header or header == "序号":
                continue
            field_values.setdefault(header, []).append(token.text)
            field_confs.setdefault(header, []).append(token.confidence)
    else:
        field_values.setdefault("产品简介/规格参数", []).append(line.text)
        field_confs.setdefault("产品简介/规格参数", []).append(line.avg_confidence)

    record.setdefault("_line_texts", []).append(line.text)
    record.setdefault("_confs", []).append(line.min_confidence)


def finalize_record(record: dict[str, object]) -> dict[str, object]:
    field_values: dict[str, list[str]] = record.pop("_field_values", {})  # type: ignore[assignment]
    field_confs: dict[str, list[float]] = record.pop("_field_confs", {})  # type: ignore[assignment]
    line_texts: list[str] = record.pop("_line_texts", [])  # type: ignore[assignment]
    confs: list[float] = record.pop("_confs", [])  # type: ignore[assignment]

    for field, values in field_values.items():
        text = normalize_text(" ".join(values))
        if field == "数量":
            nums = re.findall(r"\d+", text)
            record[field] = int(nums[-1]) if nums else text
        elif field == "小计":
            money = MONEY_RE.search(text)
            record[field] = money.group(0).replace(" ", "") if money else text
        else:
            record[field] = text

    if not record.get("SKU名称") and line_texts:
        record["产品简介/规格参数"] = normalize_text(" ".join(line_texts))

    min_conf = min(confs) if confs else 1.0
    short_or_missing = any(not record.get(key) for key in ("SKU名称", "单位", "数量"))
    if min_conf < 0.55:
        record["核对状态"] = "低置信度待核对"
    elif short_or_missing:
        record["核对状态"] = "字段缺失待核对"
    else:
        record["核对状态"] = "清晰识别"
    return record


def build_structured_rows(lines: list[OCRLine]) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    images = []
    for line in lines:
        if line.image not in images:
            images.append(line.image)

    for image in images:
        system = detect_system_name(lines, image)
        positions = header_positions(lines, image)
        current_area = ""
        current: dict[str, object] | None = None

        for line in [l for l in lines if l.image == image]:
            text = normalize_text(line.text)
            if not text:
                continue
            if is_header_line(text):
                continue
            if is_section_line(text):
                if current:
                    rows.append(finalize_record(current))
                    current = None
                current_area = text.replace(" ", "")
                continue
            if starts_record(line, positions):
                if current:
                    rows.append(finalize_record(current))
                no_token = sorted(line.tokens, key=lambda t: t.x)[0]
                no_match = re.match(r"^\s*(\d{1,3})\b", line.text)
                no_value = int(no_match.group(1)) if no_match else (int(no_token.text) if no_token.text.isdigit() else no_token.text)
                current = {
                    "子系统": system,
                    "楼层/区域": current_area,
                    "序号": no_value,
                    "来源图片": image,
                    "RRP（元）": "",
                    "小计": "",
                }
                assign_line_to_record(current, line, positions)
                continue
            if current:
                assign_line_to_record(current, line, positions)

        if current:
            rows.append(finalize_record(current))

    return rows


def assign_tokens_to_headers(tokens: list[OCRToken], headers: dict[str, float]) -> dict[str, list[OCRToken]]:
    assigned: dict[str, list[OCRToken]] = {header: [] for header in headers}
    ordered = sorted(headers.items(), key=lambda item: item[1])
    for token in tokens:
        # Skip obvious row-number tokens unless the source has a sequence header.
        best_header = min(ordered, key=lambda item: abs(item[1] - token.cx))[0]
        assigned.setdefault(best_header, []).append(token)
    return assigned


def build_generic_table(lines: list[OCRLine]) -> tuple[list[str], list[dict[str, object]], list[dict[str, object]]]:
    images = []
    for line in lines:
        if line.image not in images:
            images.append(line.image)

    all_headers: list[str] = []
    output_rows: list[dict[str, object]] = []
    audit_rows: list[dict[str, object]] = []

    for image in images:
        positions, header_y = generic_header_positions(lines, image)
        if not positions or header_y is None:
            continue
        headers = list(positions.keys())
        if "提成点位" in headers and "提成金额" not in headers:
            idx = headers.index("提成点位") + 1
            headers.insert(idx, "提成金额")
            sorted_positions = sorted(positions.values())
            right_gap = 0.08
            if len(sorted_positions) >= 2:
                gaps = [b - a for a, b in zip(sorted_positions, sorted_positions[1:]) if b - a > 0.02]
                if gaps:
                    right_gap = median(gaps)
            positions["提成金额"] = min(0.98, positions["提成点位"] + right_gap)
        for header in headers:
            if header not in all_headers:
                all_headers.append(header)

        for line in [l for l in lines if l.image == image]:
            text = normalize_text(line.text)
            clean = text.replace(" ", "")
            if not text:
                continue
            if line.y <= header_y + 0.035:
                continue
            if is_header_line(text):
                continue
            if clean in {"合计", "总合计"} or clean.startswith("合计") or clean.startswith("总合计"):
                row = {header: "" for header in headers}
                total_match = re.match(r"^(总?合计)\s*([+-]?\d+(?:\.\d+)?)?", text)
                total_label = total_match.group(1) if total_match else text
                total_amount = total_match.group(2) if total_match and total_match.group(2) else ""
                row[headers[0]] = total_label
                total_target = "提成金额" if "提成金额" in headers else headers[-1]
                if total_amount:
                    row[total_target] = total_amount
                status = "清晰识别" if line.min_confidence >= 0.55 else "低置信度待核对"
                row["_source_image"] = image
                row["_status"] = status
                row["_confidence"] = line.min_confidence
                output_rows.append(row)
                continue
            # Ignore isolated owner/person-name fragments that Vision sometimes emits away from data rows.
            if len(line.tokens) == 1 and line.width < 0.05 and not re.search(r"\d", text):
                continue

            assigned = assign_tokens_to_headers(line.tokens, positions)
            non_empty = {header: toks for header, toks in assigned.items() if toks}
            if len(non_empty) < 2 and not re.match(r"^\s*\d{1,3}\b", text):
                continue

            row: dict[str, object] = {header: "" for header in headers}
            for header, toks in non_empty.items():
                toks = sorted(toks, key=lambda t: t.x)
                if header == "提成点位" and "提成金额" in row and len(toks) >= 2:
                    percent_tokens = [t for t in toks if "%" in t.text]
                    amount_tokens = [t for t in toks if "%" not in t.text]
                    row["提成点位"] = normalize_text(" ".join(t.text for t in percent_tokens)) or toks[0].text
                    row["提成金额"] = normalize_text(" ".join(t.text for t in amount_tokens)) or normalize_text(" ".join(t.text for t in toks[1:]))
                else:
                    row[header] = normalize_text(" ".join(t.text for t in toks))
            row["_source_image"] = image
            row["_status"] = "清晰识别" if line.min_confidence >= 0.55 else "低置信度待核对"
            row["_confidence"] = line.min_confidence
            output_rows.append(row)

    final_headers = all_headers
    normalized_rows = []
    for idx, row in enumerate(output_rows, start=1):
        normalized = {header: row.get(header, "") for header in final_headers}
        normalized_rows.append(normalized)
        audit_rows.append({
            "行号": idx,
            "来源图片": row.get("_source_image", ""),
            "核对状态": row.get("_status", ""),
            "最低置信度": round(float(row.get("_confidence", 0) or 0), 3),
            "原始行文本": normalize_text(" ".join(str(row.get(h, "")) for h in final_headers if row.get(h, ""))),
        })
    return final_headers, normalized_rows, audit_rows


def write_layout_sheet(wb: Workbook, lines: list[OCRLine]) -> None:
    ws = wb.create_sheet("OCR版式复原", 0)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill = PatternFill("solid", fgColor="FFF2CC")
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    if not lines:
        ws["A1"] = "无 OCR 内容"
        return

    by_image: dict[str, list[OCRLine]] = {}
    for line in lines:
        by_image.setdefault(line.image, []).append(line)

    out_row = 1
    col_count = 18
    for col in range(1, col_count + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13

    for image, image_lines in by_image.items():
        ws.cell(out_row, 1, image)
        ws.merge_cells(start_row=out_row, start_column=1, end_row=out_row, end_column=col_count)
        ws.cell(out_row, 1).fill = header_fill
        ws.cell(out_row, 1).font = Font(name="Arial", bold=True, size=11)
        out_row += 1

        sorted_lines = sorted(image_lines, key=lambda line: line.y)
        y_values: list[float] = []
        for line in sorted_lines:
            if not y_values or abs(line.y - y_values[-1]) > 0.018:
                y_values.append(line.y)

        for y_index, y in enumerate(y_values, start=out_row):
            row_lines = [line for line in sorted_lines if abs(line.y - y) <= 0.018]
            for line in row_lines:
                start_col = max(1, min(col_count, int(line.x * col_count) + 1))
                span = max(1, min(col_count - start_col + 1, int(max(line.width * col_count, 1))))
                end_col = start_col + span - 1
                cell = ws.cell(y_index, start_col)
                cell.value = line.text
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.font = Font(name="Arial", size=10)
                cell.fill = fill if line.min_confidence < 0.55 else PatternFill(fill_type=None)
                if span > 1:
                    ws.merge_cells(start_row=y_index, start_column=start_col, end_row=y_index, end_column=end_col)
                for col in range(start_col, end_col + 1):
                    ws.cell(y_index, col).border = border
            ws.row_dimensions[y_index].height = 48
        out_row += len(y_values) + 2


def style_table(ws, headers: list[str], uncertain_col: str | None = None) -> None:
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="A6A6A6")
    uncertain_fill = PatternFill("solid", fgColor="FFF2CC")

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.font = Font(name="Arial", size=10)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(name="Arial", bold=True, size=10)

    if uncertain_col and uncertain_col in headers:
        status_idx = headers.index(uncertain_col) + 1
        for row_idx in range(2, ws.max_row + 1):
            if ws.cell(row_idx, status_idx).value != "清晰识别":
                for col_idx in range(1, ws.max_column + 1):
                    ws.cell(row_idx, col_idx).fill = uncertain_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    for col_idx, header in enumerate(headers, start=1):
        width = min(max(len(header) * 2 + 4, 10), 22)
        if header in {"SKU名称", "产品简介/规格参数"}:
            width = 44 if header == "SKU名称" else 70
        if header in {"text", "原始行文本", "备注"}:
            width = 60
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 42
        first_value = ws.cell(row_idx, 1).value
        if first_value in {"合计", "总合计"}:
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row_idx, col_idx)
                cell.fill = PatternFill(fill_type=None)
                cell.font = Font(name="Arial", size=10, bold=False)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[row_idx].height = 46


def write_sheet(ws, headers: list[str], rows: list[dict[str, object]], uncertain_col: str | None = None) -> None:
    ws.append(headers)
    for row in rows:
        ws.append([row.get(header, "") for header in headers])
    style_table(ws, headers, uncertain_col)


def export_excel(tokens: list[OCRToken], lines: list[OCRLine], structured: list[dict[str, object]], output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    write_layout_sheet(wb, lines)

    generic_headers, generic_rows, audit_rows = build_generic_table(lines)
    if generic_rows and (not structured or len(generic_rows) > len(structured)):
        ws = wb.create_sheet("结构化表格")
        write_sheet(ws, generic_headers, generic_rows)
    else:
        ws = wb.create_sheet("结构化表格")
        write_sheet(ws, DEFAULT_HEADERS, structured, "核对状态")

    if generic_rows:
        write_sheet(wb.create_sheet("按原表头解析"), generic_headers, generic_rows)
    if audit_rows:
        write_sheet(wb.create_sheet("核对信息"), ["行号", "来源图片", "核对状态", "最低置信度", "原始行文本"], audit_rows, "核对状态")

    raw_headers = ["image", "text", "confidence", "x", "y", "width", "height"]
    raw_rows = [asdict(token) for token in tokens]
    write_sheet(wb.create_sheet("OCR原始结果"), raw_headers, raw_rows)

    line_headers = ["来源图片", "原始行文本", "最低置信度", "平均置信度", "x", "y", "width", "height"]
    line_rows = [
        {
            "来源图片": line.image,
            "原始行文本": line.text,
            "最低置信度": round(line.min_confidence, 3),
            "平均置信度": round(line.avg_confidence, 3),
            "x": round(line.x, 4),
            "y": round(line.y, 4),
            "width": round(line.width, 4),
            "height": round(line.height, 4),
        }
        for line in lines
    ]
    write_sheet(wb.create_sheet("按行分段"), line_headers, line_rows)

    note_headers = ["说明项", "内容"]
    note_rows = [
        {"说明项": "执行方式", "内容": "完全本地执行：macOS Vision 或本机 tesseract OCR + Python 清洗 + openpyxl 生成 Excel。"},
        {"说明项": "核对状态", "内容": "低置信度、字段缺失、图片模糊等会标注为待核对，不自动臆造。"},
        {"说明项": "结构化策略", "内容": "基于 OCR 坐标进行分行、表头列位识别、楼层/区域识别、记录起始识别，再按列合并字段。"},
        {"说明项": "版式复原", "内容": "OCR版式复原页按文本坐标近似还原原图空间位置；结构化表格页只保留原表头字段，来源和置信度移至核对信息页。"},
    ]
    write_sheet(wb.create_sheet("说明"), note_headers, note_rows)
    wb.save(output)


def verify(output: Path) -> None:
    wb = load_workbook(output, data_only=True)
    for ws in wb.worksheets:
        print(f"{ws.title}: rows={ws.max_row - 1}, cols={ws.max_column}")


def main() -> int:
    parser = argparse.ArgumentParser(description="本地 OCR 图片表格并生成 Excel")
    parser.add_argument("images", nargs="+", help="图片路径，支持 png/jpg/jpeg")
    parser.add_argument("-o", "--output", default="outputs/local_ocr_table/本地OCR表格整理.xlsx", help="输出 xlsx 路径")
    parser.add_argument("--engine", choices=["auto", "vision", "tesseract"], default="auto", help="OCR 引擎")
    args = parser.parse_args()

    images = [Path(p).expanduser().resolve() for p in args.images]
    missing = [str(p) for p in images if not p.exists()]
    if missing:
        raise FileNotFoundError("图片不存在: " + ", ".join(missing))

    script_dir = Path(__file__).resolve().parent
    if args.engine == "tesseract":
        tokens = ocr_with_tesseract(images)
    elif args.engine == "vision":
        tokens = ocr_with_swift(images, script_dir)
    else:
        try:
            tokens = ocr_with_swift(images, script_dir)
        except Exception as vision_error:
            if shutil.which("tesseract"):
                print(f"Vision OCR 不可用，改用 tesseract: {vision_error}", file=sys.stderr)
                tokens = ocr_with_tesseract(images)
            else:
                raise RuntimeError(f"没有可用 OCR 引擎。Vision 错误: {vision_error}; tesseract 未安装。")

    lines = group_lines(tokens)
    structured = build_structured_rows(lines)
    output = Path(args.output).expanduser().resolve()
    export_excel(tokens, lines, structured, output)
    verify(output)
    print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
