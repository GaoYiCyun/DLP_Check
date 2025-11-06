# -*- coding: utf-8 -*-
"""Regex-based content scanner that exports structured match results to Excel."""

from __future__ import annotations

import argparse
import json
import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple, Any, Dict

import pandas as pd
import pdfplumber
from docx import Document


logger = logging.getLogger(__name__)
DEFAULT_ALLOWED_EXTENSIONS = {".txt", ".pdf", ".docx", ".xlsx", ".xls", ".csv"}


@dataclass
class Rule:
    name: str
    pattern: str
    category: str
    compiled: Optional[re.Pattern]
    compile_error: str = ""


@dataclass
class AppConfig:
    rules: Path
    target: Path
    output: Path
    extensions: List[str]
    log_level: str

# ==== 讀取規則（並嘗試編譯 regex，容錯） ====
def load_regex_rules(excel_path: Path) -> List[Rule]:
    """Load regex patterns and metadata from the provided Excel file."""
    df = pd.read_excel(excel_path, dtype=str)
    df.fillna("", inplace=True)

    # 檢查欄位
    if '規則名稱' not in df.columns or 'regex' not in df.columns:
        raise ValueError("規則 Excel 必須包含 '規則名稱' 與 'regex' 欄位")

    has_category = '分類' in df.columns

    rules: List[Rule] = []
    for _, row in df.iterrows():
        name = str(row['規則名稱']).strip()
        pattern = str(row['regex']).strip()
        category = str(row['分類']).strip() if has_category else ""
        compiled = None
        compile_error = ""
        if pattern:
            try:
                compiled = re.compile(pattern)
            except Exception as e:
                compiled = None
                compile_error = str(e)
        rules.append(
            Rule(
                name=name,
                pattern=pattern,
                category=category,
                compiled=compiled,
                compile_error=compile_error,
            )
        )
    return rules

# ==== 讀檔函數（返回 list of lines） ====
def read_file(file_path: Path) -> List[Tuple[str, str]]:
    """Return all lines from supported files as (location, text)."""
    ext = file_path.suffix.lower()
    content: List[Tuple[str, str]] = []

    if ext == ".txt":
        try:
            with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                for i, line in enumerate(f, 1):
                    content.append((i, line.rstrip("\n")))
        except Exception as e:
            logger.warning("Failed to read TXT file %s: %s", file_path, e)

    elif ext == ".pdf":
        try:
            with pdfplumber.open(file_path) as pdf:
                for page_num, page in enumerate(pdf.pages, start=1):
                    text = page.extract_text()
                    if text:
                        for ln_idx, line in enumerate(text.splitlines(), 1):
                            content.append((f"Page {page_num}:{ln_idx}", line))
        except Exception as e:
            logger.warning("Failed to read PDF file %s: %s", file_path, e)

    elif ext == ".docx":
        try:
            doc = Document(file_path)
            for para_idx, para in enumerate(doc.paragraphs, 1):
                txt = para.text.strip()
                if txt:
                    content.append((para_idx, txt))
        except Exception as e:
            logger.warning("Failed to read DOCX file %s: %s", file_path, e)

    elif ext in [".xlsx", ".xls"]:
        try:
            xls = pd.ExcelFile(file_path)
            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, dtype=str)
                for col in df.columns:
                    for r_idx, val in enumerate(df[col].dropna().astype(str).tolist(), 1):
                        content.append((f"Sheet {sheet_name}:{col}:{r_idx}", val))
        except Exception as e:
            logger.warning("Failed to read Excel file %s: %s", file_path, e)

    elif ext == ".csv":
        try:
            df = pd.read_csv(file_path, dtype=str, encoding="utf-8", errors="ignore")
            for col in df.columns:
                for r_idx, val in enumerate(df[col].dropna().astype(str).tolist(), 1):
                    content.append((f"CSV:{col}:{r_idx}", val))
        except Exception as e:
            logger.warning("Failed to read CSV file %s: %s", file_path, e)

    else:
        # 非支援格式仍回傳空 list，但可視情況擴充格式
        pass

    return content

# ==== 主比對流程 ====
def run_check(
    rules: Sequence[Rule],
    target_folder: Path,
    output_file: Path,
    allowed_extensions: Iterable[str] = DEFAULT_ALLOWED_EXTENSIONS,
) -> None:
    """Scan target folder, evaluate rules, and export a multi-sheet Excel report."""
    rules_rows = []
    filename_checks = []
    content_all = []
    matches = []

    # 規則清單輸出（含是否 compile 成功）
    for r in rules:
        rules_rows.append({
            "規則名稱": r.name,
            "regex": r.pattern,
            "分類": r.category,
            "compiled_ok": bool(r.compiled),
            "compile_error": r.compile_error
        })

    allowed_ext = {ext.lower() for ext in allowed_extensions}
    target_folder = target_folder.expanduser().resolve()
    logger.info("Scanning folder %s", target_folder)

    # 掃描所有檔案（遞迴）
    for file_path in Path(target_folder).rglob("*"):
        if not file_path.is_file():
            continue
        if file_path.suffix.lower() not in allowed_ext:
            # 如果想要也列出不支援的檔案，可選擇加入一行記錄；目前略過
            continue

        filename = file_path.name
        fullpath = str(file_path)
        logger.debug("Processing file %s", fullpath)

        # --- 1) 檔名比對（列出所有規則檢查結果） ---
        matched_names = []
        matched_patterns = []
        matched_texts = []
        matched_categories = []

        for r in rules:
            # 跳過無效 regex（方便檢查規則是否寫錯）
            if r.compiled is None:
                continue
            m = r.compiled.search(filename)
            if m:
                matched_names.append(r.name)
                matched_patterns.append(r.pattern)
                matched_texts.append(m.group(0))
                matched_categories.append(r.category)

        filename_checks.append({
            "檔案": filename,
            "路徑": fullpath,
            "比對項目": "檔名",
            "比對文本": filename,
            "符合規則名稱(逗號分隔)": ", ".join(matched_names) if matched_names else "",
            "符合規則(regex 逗號分隔)": ", ".join(matched_patterns) if matched_patterns else "",
            "匹配文字(逗號分隔)": ", ".join(matched_texts) if matched_texts else "",
            "規則分類(逗號分隔)": ", ".join(matched_categories) if matched_categories else ""
        })

        # 若檔名有命中，逐條加入 Matches（每條規則一行）
        if matched_names:
            for i in range(len(matched_names)):
                matches.append({
                    "檔案": filename,
                    "路徑": fullpath,
                    "比對項目": "檔名",
                    "比對文本": filename,
                    "規則名稱": matched_names[i],
                    "regex": matched_patterns[i],
                    "match_text": matched_texts[i],
                    "規則分類": matched_categories[i]
                })

        # --- 2) 檔案內容比對（先讀出所有行，每行都會有一筆 content_all；若有命中則 matches 會多筆） ---
        lines = read_file(file_path)
        if not lines:
            # 若檔案無內容也把一筆空白行記錄，以便你知道檔案有被掃而只是沒有行
            content_all.append({
                "檔案": filename,
                "路徑": fullpath,
                "比對項目": "內容",
                "位置": "",
                "比對文本": "",
                "符合規則名稱(逗號分隔)": "",
                "符合規則(regex 逗號分隔)": "",
                "匹配文字(逗號分隔)": "",
                "規則分類(逗號分隔)": ""
            })
            continue

        for loc, line in lines:
            matched_names = []
            matched_patterns = []
            matched_texts = []
            matched_categories = []

            for r in rules:
                if r.compiled is None:
                    continue
                m = r.compiled.search(line)
                if m:
                    matched_names.append(r.name)
                    matched_patterns.append(r.pattern)
                    matched_texts.append(m.group(0))
                    matched_categories.append(r.category)

            # 2A) 每行都輸出（Content_All），即使沒比中也會有一筆（方便你核對）
            content_all.append({
                "檔案": filename,
                "路徑": fullpath,
                "比對項目": "內容",
                "位置": loc,
                "比對文本": line,
                "符合規則名稱(逗號分隔)": ", ".join(matched_names) if matched_names else "",
                "符合規則(regex 逗號分隔)": ", ".join(matched_patterns) if matched_patterns else "",
                "匹配文字(逗號分隔)": ", ".join(matched_texts) if matched_texts else "",
                "規則分類(逗號分隔)": ", ".join(matched_categories) if matched_categories else ""
            })

            # 2B) 若有命中，拆成每條規則一列加入 Matches（方便逐條核對）
            if matched_names:
                for i in range(len(matched_names)):
                    matches.append({
                        "檔案": filename,
                        "路徑": fullpath,
                        "比對項目": "內容",
                        "位置": loc,
                        "比對文本": line,
                        "規則名稱": matched_names[i],
                        "regex": matched_patterns[i],
                        "match_text": matched_texts[i],
                        "規則分類": matched_categories[i]
                    })

    # === 寫出 Excel（多個 Sheet） ===
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Rules sheet
        df_rules = pd.DataFrame(rules_rows)
        df_rules.to_excel(writer, sheet_name="Rules", index=False)

        # 檔名整體檢查（每個檔名一行，顯示是否有符合哪些規則）
        df_fname = pd.DataFrame(filename_checks)
        df_fname.to_excel(writer, sheet_name="FileName_Checks", index=False)

        # 內容每行檢查（每行一筆，含是否符合哪些規則）
        df_content_all = pd.DataFrame(content_all)
        df_content_all.to_excel(writer, sheet_name="Content_All", index=False)

        # Matches（只列出命中的每條規則，1 match = 1 row）
        df_matches = pd.DataFrame(matches)
        df_matches.to_excel(writer, sheet_name="Matches", index=False)

    logger.info("輸出完成：%s", output_file)
    logger.info(
        "規則數量: %s  檔名檢查筆數: %s  內容檢查筆數: %s  命中筆數: %s",
        len(rules_rows),
        len(filename_checks),
        len(content_all),
        len(matches),
    )


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Batch scan files with configurable regex rules and export results to Excel."
    )
    parser.add_argument(
        "-c",
        "--config",
        type=Path,
        help="Path to JSON configuration file.",
    )
    parser.add_argument(
        "-r",
        "--rules",
        type=Path,
        help="Excel file containing columns '規則名稱', 'regex', and optional '分類'.",
    )
    parser.add_argument(
        "-t",
        "--target",
        type=Path,
        help="Target directory to scan recursively.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Destination Excel file for the report.",
    )
    parser.add_argument(
        "-e",
        "--extensions",
        metavar="EXT",
        nargs="+",
        help="File extensions to include.",
    )
    parser.add_argument(
        "--log-level",
        choices=["CRITICAL", "ERROR", "WARNING", "INFO", "DEBUG"],
        help="Logging level.",
    )
    return parser.parse_args(argv)


def configure_logging(level: str) -> None:
    """Configure root logger with a simple format."""
    try:
        numeric_level = getattr(logging, level.upper())
    except AttributeError as exc:
        raise ValueError(f"不支援的 log level：{level}") from exc
    logging.basicConfig(
        level=numeric_level,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def load_config_file(config_path: Path) -> Dict[str, Any]:
    """Load configuration from a JSON file."""
    try:
        with open(config_path, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except FileNotFoundError as exc:
        raise FileNotFoundError(f"找不到設定檔：{config_path}") from exc
    except json.JSONDecodeError as exc:
        raise ValueError(f"設定檔格式錯誤（非有效 JSON）：{config_path}") from exc

    if not isinstance(data, dict):
        raise ValueError("設定檔必須是 JSON 物件格式。")
    return data


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)

    default_config_path = Path(__file__).with_name("config.json")
    config_data: Dict[str, Any] = {}
    config_path: Optional[Path] = None
    if args.config:
        config_path = args.config.expanduser()
    elif default_config_path.exists():
        config_path = default_config_path

    if config_path is not None:
        try:
            config_data = load_config_file(config_path)
            logger.info("使用設定檔：%s", config_path)
        except (FileNotFoundError, ValueError) as exc:
            logger.error("%s", exc)
            return 1

    def resolve_value(key: str, default: Any = None) -> Any:
        cli_value = getattr(args, key)
        if cli_value is not None:
            return cli_value
        if key in config_data:
            return config_data[key]
        return default

    rules_raw = resolve_value("rules")
    target_raw = resolve_value("target")
    output_raw = resolve_value("output")
    extensions_raw = resolve_value("extensions", sorted(DEFAULT_ALLOWED_EXTENSIONS))
    log_level_raw = resolve_value("log_level", "INFO")

    if not rules_raw or not target_raw or not output_raw:
        logger.error("缺少必要設定：請在命令列參數或設定檔中提供 rules、target、output。")
        return 1

    if isinstance(extensions_raw, str):
        extensions = [extensions_raw]
    else:
        extensions = list(extensions_raw)

    try:
        configure_logging(str(log_level_raw))
    except ValueError as exc:
        logger.error("%s", exc)
        return 1

    try:
        rules_path = Path(rules_raw).expanduser().resolve(strict=True)
    except FileNotFoundError as exc:
        logger.error("規則檔案不存在：%s", exc)
        return 1

    target_path = Path(target_raw).expanduser()
    if not target_path.exists():
        logger.error("目標資料夾不存在：%s", target_path)
        return 1
    if not target_path.is_dir():
        logger.error("目標路徑不是資料夾：%s", target_path)
        return 1

    output_path = Path(output_raw).expanduser()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        rules = load_regex_rules(rules_path)
    except Exception as exc:  # pylint: disable=broad-except
        logger.error("讀取規則失敗：%s", exc)
        return 1

    if not rules:
        logger.warning("沒有有效規則，仍會產生報表但不會有比對結果。")

    try:
        run_check(
            rules=rules,
            target_folder=target_path,
            output_file=output_path,
            allowed_extensions=extensions,
        )
    except Exception as exc:  # pylint: disable=broad-except
        logger.error("掃描過程失敗：%s", exc)
        return 1

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
