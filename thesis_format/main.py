from __future__ import annotations

import json
import logging
from collections import Counter
from pathlib import Path
from uuid import uuid4

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_from_directory, url_for

from log_utils import setup_logging

BASE_DIR = Path(__file__).resolve().parent
LOG_FILE_PATH = setup_logging(BASE_DIR)
logger = logging.getLogger(__name__)

from ai_request import analyze_document_structure, get_ai_runtime_status
from docx_parser import parse_document
from format_engine import (
    BLOCK_LABELS,
    BLOCK_ORDER,
    DEFAULT_FORMAT_CONFIG,
    FORMAT_OPTIONS,
    format_document,
    merge_format_config,
)

UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "output"
ARTIFACT_DIR = BASE_DIR / "logs" / "artifacts"

load_dotenv(BASE_DIR / ".env")

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"))
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

for folder in (UPLOAD_DIR, OUTPUT_DIR, ARTIFACT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

logger.info("应用启动，日志文件：%s", LOG_FILE_PATH)


def _is_docx_file(filename: str) -> bool:
    return filename.lower().endswith(".docx")


def _count_block_types(blocks: list[dict]) -> dict[str, int]:
    counter = Counter(block["block_type"] for block in blocks)
    return dict(sorted(counter.items(), key=lambda item: item[0]))


def _write_json_file(path: Path, payload: dict) -> None:
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _write_text_file(path: Path, content: str) -> None:
    path.write_text(content, encoding="utf-8")


def _build_block_report_payload(
    *,
    request_id: str,
    upload_path: Path,
    parsed_document,
    semantic_document: dict,
    analysis_result,
) -> dict:
    semantic_map = {block["block_id"]: block for block in semantic_document["blocks"]}
    blocks = []
    for parsed_block in parsed_document.blocks:
        semantic_block = semantic_map.get(parsed_block.block_id, {})
        blocks.append(
            {
                "block_id": parsed_block.block_id,
                "physical_type": parsed_block.physical_type,
                "content": parsed_block.content,
                "paragraph_index": parsed_block.paragraph_index,
                "table_index": parsed_block.table_index,
                "has_image": parsed_block.has_image,
                "has_equation": parsed_block.has_equation,
                "final_block_type": semantic_block.get("block_type"),
                "level": semantic_block.get("level"),
                "description": semantic_block.get("description"),
                "classification_source": semantic_block.get("classification_source", "unknown"),
            }
        )

    return {
        "request_id": request_id,
        "source_document": str(upload_path),
        "analysis_mode": analysis_result.mode,
        "analysis_detail": analysis_result.detail,
        "document_title": semantic_document.get("document_title", ""),
        "total_block": semantic_document.get("total_block", len(blocks)),
        "blocks": blocks,
    }


def _build_block_report_text(block_report_payload: dict) -> str:
    header_lines = [
        f"request_id: {block_report_payload['request_id']}",
        f"source_document: {block_report_payload['source_document']}",
        f"analysis_mode: {block_report_payload['analysis_mode']}",
        f"analysis_detail: {block_report_payload['analysis_detail']}",
        f"document_title: {block_report_payload['document_title']}",
        f"total_block: {block_report_payload['total_block']}",
        "",
    ]

    block_lines: list[str] = []
    for block in block_report_payload["blocks"]:
        block_lines.extend(
            [
                (
                    f"[block_id={block['block_id']}] "
                    f"physical_type={block['physical_type']} "
                    f"final_block_type={block['final_block_type']} "
                    f"level={block['level']} "
                    f"classification_source={block['classification_source']}"
                ),
                f"content: {block['content']}",
                f"description: {block['description']}",
                "",
            ]
        )

    return "\n".join(header_lines + block_lines)


def _write_analysis_artifacts(
    *,
    request_id: str,
    upload_path: Path,
    parsed_document,
    analysis_result,
) -> dict[str, str]:
    semantic_document = analysis_result.semantic_document
    ai_trace_path = ARTIFACT_DIR / f"{request_id}_ai_responses.json"
    block_report_json_path = ARTIFACT_DIR / f"{request_id}_final_blocks.json"
    block_report_text_path = ARTIFACT_DIR / f"{request_id}_final_blocks.txt"

    ai_trace_payload = {
        "request_id": request_id,
        "source_document": str(upload_path),
        "analysis_mode": analysis_result.mode,
        "analysis_detail": analysis_result.detail,
        "debug_trace": analysis_result.debug_trace or {},
    }
    block_report_payload = _build_block_report_payload(
        request_id=request_id,
        upload_path=upload_path,
        parsed_document=parsed_document,
        semantic_document=semantic_document,
        analysis_result=analysis_result,
    )

    _write_json_file(ai_trace_path, ai_trace_payload)
    _write_json_file(block_report_json_path, block_report_payload)
    _write_text_file(block_report_text_path, _build_block_report_text(block_report_payload))

    return {
        "ai_response_file_path": str(ai_trace_path),
        "block_report_json_path": str(block_report_json_path),
        "block_report_text_path": str(block_report_text_path),
    }


@app.get("/")
def index():
    logger.info("访问首页。")
    return render_template(
        "index.html",
        default_config=DEFAULT_FORMAT_CONFIG,
        format_options=FORMAT_OPTIONS,
        block_labels=BLOCK_LABELS,
        block_order=BLOCK_ORDER,
        ai_status=get_ai_runtime_status(),
        log_file_path=str(LOG_FILE_PATH),
    )


@app.post("/api/format")
def api_format_document():
    request_id = uuid4().hex[:8]
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        logger.warning("[%s] 请求缺少上传文件。", request_id)
        return jsonify({"success": False, "message": "请先上传一个 .docx 文档。"}), 400

    if not _is_docx_file(upload.filename):
        logger.warning("[%s] 上传了不支持的文件类型：%s", request_id, upload.filename)
        return jsonify({"success": False, "message": "当前只支持 .docx 格式文件。"}), 400

    logger.info("[%s] 收到格式化请求，文件名：%s", request_id, upload.filename)

    config_text = request.form.get("format_config", "{}")
    try:
        user_config = json.loads(config_text)
    except json.JSONDecodeError:
        logger.warning("[%s] 格式配置 JSON 解析失败。", request_id)
        return jsonify({"success": False, "message": "格式配置 JSON 解析失败，请刷新页面重试。"}), 400

    upload_name = f"{uuid4().hex}.docx"
    upload_path = UPLOAD_DIR / upload_name
    output_name = f"formatted_{uuid4().hex}.docx"
    output_path = OUTPUT_DIR / output_name
    upload.save(upload_path)
    logger.info("[%s] 上传文件已保存到：%s", request_id, upload_path)

    try:
        parsed_document = parse_document(upload_path)
        logger.info("[%s] 文档解析完成，块数量：%s", request_id, len(parsed_document.blocks))

        analysis_result = analyze_document_structure(parsed_document)
        logger.info(
            "[%s] 结构分析完成，mode=%s，detail=%s",
            request_id,
            analysis_result.mode,
            analysis_result.detail,
        )

        artifact_paths = _write_analysis_artifacts(
            request_id=request_id,
            upload_path=upload_path,
            parsed_document=parsed_document,
            analysis_result=analysis_result,
        )
        logger.info("[%s] 分析产物已写入：%s", request_id, artifact_paths)

        final_config = merge_format_config(user_config)
        format_document(
            input_path=upload_path,
            output_path=output_path,
            parsed_document=parsed_document,
            semantic_document=analysis_result.semantic_document,
            format_config=final_config,
        )
    except Exception as exc:  # pragma: no cover
        if output_path.exists():
            output_path.unlink()
        logger.exception("[%s] 文档处理失败。", request_id)
        return jsonify({"success": False, "message": f"处理失败：{exc}"}), 500

    semantic_document = analysis_result.semantic_document
    logger.info(
        "[%s] 文档格式化完成，输出文件：%s，标题：%s",
        request_id,
        output_path,
        semantic_document.get("document_title") or "未识别到标题",
    )
    return jsonify(
        {
            "success": True,
            "message": "文档格式化完成。",
            "document_title": semantic_document.get("document_title") or "未识别到标题",
            "total_block": semantic_document["total_block"],
            "analysis_mode": analysis_result.mode,
            "analysis_detail": analysis_result.detail,
            "block_statistics": _count_block_types(semantic_document["blocks"]),
            "download_url": url_for("download_file", filename=output_name),
            "log_file_path": str(LOG_FILE_PATH),
            **artifact_paths,
        }
    )


@app.get("/download/<path:filename>")
def download_file(filename: str):
    logger.info("下载输出文件：%s", filename)
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
