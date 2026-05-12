from __future__ import annotations

import json
import logging
import os
import re
import sys
from dataclasses import dataclass
from typing import Any

from docx_parser import ParsedDocument

logger = logging.getLogger(__name__)

ALLOWED_BLOCK_TYPES = {
    "title",
    "heading1",
    "heading2",
    "heading3",
    "paragraph",
    "abstract",
    "keywords",
    "table_caption",
    "image_caption",
    "reference",
    "empty",
}
HEADING_LEVEL_MAP = {"heading1": 1, "heading2": 2, "heading3": 3}
AI_MAX_BLOCKS_PER_CHUNK = int(os.getenv("AI_MAX_BLOCKS_PER_CHUNK", "40"))
AI_MAX_CHARS_PER_CHUNK = int(os.getenv("AI_MAX_CHARS_PER_CHUNK", "2800"))
AI_MAX_OUTPUT_TOKENS = int(os.getenv("AI_MAX_OUTPUT_TOKENS", "1800"))

SYSTEM_PROMPT = """你是专业论文结构分析助手。
你只能输出一个合法 JSON 对象，不允许输出任何解释、前后缀、markdown、代码块或注释。
如果无法准确判断，也必须按要求输出 JSON，并尽量使用 paragraph 或 empty 作为保守分类。"""

USER_PROMPT_TEMPLATE = """我将给你按顺序排列的论文文本块，请对每一块进行逻辑分类。
严格遵守以下规则：
1. 只能使用类型：title、heading1、heading2、heading3、paragraph、abstract、keywords、table_caption、image_caption、reference、empty。
2. 必须返回纯净 JSON，不允许多余文字、解释、markdown、注释。
3. 返回中不要重复原文 content，只返回 block_id、block_type、level、description。
4. block_id 必须覆盖当前输入中的全部块且不能重复。
5. level 只允许用于 heading1/heading2/heading3，其他类型必须为 null。
6. description 可以为空字符串；只有在图注、表注或特殊备注场景下才填写简短说明。

输出模板：
{{"document_title":"","blocks":[{{"block_id":0,"block_type":"","level":null,"description":""}}]}}

以下是论文文本块（JSON 数组）：
{content}
"""


@dataclass
class AnalysisResult:
    semantic_document: dict[str, Any]
    mode: str
    detail: str | None = None
    debug_trace: dict[str, Any] | None = None


@dataclass
class AIRuntimeStatus:
    ready: bool
    configured: bool
    dependency_ready: bool
    message: str
    python_executable: str


class AIResponseFormatError(ValueError):
    def __init__(
        self,
        message: str,
        raw_text: str = "",
        trace_data: dict[str, Any] | None = None,
    ):
        super().__init__(message)
        self.raw_text = raw_text
        self.trace_data = trace_data or {}


@dataclass
class AIRequestResult:
    payload: dict[str, Any]
    chunk_count: int
    failed_chunks: int
    attempt_traces: list[dict[str, Any]]


@dataclass
class AIChunkProcessResult:
    blocks: list[dict[str, Any]]
    document_title: str
    failed_chunks: int


def get_ai_runtime_status() -> AIRuntimeStatus:
    python_executable = sys.executable
    if not os.getenv("ARK_API_KEY"):
        return AIRuntimeStatus(
            ready=False,
            configured=False,
            dependency_ready=False,
            message="未检测到 ARK_API_KEY，当前使用本地启发式模式。",
            python_executable=python_executable,
        )

    try:
        import openai  # noqa: F401
    except ImportError:
        return AIRuntimeStatus(
            ready=False,
            configured=True,
            dependency_ready=False,
            message="已检测到 ARK_API_KEY，但当前 Python 环境未安装 openai，请切换到项目 .venv 或重新安装依赖。",
            python_executable=python_executable,
        )

    return AIRuntimeStatus(
        ready=True,
        configured=True,
        dependency_ready=True,
        message="豆包 AI 运行依赖已就绪。",
        python_executable=python_executable,
    )


def analyze_document_structure(parsed_document: ParsedDocument) -> AnalysisResult:
    heuristic = _heuristic_analysis(parsed_document)
    runtime_status = get_ai_runtime_status()
    if not runtime_status.ready:
        logger.warning("AI 运行时未就绪：%s", runtime_status.message)
        return AnalysisResult(
            semantic_document=heuristic,
            mode="heuristic",
            detail=runtime_status.message,
            debug_trace={
                "ai_enabled": False,
                "runtime_status": runtime_status.message,
                "attempts": [],
                "chunk_count": 0,
                "failed_chunks": 0,
            },
        )

    try:
        request_result = _request_ai_analysis(parsed_document)
        ai_document = request_result.payload
        merged = _validate_and_merge(ai_document, parsed_document, heuristic)
        logger.info(
            "AI 分析完成，块数量：%s，分片数量：%s，失败分片：%s",
            len(merged["blocks"]),
            request_result.chunk_count,
            request_result.failed_chunks,
        )
        detail = "豆包 AI 分析成功。"
        if request_result.failed_chunks:
            detail = f"豆包 AI 分析部分成功，{request_result.failed_chunks} 个分片已回退到本地启发式结果。"
        return AnalysisResult(
            semantic_document=merged,
            mode="ai",
            detail=detail,
            debug_trace={
                "ai_enabled": True,
                "runtime_status": runtime_status.message,
                "attempts": request_result.attempt_traces,
                "chunk_count": request_result.chunk_count,
                "failed_chunks": request_result.failed_chunks,
            },
        )
    except Exception as exc:
        logger.warning("AI 分析失败，已回退启发式模式：%s", _format_ai_error(exc))
        return AnalysisResult(
            semantic_document=heuristic,
            mode="heuristic-fallback",
            detail=_format_ai_error(exc),
            debug_trace={
                "ai_enabled": True,
                "runtime_status": runtime_status.message,
                "attempts": getattr(exc, "trace_data", {}).get("attempts", []),
                "chunk_count": getattr(exc, "trace_data", {}).get("chunk_count", 0),
                "failed_chunks": getattr(exc, "trace_data", {}).get("failed_chunks", 0),
            },
        )


def _request_ai_analysis(parsed_document: ParsedDocument) -> AIRequestResult:
    from openai import OpenAI

    client = OpenAI(
        api_key=os.getenv("ARK_API_KEY"),
        base_url=os.getenv("ARK_BASE_URL", "https://ark.cn-beijing.volces.com/api/v3"),
    )
    model = os.getenv("ARK_MODEL_ID", "doubao-1-5-lite-32k-250115")
    timeout = float(os.getenv("REQUEST_TIMEOUT", "60"))
    ai_blocks_input = _build_ai_input_blocks(parsed_document)
    chunks = _split_blocks_for_ai(ai_blocks_input)
    all_blocks: list[dict[str, Any]] = []
    document_title = ""
    failed_chunks = 0
    attempt_traces: list[dict[str, Any]] = []

    logger.info(
        "开始调用豆包 AI，model=%s，总块数=%s，参与 AI 的块数=%s，分片数=%s",
        model,
        len(parsed_document.blocks),
        len(ai_blocks_input),
        len(chunks),
    )

    for chunk_index, chunk in enumerate(chunks, start=1):
        chunk_label = f"{chunk_index}/{len(chunks)}"
        process_result = _process_ai_chunk_with_backoff(
            client=client,
            model=model,
            timeout=timeout,
            chunk=chunk,
            chunk_label=chunk_label,
            attempt_traces=attempt_traces,
        )
        if not document_title and process_result.document_title:
            document_title = process_result.document_title
        all_blocks.extend(process_result.blocks)
        failed_chunks += process_result.failed_chunks

    if not all_blocks:
        raise AIResponseFormatError(
            "所有 AI 分片都失败了，未获得任何可用分类结果。",
            trace_data={
                "attempts": attempt_traces,
                "chunk_count": len(chunks),
                "failed_chunks": failed_chunks or len(chunks),
            },
        )

    return AIRequestResult(
        payload={"document_title": document_title, "blocks": all_blocks},
        chunk_count=len(chunks),
        failed_chunks=failed_chunks,
        attempt_traces=attempt_traces,
    )


def _build_ai_input_blocks(parsed_document: ParsedDocument) -> list[dict[str, Any]]:
    ai_relevant_types = {"paragraph", "equation"}
    return [
        {"block_id": block.block_id, "content": block.content, "physical_type": block.physical_type}
        for block in parsed_document.blocks
        if block.physical_type in ai_relevant_types
    ]


def _split_blocks_for_ai(blocks: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    if not blocks:
        return []

    chunks: list[list[dict[str, Any]]] = []
    current_chunk: list[dict[str, Any]] = []
    current_chars = 0

    for block in blocks:
        block_chars = len(block["content"]) + 32
        should_split = (
            current_chunk
            and (
                len(current_chunk) >= AI_MAX_BLOCKS_PER_CHUNK
                or current_chars + block_chars > AI_MAX_CHARS_PER_CHUNK
            )
        )
        if should_split:
            chunks.append(current_chunk)
            current_chunk = []
            current_chars = 0

        current_chunk.append(block)
        current_chars += block_chars

    if current_chunk:
        chunks.append(current_chunk)

    return chunks


def _process_ai_chunk_with_backoff(
    *,
    client,
    model: str,
    timeout: float,
    chunk: list[dict[str, Any]],
    chunk_label: str,
    attempt_traces: list[dict[str, Any]],
) -> AIChunkProcessResult:
    try:
        chunk_result = _request_ai_chunk(
            client=client,
            model=model,
            timeout=timeout,
            chunk=chunk,
            chunk_label=chunk_label,
            attempt_traces=attempt_traces,
        )
        return AIChunkProcessResult(
            blocks=chunk_result["blocks"],
            document_title=chunk_result.get("document_title", ""),
            failed_chunks=0,
        )
    except Exception as exc:
        if len(chunk) <= 1:
            logger.warning(
                "豆包 AI 分片 %s 在单块重试后仍失败，该块将回退启发式结果：%s",
                chunk_label,
                _format_ai_error(exc),
            )
            return AIChunkProcessResult(blocks=[], document_title="", failed_chunks=1)

        left_chunk, right_chunk = _split_chunk_in_half(chunk)
        logger.warning(
            "豆包 AI 分片 %s 失败，拆分为更小分片继续重试：left=%s blocks, right=%s blocks，原因=%s",
            chunk_label,
            len(left_chunk),
            len(right_chunk),
            _format_ai_error(exc),
        )
        left_result = _process_ai_chunk_with_backoff(
            client=client,
            model=model,
            timeout=timeout,
            chunk=left_chunk,
            chunk_label=f"{chunk_label}.1",
            attempt_traces=attempt_traces,
        )
        right_result = _process_ai_chunk_with_backoff(
            client=client,
            model=model,
            timeout=timeout,
            chunk=right_chunk,
            chunk_label=f"{chunk_label}.2",
            attempt_traces=attempt_traces,
        )
        return AIChunkProcessResult(
            blocks=left_result.blocks + right_result.blocks,
            document_title=left_result.document_title or right_result.document_title,
            failed_chunks=left_result.failed_chunks + right_result.failed_chunks,
        )


def _split_chunk_in_half(chunk: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    middle = max(1, len(chunk) // 2)
    return chunk[:middle], chunk[middle:]


def _request_ai_chunk(
    *,
    client,
    model: str,
    timeout: float,
    chunk: list[dict[str, Any]],
    chunk_label: str,
    attempt_traces: list[dict[str, Any]],
) -> dict[str, Any]:
    content = json.dumps(chunk, ensure_ascii=False)
    errors: list[Exception] = []
    block_ids = [block["block_id"] for block in chunk]

    logger.info(
        "豆包 AI 处理分片 %s，block_count=%s，payload_chars=%s",
        chunk_label,
        len(chunk),
        len(content),
    )

    for attempt, is_retry in enumerate((False, True), start=1):
        logger.info("豆包 AI 分片 %s 第 %s 次尝试。", chunk_label, attempt)
        response = client.chat.completions.create(
            model=model,
            messages=_build_messages(
                content,
                is_retry=is_retry,
                chunk_label=chunk_label,
            ),
            temperature=0.0,
            max_tokens=AI_MAX_OUTPUT_TOKENS,
            top_p=1.0,
            stream=False,
            timeout=timeout,
            response_format={"type": "json_object"},
        )
        raw_text = response.choices[0].message.content or ""
        finish_reason = getattr(response.choices[0], "finish_reason", None)
        attempt_trace = {
            "chunk_label": chunk_label,
            "attempt": attempt,
            "block_ids": block_ids,
            "block_count": len(chunk),
            "payload_chars": len(content),
            "finish_reason": finish_reason,
            "raw_response_text": raw_text,
            "parse_ok": False,
            "error_message": None,
        }
        logger.info(
            "豆包 AI 分片 %s 返回成功，第 %s 次尝试，finish_reason=%s，response_chars=%s",
            chunk_label,
            attempt,
            finish_reason,
            len(raw_text),
        )
        try:
            parsed_payload = _parse_ai_json(raw_text)
            normalized_payload = _normalize_ai_chunk_result(parsed_payload, chunk)
            attempt_trace["parse_ok"] = True
            attempt_trace["normalized_block_count"] = len(normalized_payload["blocks"])
            attempt_trace["normalized_document_title"] = normalized_payload.get("document_title", "")
            attempt_traces.append(attempt_trace)
            return normalized_payload
        except Exception as exc:
            attempt_trace["error_message"] = str(exc)
            attempt_traces.append(attempt_trace)
            logger.warning(
                "豆包 AI 分片 %s 解析失败，第 %s 次尝试：%s，preview=%s",
                chunk_label,
                attempt,
                exc,
                _build_raw_preview(raw_text),
            )
            errors.append(
                AIResponseFormatError(
                    str(exc),
                    raw_text,
                    trace_data={"attempts": attempt_traces},
                )
            )

    raise errors[-1]


def _normalize_ai_chunk_result(
    payload: dict[str, Any],
    chunk: list[dict[str, Any]],
) -> dict[str, Any]:
    raw_blocks = payload.get("blocks")
    if not isinstance(raw_blocks, list):
        raise ValueError("AI 返回 blocks 字段不是数组。")

    expected_ids = [block["block_id"] for block in chunk]
    normalized_blocks: list[dict[str, Any]] = []
    seen_ids: set[int] = set()

    for item in raw_blocks:
        if not isinstance(item, dict):
            raise ValueError("AI 返回 blocks 中存在非对象元素。")

        block_id = item.get("block_id")
        if block_id not in expected_ids:
            raise ValueError(f"AI 返回了不属于当前分片的 block_id: {block_id}")
        if block_id in seen_ids:
            raise ValueError(f"AI 返回了重复 block_id: {block_id}")

        block_type = item.get("block_type")
        block_type = _normalize_block_type(block_type)
        if block_type not in ALLOWED_BLOCK_TYPES:
            raise ValueError(f"AI 返回了非法 block_type: {block_type}")

        if block_type in HEADING_LEVEL_MAP:
            level = HEADING_LEVEL_MAP[block_type]
        else:
            level = None

        description = item.get("description")
        if description is None:
            description = ""
        description = str(description)

        normalized_blocks.append(
            {
                "block_id": block_id,
                "block_type": block_type,
                "level": level,
                "description": description,
                "classification_source": "ai",
            }
        )
        seen_ids.add(block_id)

    missing_ids = [block_id for block_id in expected_ids if block_id not in seen_ids]
    if missing_ids:
        raise ValueError(f"AI 返回缺少 block_id: {missing_ids[:10]}")

    return {
        "document_title": str(payload.get("document_title") or "").strip(),
        "blocks": normalized_blocks,
    }


def _build_messages(
    content: str,
    *,
    is_retry: bool,
    chunk_label: str,
) -> list[dict[str, str]]:
    retry_suffix = ""
    if is_retry:
        retry_suffix = (
            "\n上一次你的输出不是合法 JSON。"
            "这一次不要解释，不要复述任务，只返回一个 JSON 对象。"
            "如果拿不准分类，也必须保持 JSON 结构完整。"
        )
    retry_suffix += f"\n当前只处理分片 {chunk_label}。不要补写其他分片的 block_id。"

    return [
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": USER_PROMPT_TEMPLATE.format(content=content) + retry_suffix},
    ]


def _parse_ai_json(raw_text: str) -> dict[str, Any]:
    cleaned = raw_text.strip()
    cleaned = re.sub(r"^```(?:json)?", "", cleaned, flags=re.IGNORECASE).strip()
    cleaned = re.sub(r"```$", "", cleaned).strip()

    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start == -1 or end == -1 or end <= start:
        raise ValueError("AI 返回内容中未找到合法 JSON 对象。")

    return json.loads(cleaned[start : end + 1])


def _format_ai_error(exc: Exception) -> str:
    detail = f"豆包 AI 调用失败，已回退到本地启发式模式：{exc.__class__.__name__}: {exc}"
    raw_text = getattr(exc, "raw_text", "")
    preview = _build_raw_preview(raw_text)
    if preview:
        detail += f"。原始返回预览：{preview}"
    return detail


def _build_raw_preview(raw_text: str, limit: int = 180) -> str:
    if not raw_text:
        return ""
    compact = re.sub(r"\s+", " ", raw_text).strip()
    if len(compact) <= limit:
        return compact
    return compact[:limit] + "..."


def _normalize_block_type(block_type: Any) -> str:
    if block_type is None:
        return ""

    normalized = str(block_type).strip().lower().replace(" ", "").replace("-", "")
    common_aliases = {
        "headingheading1": "heading1",
        "headingheading2": "heading2",
        "headingheading3": "heading3",
        "heading4": "heading3",
        "imagecaption": "image_caption",
        "tablecaption": "table_caption",
        "equation": "paragraph",
    }
    return common_aliases.get(normalized, normalized)


def _heuristic_analysis(parsed_document: ParsedDocument) -> dict[str, Any]:
    blocks: list[dict[str, Any]] = []
    in_reference_section = False
    title_found = False

    for block in parsed_document.blocks:
        text = block.content.strip()
        block_type = "paragraph"
        level = None
        description = ""

        if block.physical_type in {"image", "table", "blank"}:
            block_type = "empty"
        elif _is_abstract(text):
            block_type = "abstract"
        elif _is_keywords(text):
            block_type = "keywords"
        elif _is_reference_heading(text):
            block_type = "heading1"
            level = 1
            in_reference_section = True
        elif in_reference_section and text:
            block_type = "reference"
        elif _is_table_caption(text):
            block_type = "table_caption"
            description = "启发式识别为表格标题"
        elif _is_image_caption(text):
            block_type = "image_caption"
            description = "启发式识别为图片图注"
        else:
            heading_level = _detect_heading_level(text)
            if heading_level is not None:
                block_type = f"heading{heading_level}"
                level = heading_level
            elif not title_found and _looks_like_title(text):
                block_type = "title"
                title_found = True
            elif not text:
                block_type = "empty"

        if block_type not in HEADING_LEVEL_MAP:
            level = None

        blocks.append(
            {
                "block_id": block.block_id,
                "block_type": block_type,
                "level": level,
                "content": block.content,
                "description": description,
            }
        )

    document_title = next((item["content"] for item in blocks if item["block_type"] == "title"), "")
    if not document_title:
        document_title = next(
            (item["content"] for item in blocks if item["content"] and item["block_type"] != "empty"),
            "",
        )

    return {
        "document_title": document_title,
        "total_block": len(blocks),
        "blocks": blocks,
    }


def _validate_and_merge(
    ai_document: dict[str, Any],
    parsed_document: ParsedDocument,
    heuristic_document: dict[str, Any],
) -> dict[str, Any]:
    ai_blocks_raw = ai_document.get("blocks")
    if not isinstance(ai_blocks_raw, list):
        raise ValueError("AI 返回 blocks 字段不是数组。")

    ai_blocks = {item.get("block_id"): item for item in ai_blocks_raw if isinstance(item, dict)}
    heuristic_blocks = {item["block_id"]: item for item in heuristic_document["blocks"]}

    merged_blocks: list[dict[str, Any]] = []
    for block in parsed_document.blocks:
        fallback = heuristic_blocks[block.block_id]
        candidate = ai_blocks.get(block.block_id, fallback)
        block_type = candidate.get("block_type")
        level = candidate.get("level")
        description = candidate.get("description") or fallback.get("description", "")

        if block_type not in ALLOWED_BLOCK_TYPES:
            block_type = fallback["block_type"]
            level = fallback["level"]
            classification_source = "heuristic"
        else:
            classification_source = "ai" if block.block_id in ai_blocks else "heuristic"

        if block.physical_type in {"image", "table", "blank"}:
            block_type = "empty" if fallback["block_type"] == "empty" else fallback["block_type"]
            level = None
            classification_source = "system"

        if block_type in HEADING_LEVEL_MAP:
            level = HEADING_LEVEL_MAP[block_type]
        else:
            level = None

        merged_blocks.append(
            {
                "block_id": block.block_id,
                "block_type": block_type,
                "level": level,
                "content": block.content,
                "description": description,
                "classification_source": classification_source,
            }
        )

    document_title = ai_document.get("document_title") or heuristic_document["document_title"]
    return {
        "document_title": document_title,
        "total_block": len(parsed_document.blocks),
        "blocks": merged_blocks,
    }


def _looks_like_title(text: str) -> bool:
    if not text or len(text) > 80:
        return False
    if text.endswith(("。", "！", "？", ".", "!", "?")):
        return False
    return not any(
        matcher(text)
        for matcher in (_is_abstract, _is_keywords, _is_image_caption, _is_table_caption, _is_reference_heading)
    )


def _is_abstract(text: str) -> bool:
    return bool(re.match(r"^(摘要|摘\s*要|Abstract)\s*[:：]?", text, flags=re.IGNORECASE))


def _is_keywords(text: str) -> bool:
    return bool(re.match(r"^(关键词|关键字|Keywords?)\s*[:：]?", text, flags=re.IGNORECASE))


def _is_reference_heading(text: str) -> bool:
    return bool(re.fullmatch(r"(参考文献|References?)", text, flags=re.IGNORECASE))


def _is_table_caption(text: str) -> bool:
    return bool(
        re.match(r"^(表|Table)\s*[\d一二三四五六七八九十]+([-.．][\d一二三四五六七八九十]+)*", text, flags=re.IGNORECASE)
    )


def _is_image_caption(text: str) -> bool:
    return bool(
        re.match(r"^(图|Figure|Fig\.)\s*[\d一二三四五六七八九十]+([-.．][\d一二三四五六七八九十]+)*", text, flags=re.IGNORECASE)
    )


def _detect_heading_level(text: str) -> int | None:
    if not text:
        return None

    if re.match(r"^第[一二三四五六七八九十百千]+[章节部分]\s*", text):
        return 1

    match = re.match(r"^(\d+(?:[.．]\d+){0,2})\s+", text)
    if match:
        dots = len(re.findall(r"[.．]", match.group(1)))
        return min(dots + 1, 3)

    chinese_match = re.match(r"^([一二三四五六七八九十]+)[、.．]\s*", text)
    if chinese_match:
        return 1

    return None
