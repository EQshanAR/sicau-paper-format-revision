from __future__ import annotations

import json
import os
from typing import Any

from thesis_formatter.models import FormattingSpec, RuleParseResult
from thesis_formatter.services.rule_parser import LocalRuleParser

try:
    from openai import OpenAI
except ImportError:  # pragma: no cover - optional dependency
    OpenAI = None


class AIRuleParser:
    def __init__(self, model: str | None = None) -> None:
        self.model = model or os.getenv("THESIS_FORMATTER_MODEL", "gpt-4.1-mini")
        self.local_parser = LocalRuleParser()

    def is_configured(self) -> bool:
        return bool(OpenAI) and bool(os.getenv("OPENAI_API_KEY"))

    def parse(self, text: str) -> RuleParseResult:
        baseline = self.local_parser.parse(text)
        if not self.is_configured():
            baseline.warnings.append("未配置 OPENAI_API_KEY，已回退到本地规则解析。")
            return baseline

        schema = FormattingSpec.empty().to_dict()
        prompt = (
            "你是论文格式规则解析器。"
            "请从用户给出的规则文本中提取结构化排版规则，"
            "仅返回 JSON，不要解释。"
            f"JSON 模板如下: {json.dumps(schema, ensure_ascii=False)}"
        )
        client = OpenAI()
        try:
            response = client.responses.create(
                model=self.model,
                input=[
                    {"role": "system", "content": prompt},
                    {"role": "user", "content": text},
                ],
                temperature=0.1,
            )
            content = self._extract_text(response)
            payload = json.loads(content)
            spec = FormattingSpec.from_dict(payload)
            return RuleParseResult(
                spec=spec,
                notes=baseline.notes + ["已使用云端模型增强规则解析。"],
                warnings=baseline.warnings,
                source_excerpt=baseline.source_excerpt,
                parser_mode="ai",
            )
        except Exception as exc:  # pragma: no cover - network/runtime dependent
            baseline.warnings.append(f"云端规则解析失败，已回退本地模式: {exc}")
            return baseline

    @staticmethod
    def _extract_text(response: Any) -> str:
        if hasattr(response, "output_text") and response.output_text:
            return response.output_text
        if hasattr(response, "output"):
            fragments: list[str] = []
            for item in response.output:
                for content in getattr(item, "content", []):
                    text = getattr(content, "text", None)
                    if text:
                        fragments.append(text)
            if fragments:
                return "".join(fragments)
        raise ValueError("云端响应中未找到可用文本。")
