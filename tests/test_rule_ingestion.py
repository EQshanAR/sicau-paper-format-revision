from thesis_formatter.services.rule_ingestion import RuleIngestionService


def test_rule_ingestion_reads_text_file(tmp_path):
    rule_file = tmp_path / "rules.txt"
    rule_file.write_text("正文 宋体 小四", encoding="utf-8")
    service = RuleIngestionService()
    result = service.ingest_file(rule_file)
    assert result.extracted_text == "正文 宋体 小四"
    assert result.source_type == "text-file"
