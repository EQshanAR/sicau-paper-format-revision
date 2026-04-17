from thesis_formatter.models import DetectedSection, DocumentMap
from thesis_formatter.services.document_map_review_service import DocumentMapReviewService


def test_apply_rows_updates_target_labels_and_missing_sections():
    service = DocumentMapReviewService()
    document_map = DocumentMap(
        sections=[
            DetectedSection(key="cover", label="封面", start_paragraph=0, end_paragraph=0, confidence=0.70),
            DetectedSection(key="body", label="论文正文", start_paragraph=8, end_paragraph=30, confidence=0.95),
        ],
        missing_sections=["中文题名页", "参考文献"],
    )

    rows = service.build_rows(document_map)
    rows[0]["target_label"] = "中文题名页"
    rows[0]["user_confirmed"] = True
    rows[0]["notes"] = "第一页实际是中文题名页"

    updated = service.apply_rows(document_map, rows)

    assert updated.sections[0].key == "chinese-title-page"
    assert updated.sections[0].label == "中文题名页"
    assert updated.sections[0].user_confirmed is True
    assert "第一页实际是中文题名页" in updated.sections[0].notes
    assert "封面" in updated.missing_sections
    assert "中文题名页" not in updated.missing_sections


def test_apply_rows_warns_about_duplicate_targets_and_unconfirmed_rows():
    service = DocumentMapReviewService()
    document_map = DocumentMap(
        sections=[
            DetectedSection(key="cover", label="封面", start_paragraph=0, end_paragraph=0, confidence=0.70),
            DetectedSection(key="committee", label="学位论文答辩委员会名单", start_paragraph=1, end_paragraph=1, confidence=0.80),
        ]
    )

    rows = service.build_rows(document_map)
    rows[0]["target_label"] = "封面"
    rows[0]["user_confirmed"] = True
    rows[1]["target_label"] = "封面"
    rows[1]["user_confirmed"] = False

    updated = service.apply_rows(document_map, rows)

    assert any("多个区块映射到同一章节：封面" in item for item in updated.warnings)
    assert any("仍有未确认的章节映射" in item for item in updated.warnings)
