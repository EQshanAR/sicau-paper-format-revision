from thesis_formatter.models import FormattingSpec, RuleTemplate
from thesis_formatter.services.template_store import TemplateStore


def test_template_store_roundtrip(tmp_path):
    store = TemplateStore(directory=tmp_path)
    template = RuleTemplate.create(name="测试模板", spec=FormattingSpec.empty())
    store.save(template)

    items = store.list_templates()
    assert len(items) == 1
    loaded = store.load(template.template_id)
    assert loaded.name == "测试模板"

    duplicated = store.duplicate(template.template_id, "测试模板-copy")
    assert duplicated.name.endswith("copy")
    assert len(store.list_templates()) == 2

    store.delete(template.template_id)
    assert len(store.list_templates()) == 1
