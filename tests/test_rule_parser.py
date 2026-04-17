from thesis_formatter.services.rule_parser import LocalRuleParser


def test_rule_parser_extracts_basic_layout_and_styles():
    parser = LocalRuleParser()
    result = parser.parse(
        """
        论文采用 A4 纸，上2.5厘米，下2.5厘米，左3.0厘米，右3.0厘米。
        正文 宋体 小四 1.5倍行距 首行缩进2字符。
        一级标题 黑体 三号 加粗 居中。
        参考文献 宋体 五号 1.5倍行距 悬挂缩进0.74厘米。
        页码置于页脚居中，目录显示三级标题。
        """
    )

    spec = result.spec
    assert spec.page_setup["paper_size"] == "A4"
    assert spec.page_setup["margins_cm"]["left"] == 3.0
    assert spec.body_styles["body"]["font_name"] == "宋体"
    assert spec.body_styles["body"]["font_size_pt"] == 12.0
    assert spec.title_styles["heading_1"]["font_name"] == "黑体"
    assert spec.references["hanging_indent_cm"] == 0.74
    assert spec.headers_footers["page_number"]["position"] == "footer"
    assert spec.toc["levels"] == 3


def test_rule_parser_extracts_structured_thesis_guide_rules():
    parser = LocalRuleParser()
    result = parser.parse(
        """
        中文摘要另页右页开始，标题为“摘要”，用黑体三号字，居中书写，单倍行距。
        内容用小四号宋体字书写，两端对齐。
        章标题（一级标题）
        采用三号字居中书写，中文采用黑体，英文和数字采用 Arial，单倍行距，段后空18磅。
        二级标题
        采用小三号字居左书写，中文采用黑体，英文和数字采用 Arial，行距为固定值20磅，段前空12磅，段后空6磅。
        三级标题
        采用四号字居左书写，中文采用黑体，英文和数字采用 Arial，行距为固定值20磅，段前空12磅，段后空6磅。
        论文正文部分
        采用小四号宋体，英文采用 Times New Roman，两端对齐，首行缩进2个字符，1.5倍行距。
        参考文献的正文部分用五号字，中文用宋体，英文和数字用 Times New Roman，行距固定值20磅，悬挂缩进0.74厘米。
        从中文摘要开始，页面设置为：上2.5厘米，下2.5厘米，左3.0厘米，右3.0厘米。
        页眉与页码从摘要开始设置，页码置于页脚部分。
        """
    )

    spec = result.spec
    assert spec.page_setup["margins_cm"] == {"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 3.0}
    assert spec.title_styles["heading_1"]["font_size_pt"] == 16.0
    assert spec.title_styles["heading_1"]["alignment"] == "center"
    assert spec.title_styles["heading_1"]["space_after_pt"] == 18.0
    assert spec.title_styles["heading_2"]["font_size_pt"] == 15.0
    assert spec.title_styles["heading_2"]["line_spacing"] == 20.0
    assert spec.title_styles["heading_2"]["space_before_pt"] == 12.0
    assert spec.title_styles["heading_3"]["font_size_pt"] == 14.0
    assert spec.body_styles["body"]["font_name"] == "宋体"
    assert spec.body_styles["body"]["font_size_pt"] == 12.0
    assert spec.body_styles["body"]["first_line_chars"] == 2.0
    assert spec.body_styles["abstract"]["font_name"] == "宋体"
    assert spec.body_styles["abstract"]["font_size_pt"] == 12.0
    assert spec.body_styles["abstract"]["alignment"] == "justify"
    assert spec.references["font_size_pt"] == 10.5
    assert spec.references["line_spacing"] == 20.0
    assert spec.references["hanging_indent_cm"] == 0.74
    assert spec.headers_footers["page_number"]["position"] == "footer"


def test_rule_parser_handles_fixed_line_spacing_and_spacing_tokens():
    parser = LocalRuleParser()
    result = parser.parse(
        """
        二级标题
        采用小三号字居左书写，中文采用黑体，行距为固定值20磅，段前空12磅，段后空6磅。
        三级标题
        采用四号字居左书写，中文采用黑体，行距为固定值20磅，段前空12磅，段后空6磅。
        论文正文部分
        采用小四号宋体，两端对齐。
        """
    )

    spec = result.spec
    assert spec.title_styles["heading_2"]["space_before_pt"] == 12.0
    assert spec.title_styles["heading_2"]["line_spacing"] == 20.0
    assert spec.title_styles["heading_3"]["space_before_pt"] == 12.0
    assert spec.title_styles["heading_3"]["line_spacing"] == 20.0


def test_rule_parser_uses_guideline_source_as_baseline_when_text_is_sparse():
    parser = LocalRuleParser()
    result = parser.parse("建议目录自动生成。")

    spec = result.spec
    assert spec.document_structure["sections"][6] == "目录"
    assert spec.page_regimes["toc"]["number_format"] == "lower-roman"
    assert spec.body_styles["body"]["line_spacing"] == 1.5
    assert spec.content_rules["abstract_word_count"]["report_only"] is True


def test_rule_parser_only_overrides_explicit_values_from_user_rule_text():
    parser = LocalRuleParser()
    result = parser.parse("页码置于页脚居中，目录显示三级标题。")

    spec = result.spec
    assert spec.headers_footers["page_number"]["alignment"] == "center"
    assert spec.toc["levels"] == 3
    assert spec.page_setup["margins_cm"]["left"] == 3.0
    assert spec.page_regimes["body"]["number_format"] == "arabic"
