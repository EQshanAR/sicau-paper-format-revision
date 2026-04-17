# 学校指南规范真源模块设计

## 背景

当前项目的学校指南规则分散在多个位置：

- [models.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py) 中的 `FormattingSpec` 默认值
- [rule_parser.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/rule_parser.py) 中的默认解析结果和若干规则推断
- [word_com_service.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py) 中的执行层硬编码
- [guide-v18-gap-analysis.md](E:/codex/geshixiugai/thesis_formatter/output/reports/guide-v18-gap-analysis.md) 中的人工差距总结

新得到的学校指南结构化文本 [scau-guide-core-chapters.txt](E:/codex/geshixiugai/external/opendataloader-pdf-runtime/output/guide-local/scau-guide-core-chapters.txt) 覆盖更完整，适合成为项目内的正式规则源。

当前问题不是“规则不存在”，而是“规则没有唯一真源”。这导致：

- 默认模板与执行逻辑可能不一致
- 旧规则摘要和新指南原文难以统一维护
- 新增规则时容易继续散落到执行代码中
- 测试只能验证现象，难以验证规则本身是否正确

## 目标

建立一个项目内的“学校指南规范真源模块”，并让现有格式化主流程直接受这套规则驱动。

本轮目标只覆盖“已有页面的格式化与校验规则驱动”，不自动补齐用户未提供内容的前置页、致谢、作者简历正文内容。

内容性要求只进入校验和最终报告，不直接改写原文内容。例如中文摘要字数不足、章节结构不完整、参考文献条目内容本身不规范等，只在报告中提示，不自动重写文本。

## 非目标

- 不在本轮实现完整前置页内容生成
- 不在本轮重写整套 AI 规则解析架构
- 不把运行时全文指南解析作为正式主链路
- 不把规则真源做成数据库或外部配置系统
- 不根据字数、语义、论证完整性等内容性规则自动改写正文、摘要或参考文献内容

## 方案选择

选择“规范真源模块”方案，而不是继续在多个文件中手工同步规则。

理由：

1. 新提取规则已经足够完整，可以支撑集中建模。
2. 项目当前已经有 `FormattingSpec` 作为统一结构，适合把规范真源映射进去。
3. 执行层 `WordCOMService` 已经具备多数能力，主要缺的是明确规则驱动，而不是完全缺失实现。

## 总体设计

### 1. 新增规范真源模块

新增模块：

- [school_guideline_rules.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/school_guideline_rules.py)

该模块负责：

- 保存学校指南的正式默认结构与样式规则
- 提供统一访问函数，例如：
  - `guideline_section_order()`
  - `guideline_page_regimes()`
  - `guideline_title_styles()`
  - `guideline_body_styles()`
  - `guideline_caption_rules()`
  - `guideline_reference_rules()`
  - `guideline_content_rules()`
  - `build_default_guideline_spec()`

规则来源以 [scau-guide-core-chapters.txt](E:/codex/geshixiugai/external/opendataloader-pdf-runtime/output/guide-local/scau-guide-core-chapters.txt) 为准，并参考现有 OCR 文本做交叉校验。

### 2. FormattingSpec 切换到真源默认值

修改 [models.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py)：

- 去掉或最小化散落的默认常量函数
- 让 `FormattingSpec.empty()` 和各默认字段从新模块取值
- 补充当前缺失但已在学校指南中明确出现的规则字段，例如：
  - 目录缩进层级
  - 英文摘要标题和关键词样式
  - 脚注样式
  - 表注样式
  - 正文内容规范与符号/单位规范

目标是：默认创建的 `FormattingSpec` 就是“学校指南版”的完整初始规范，而不是零散经验值的集合。

### 3. 规则解析器改为“真源 + 覆盖”

修改 [rule_parser.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/rule_parser.py)：

- 基线不再从 `FormattingSpec.empty().to_dict()` 的散乱默认值出发，而是从“规范真源构建的 spec”出发
- 解析逻辑继续保留，但职责改成：
  - 从用户导入文本中提取明确覆盖项
  - 只覆盖已有真源中对应字段
  - 不再隐式发明未在真源中定义的结构

这样用户导入规则会成为“学校默认规范上的偏差覆盖”，而不是重新拼一套规则。

### 4. 执行层受真源字段驱动

修改 [word_com_service.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py)，重点让以下逻辑直接读取新规范字段：

- 目录样式与层级缩进
- 中英文摘要与关键词段落样式
- 一级标题段后 18 磅
- 正文 1.5 倍行距
- 页脚距边界 1.5 cm
- 图题/表题/表注/脚注样式
- 图题双语格式和按章编号
- 参考文献与第三章顺序编码制的基础要求
- 第四章中正文符号/单位的基础正规化逻辑

本轮不追求把第四章所有内容规范全部自动化执行，而是先把可稳定落地的格式与符号规则接入正式链路。

凡是带有明显内容判断性质的要求，例如摘要字数、章节是否完整、内容是否对应、中英文摘要语义一致性等，本轮统一落到预检和最终报告，不进入自动改文逻辑。

## 数据边界

规范真源将分成两类：

### A. 直接驱动格式化的硬规则

例如：

- 页边距、页眉、页码
- 标题字号、字体、段前后
- 正文行距、首行缩进
- 摘要/关键词格式
- 图题/表题/表注/脚注样式
- 参考文献段落样式

### B. 只做校验或提示的内容规则

例如：

- 中文摘要 500-800 字
- 正文应以“结论及主要创新点”或展望结束
- 图题需中英文对照
- 参考文献只列正文引用过的文献
- 单位、符号的标准化约束

这类规则本轮先进入 spec 和校验层，不要求全部自动重写内容。

更严格地说，这类规则默认只产生“问题发现”和“报告提示”，除非后续另行批准，不自动修改用户原文内容。

## 实现范围

### 本轮必须完成

1. 新增规范真源模块并纳入默认 spec。
2. 将规则解析器切到“真源 + 覆盖”模式。
3. 将已有可落地的格式规则驱动到 `WordCOMService`。
4. 增加针对新规则的单元测试和格式化回归测试。

### 本轮可接受的限制

1. 不自动生成用户未提供信息的前置页内容。
2. 不完整实现第三章所有参考文献著录细则的自动重写。
3. 不完整实现第四章所有正文内容语义规范。
4. 内容性规则一律允许报告提示，但不自动修文。

## 测试策略

### 单元测试

修改或新增：

- [test_models.py](E:/codex/geshixiugai/thesis_formatter/tests/test_models.py)
- [test_rule_parser.py](E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py)

验证点：

- 默认 spec 是否来自规范真源
- 新规则字段是否存在且值正确
- 本地规则解析是否以真源为基线再做覆盖

### 执行层测试

修改或新增：

- [test_word_com_service.py](E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py)
- [test_word_com_service_formatting.py](E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py)

验证点：

- 目录样式与层级格式
- 摘要/关键词/英文摘要样式
- 一级标题段后 18 磅
- 正文 1.5 倍行距
- 页脚 1.5 cm
- 图题/表题/表注/脚注样式受新规则驱动

### 回归验证

运行：

- `pytest -q`
- `python -m compileall src`

必要时对样本文档重新输出一版 `docx/pdf` 做抽样复核。

## 风险与应对

### 风险 1：历史乱码常量影响规则对齐

现有源码里仍有不少乱码字符串常量，尤其在 [models.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py) 和 [rule_parser.py](E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/rule_parser.py)。

应对：

- 本轮优先把和正式规则源相关的常量替换为正常中文
- 不做无关全仓大扫除，但会清理接入路径上的关键乱码

### 风险 2：规则字段增加后执行层未完全读取

如果只扩了 spec，执行层不消费这些字段，就会形成“假接入”。

应对：

- 每增加一类新规则，必须配一条执行层测试
- 测试覆盖行为而不是仅覆盖数据结构

### 风险 3：把内容规范误当成格式规范自动改写

第四章有不少内容规范并不适合无脑自动修改。

应对：

- 只将可明确结构化的规则自动化
- 其余内容规范先进入校验或报告层

## 验收标准

满足以下条件视为本轮完成：

1. 项目内存在统一的学校指南规范真源模块。
2. `FormattingSpec` 默认值和本地规则解析都以该真源为基线。
3. 现有格式化流程可直接受新规则驱动，而不是依赖旧硬编码默认值。
4. 关键样式项已有自动化测试覆盖。
5. 全量测试通过，且没有新增明显回归。
