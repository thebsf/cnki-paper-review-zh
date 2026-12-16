# 本地命令

从技能目录调用。这里的 python 指本机已验证的 Python 3.10+ 解释器。Windows 中文文件建议加 -X utf8。扫描输出包含文稿内容，临时文件仅留在本地。

```text
python -X utf8 scripts/review.py --pdf REPORT.pdf
python -X utf8 scripts/prose.py ORIGINAL.docx --slots
python -X utf8 scripts/prose.py ORIGINAL.docx --apply changes.json --output NEW.docx --term 常住人口 --term 户籍人口
python -X utf8 scripts/prose.py ORIGINAL.docx --compare NEW.docx --term 常住人口 --term 户籍人口
python -X utf8 scripts/review.py --compare ORIGINAL.docx NEW.docx
```

- 第一条按需使用，未识别 PDF 时查看原页。首页片段可能延续到第 2 页。报告中的图例、统计数及原文位置优先。
- 第二条不带 --slots 仅列正文候选段、首句节选、文字槽编号和复读提示。带 --slots 同时输出每个可编辑节点原文。段号从 1 起，直接按正文层 w:p 排序，空段计数，表格不计。槽号是原始 document.xml 的 w:t 节点从 0 起的下标。勿跨槽移动数字、字母变量或引文。正文识别是辅助，回看全文和前后段，不把作者、标题、关键词、引文、脚注、题录等当作改写对象。
- 编辑者生成本地 UTF-8 JSON，只列要修改的槽。sha256 使用扫描返回的原稿哈希，replacements 的键为槽号字符串，值为该槽完整新文字。下面的槽号仅为格式示例。

```json
{
  "sha256": "从本次扫描原样复制",
  "replacements": {"12": "河西的站点分布较为集中。"}
}
```

- --apply 只在结构检查通过后排他创建新文件，既有输出不会覆盖。--term 可重复传入本篇锁定的中文专名、指标或单位。输出路径已经存在就另取名称。仅适用于普通 Word DOCX。术语跨槽、引文域、复杂文本框、修订段、特殊命名空间、异常 XML 或欠规范格式需单独处理。优先保护复杂片段，不能整段清空。
- blocked 非空时退出码 2。查看被拦截的段、槽及原因，恢复误改的专名、单位、数字、算式符号或格式。新增部件、Word 自动重新保存的元数据和 XML 重排也可能触发严格对比。只在确证来源后解释差异。不要强制绕过或自行改写原稿。
- changed 是修改段落。review 为人工复核提示，包括数值上下文、限定语变化、引号或书名号变化。对每条看原句和新句再决定。命中不等于错误，空列表也不意味着语义相同。程序只能识别常见的数字、符号、单位及明确指定的词；核对中文数词、跨节点组合、样本分母、主客体、否定、时间和因果仍靠逐段复读。不要把提示数量解释为分数。最后检查 Word 实际分页。