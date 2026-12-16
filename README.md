# cnki-paper-review-zh

面向中文论文的本地辅助技能，用于解读知网 AIGC 报告、精修学术表达，并检查 Word 修订前后的内容与结构。

## 适用范围

- 默认按用户指定范围润色正文，保护原意、数据、公式、引文、结论和 Word 原有格式。
- 可根据报告图例与标色定位段落；没有报告时也可按指定范围精修。
- 只有明确要求审稿、数据核查或复算时，才进入实证复核流程。
- 材料默认留在本地；工具不能保证检测结果或替代逐段语义核验。

## 安装与使用

将本仓库放入支持 Agent Skills 的客户端技能目录，目录名保持为 `cnki-paper-review-zh`。在支持技能调用的客户端中，按需使用：

`$cnki-paper-review-zh 请根据提供的论文和报告精修正文，保留数据、引文、公式和结论，另存 Word 副本。`

完整工作规则见 [SKILL.md](SKILL.md)。[references/language.md](references/language.md) 提供语言精修参考，[references/evidence.md](references/evidence.md) 说明实证复核，[references/tools.md](references/tools.md) 说明命令、限制与差异判断。

## 本地脚本

需要 Python 3.10 或更新版本。`prose.py` 仅依赖标准库；`review.py` 的 PDF 解析功能需要另行准备 `pdfplumber`。从本仓库目录运行：

```bash
python -X utf8 scripts/review.py --pdf REPORT.pdf
python -X utf8 scripts/prose.py ORIGINAL.docx --slots
python -X utf8 scripts/prose.py ORIGINAL.docx --compare NEW.docx
python -X utf8 scripts/review.py --compare ORIGINAL.docx NEW.docx
```

`prose.py --apply` 使用人工编写的 JSON 和原稿哈希生成新文件；格式与完整示例见 [命令说明](references/tools.md)。脚本的标色、结构及差异检查仅供辅助，复杂文档、公式、引文、语义变化和最终分页仍需人工核对。未经授权不上传论文或报告，也不预测复检分数。
