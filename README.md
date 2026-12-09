# 投标文件审查 Skill

对照招标文件逐条审查投标文件，记录两侧证据、页码和修改建议。标准审查覆盖初审、复审、终审和全面审查。技术响应偏离及评分核查由用户明确提出时执行。

把整个 `review-bid-documents` 文件夹放入支持 Skills 的工具中。提交招标文件、投标文件和审查范围，例如“做复审，逐条核对响应页码”或“检查技术偏离表并核查评分佐证”。终审需要核对改动时，再提供签章前已确认的内容版。[审查入口](SKILL.md) · [扣子搭建说明](references/coze-workflow.md)

## 试用报告

选择一个随包虚构结果。[标准审查](references/sample-output.json) · [技术偏离](references/sample-output-technical.json) · [评分核查](references/sample-output-scoring.json)

```shell
python -m pip install python-docx
python scripts/validate_payload.py references/sample-output.json
python scripts/generate_report.py --input references/sample-output.json --output demo-report.docx
```

脚本校验和渲染已有结果。原始文件解析、OCR 和模型审查由运行环境提供。
