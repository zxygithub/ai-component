# 台湾交付文档检查示例

## 快速开始

### 1. 安装依赖

```bash
pip install python-docx opencc-python-reimplemented
```

### 2. 命令行使用

```bash
# 检查单个文件
python ~/.hermes/skills/document-processing/taiwan-doc-review/scripts/check_taiwan_doc.py document.docx

# 检查多个文件
python ~/.hermes/skills/document-processing/taiwan-doc-review/scripts/check_taiwan_doc.py *.docx

# 检查并保存报告
python ~/.hermes/skills/document-processing/taiwan-doc-review/scripts/check_taiwan_doc.py document.docx -o report.txt

# 生成JSON格式报告
python ~/.hermes/skills/document-processing/taiwan-doc-review/scripts/check_taiwan_doc.py document.docx -f json -o report.json

# 生成修改计划
python ~/.hermes/skills/document-processing/taiwan-doc-review/scripts/check_taiwan_doc.py document.md --plan-only -o plan.txt
```

### 3. Python 脚本使用

```python
from pathlib import Path
import sys

# 添加脚本路径
sys.path.insert(0, str(Path.home() / '.hermes/skills/document-processing/taiwan-doc-review/scripts'))

from check_taiwan_doc import review_document, generate_report, review_and_generate_plan

# 检查文档
issues = review_document('document.docx')

# 生成报告
report = generate_report(issues, 'text')
print(report)

# 生成修改计划
issues, plans, plan_text = review_and_generate_plan('document.md')
print(plan_text)
```

## 检查项目说明

### 1. 语言检查

- **简体中文检测**: 检测文档中是否包含简体中文字符
- **术语检查**: 检查是否使用了大陆术语而非台湾术语

### 2. 章节序号检查

- **层级匹配**: 确保序号层级与标题层级一致
- **连续性**: 检查同级章节序号是否连续

### 3. 图表序号检查

- **格式规范**: 检查图表标题格式是否符合规范
- **连续性**: 检查图表序号是否连续

### 4. 引用一致性检查

- **引用存在性**: 确保引用的章节、图表存在
- **序号一致**: 确保引用的序号与定义的序号一致

### 5. 代码排版检查

- **代码块闭合**: 检查代码块是否正确闭合
- **语言标签**: 检查代码块是否缺少语言标签
- **行内代码**: 检查行内代码格式是否正确

### 6. 标题格式一致性检查

- **字体大小**: 检查同级标题的字体大小是否一致
- **样式**: 检查同级标题的样式是否一致

### 7. 标点符号检查

- **中文标点**: 检查中文上下文是否使用了英文标点

### 8. 日期格式检查

- **格式规范**: 检查日期格式是否符合台湾习惯

## 输出示例

```
============================================================
台湾交付文档检查报告
============================================================

总计: 15 个问题
  严重: 3
  警告: 8
  信息: 4

【语言检查】 (5 个问题)
----------------------------------------
  行42: 检测到简体中文: "软件"
    -> 建议替换为繁体: "軟體"
  行78: 检测到简体中文: "数据"
    -> 建议替换为繁体: "資料"
  ...

【术语检查】 (4 个问题)
----------------------------------------
  行56: 术语不符: "服务器" -> "伺服器"
    -> 建议使用台湾术语: "伺服器"
  ...

【章节序号】 (2 个问题)
----------------------------------------
  行12: 序号不连续: "1.2" -> "1.4"
  ...

【引用检查】 (3 个问题)
----------------------------------------
  行89: 图引用不存在: "圖 3.1"
  ...
```

## 修改计划示例

```
# 文档检查修改计划

## 检查摘要
- 文档: document.md
- 总问题数: 26
- 严重: 2, 警告: 24, 信息: 0

## 修改项目

### 1. [严重] 语言检查
**问题**: 检测到简体中文 "文件" (行36)
**修改**: "文件" → "檔案"
**位置**: 第36行

### 2. [警告] 代码排版
**问题**: 代码块缺少语言标签 (行62)
**修改**: 添加语言标签 ```bash
**位置**: 第62行

---

## 执行选项
1. 全部修改 (y)
2. 选择性修改 (s)
3. 取消 (n)
```

## 自定义术语表

如果需要添加自定义术语，可以修改术语表：

```python
# 在 check_taiwan_doc.py 中添加
CUSTOM_TERMS = {
    '自定义术语1': '台灣對應術語1',
    '自定义术语2': '台灣對應術語2',
}

# 然后在 check_taiwan_terms 函数中使用
def check_custom_terms(text: str, line: int = None) -> List[Issue]:
    issues = []
    for mainland, taiwan in CUSTOM_TERMS.items():
        if mainland != taiwan and mainland in text:
            issues.append(Issue(
                category='自定义术语',
                severity=IssueSeverity.WARNING,
                message=f'术语不符: "{mainland}" -> "{taiwan}"',
                line=line,
                suggestion=f'建议使用: "{taiwan}"'
            ))
    return issues
```

## 常见问题

### Q: 如何处理简体转繁体后的术语问题？

A: 简单的简繁转换可能产生不符合台湾习惯的术语。建议：
1. 先进行简繁转换
2. 再进行术语替换
3. 最后进行人工校对

### Q: 如何扩展检查规则？

A: 可以通过以下方式扩展：
1. 在 `TW_IT_TERMS` 字典中添加新术语
2. 创建自定义检查函数
3. 修改 `review_document` 函数调用新检查

### Q: 如何处理特殊领域的文档？

A: 建议：
1. 创建领域特定的术语表
2. 根据领域需求调整检查规则
3. 进行人工校对

## 注意事项

1. 本工具提供自动化检查，但不能完全替代人工校对
2. 术语检查基于预定义词表，可能需要根据具体项目扩展
3. 格式检查依赖文档结构，对于复杂格式可能需要调整
4. 建议在文档定稿前使用本工具进行检查

## 相关资源

- 台湾IT术语对照表: `references/tw-it-terms.md`
- 代码排版与标题格式检查技术: `references/code-and-heading-checking.md`
- 检查脚本: `scripts/check_taiwan_doc.py`
- 技能文档: `SKILL.md`
