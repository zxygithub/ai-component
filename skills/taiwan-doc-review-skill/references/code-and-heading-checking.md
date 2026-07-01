# 代码排版与标题格式检查技术

## 代码块检查

### 1. 代码块闭合检查

```python
def check_code_block_closure(text: str) -> bool:
    """检查代码块是否正确闭合"""
    code_block_count = text.count('```')
    return code_block_count % 2 == 0
```

### 2. 代码块语言标签检查

```python
VALID_LANGUAGE_TAGS = {
    'python', 'py', 'javascript', 'js', 'typescript', 'ts',
    'java', 'c', 'cpp', 'sql', 'bash', 'shell', 'json', 'yaml',
}

def check_language_tag(code_block_start: str) -> str:
    match = re.match(r'^```(\w+)', code_block_start.strip())
    if match:
        lang = match.group(1).lower()
        return 'valid' if lang in VALID_LANGUAGE_TAGS else 'unknown'
    return 'missing'
```

### 3. 行内代码检查

```python
def check_inline_code(text: str) -> List[str]:
    issues = []
    backtick_count = text.count('`')
    if backtick_count % 2 != 0:
        issues.append('行内代码未正确闭合')
    inline_codes = re.findall(r'`([^`]*)`', text)
    for code in inline_codes:
        if not code.strip():
            issues.append('行内代码内容为空')
        if code.startswith(' ') or code.endswith(' '):
            issues.append(f'行内代码包含前后空格')
    return issues
```

## 标题格式一致性检查

### 1. 按级别分组标题

```python
def group_headings_by_level(paragraphs):
    level_groups = {}
    for para in paragraphs:
        level = para.get('level', 0)
        if level > 0:
            if level not in level_groups:
                level_groups[level] = []
            level_groups[level].append(para)
    return level_groups
```

### 2. 检查字体大小一致性

```python
def check_font_size_consistency(headings):
    issues = []
    font_sizes = set()
    for heading in headings:
        if 'font_size' in heading:
            font_sizes.add(heading['font_size'])
    if len(font_sizes) > 1:
        issues.append(f'字体大小不一致: {font_sizes}')
    return issues
```

## 修改计划（PLAN）生成

### 1. 修改计划数据结构

```python
@dataclass
class FixPlan:
    issue: Issue
    action: str
    old_text: Optional[str] = None
    new_text: Optional[str] = None
    confirmed: bool = False
```

### 2. 根据问题类型生成修复建议

```python
def generate_fix_suggestion(issue: Issue) -> FixPlan:
    plan = FixPlan(issue=issue, action=issue.suggestion or "需要手动检查")
    
    if issue.category == '语言检查' and '简体中文' in issue.message:
        match = re.search(r'"(.+?)"', issue.message)
        if match:
            simplified = match.group(1)
            if simplified in SIMPLIFIED_MARKERS:
                traditional = SIMPLIFIED_MARKERS[simplified]
                plan.action = f'替换: "{simplified}" → "{traditional}"'
                plan.old_text = simplified
                plan.new_text = traditional
    
    elif issue.category == '术语检查' and '术语不符' in issue.message:
        match = re.search(r'"(.+?)" -> "(.+?)"', issue.message)
        if match:
            plan.old_text = match.group(1)
            plan.new_text = match.group(2)
            plan.action = f'替换术语: "{match.group(1)}" → "{match.group(2)}"'
    
    elif issue.category == '代码排版':
        if '缺少语言标签' in issue.message:
            plan.action = '添加语言标签'
        elif '未正确闭合' in issue.message:
            plan.action = '添加缺失的```闭合标记'
    
    return plan
```

## 注意事项

1. 代码块检查需要在整个文档上运行，而不是在单个段落上运行
2. 标题格式检查需要按级别分组后分别检查
3. 修改计划应该清晰地展示问题、位置和修复建议
4. 用户确认是必须的步骤，除非用户明确要求自动修复
