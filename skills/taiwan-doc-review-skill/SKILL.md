---
name: taiwan-doc-review
title: 台湾交付文档质量检查
description: >
  检查对台湾交付的Word (.docx) 和 Markdown (.md) 文档的质量。
  包括：繁体中文验证、台湾IT专业术语检查、章节/图表序号一致性、
  引用完整性检查、格式一致性等。
  适用于软件交付文档、技术规范、用户手册等对台交付材料。
triggers:
  - 检查台湾文档
  - 台湾交付文档检查
  - 繁体中文检查
  - 文档质量检查
  - 台湾术语检查
  - 章节序号检查
  - 图表序号检查
  - 引用一致性检查
---

# 台湾交付文档质量检查

## ⚠️ 重要：本 Skill 是必须执行的检查清单

**这不是参考文档，而是必须逐项执行的检查清单。**

执行本 skill 时，必须严格按照以下顺序完成所有检查步骤，**不得跳过任何一项**：

1. ✅ 文件名检查（Phase 1）
2. ✅ 语言检查（Phase 2）
3. ✅ 术语检查（Phase 3）
4. ✅ 章节序号检查（Phase 4）
5. ✅ 图表序号检查（Phase 5）
6. ✅ 引用一致性检查（Phase 6）
7. ✅ 标点符号检查（Phase 7）
8. ✅ 代码排版检查（Phase 8）
9. ✅ 标题格式一致性检查（Phase 9）
10. ✅ 目录索引检查（Phase 10）
11. ✅ Word文档图表居中检查（Phase 11，仅.docx文件）
12. ✅ 生成检查报告
13. ✅ 生成修改计划（PLAN）
14. ✅ 等待用户确认后再修改

**执行规则：**
- 每次执行检查时，必须从 Phase 1 到 Phase 11 完整执行
- 文件名检查（Phase 1）不需要读取文件内容，只需要检查文件名本身
- 即使某个检查项没有发现问题，也必须记录"已检查，无问题"
- 最终报告必须包含所有检查项的结果
- 不得因为"看起来简单"或"可能没问题"而跳过任何检查项

## 概述

本文档用于检查对台湾地区交付的文档质量，确保文档符合当地语言习惯、专业术语使用正确、文档结构规范。

## 概述

检查对台湾地区交付的 Word (.docx) 和 Markdown (.md) 文档质量。涵盖语言、术语、结构、格式四大维度。

**核心工作流原则：先展示问题，后修改文档。** 默认模式下只生成检查报告和修改计划（PLAN），不修改源文件。只有用户明确确认后才执行修改，除非用户在调用时明确指定 `--auto-fix` 或 `--interactive` 模式。

## 前置条件

```bash
pip install python-docx opencc-python-reimplemented
```

## 检查项目总览

| 检查类别 | 检查项 | 优先级 |
|---------|--------|--------|
| 语言检查 | 繁体中文验证、简繁混用检测 | P0 |
| 术语检查 | 台湾IT专业术语验证 | P0 |
| 结构检查 | 章节序号连续性、层级规范 | P1 |
| 图表检查 | 图表序号连续性、标题规范 | P1 |
| 引用检查 | 引用源存在性、序号一致性 | P1 |
| 格式检查 | 字体字号、段落格式一致性 | P2 |
| 其他检查 | 日期/数字格式、标点符号 | P2 |

## Phase 1: 文档解析

### 1.1 Word 文档解析

```python
from docx import Document
import re

def parse_docx(file_path):
    """解析Word文档，提取结构化内容"""
    doc = Document(file_path)
    
    result = {
        'paragraphs': [],
        'tables': [],
        'images': [],
        'sections': []
    }
    
    # 提取段落
    for i, para in enumerate(doc.paragraphs):
        result['paragraphs'].append({
            'index': i,
            'text': para.text,
            'style': para.style.name if para.style else None,
            'level': get_heading_level(para),
            'has_numbering': bool(re.match(r'^[\d一二三四五六七八九十]+[\.、]', para.text.strip()))
        })
    
    # 提取表格
    for i, table in enumerate(doc.tables):
        rows = []
        for row in table.rows:
            cells = [cell.text for cell in row.cells]
            rows.append(cells)
        result['tables'].append({
            'index': i,
            'rows': rows,
            'caption': find_table_caption(doc, table)
        })
    
    # 提取图片（通过XML）
    result['images'] = extract_images_info(doc)
    
    return result

def get_heading_level(para):
    """获取标题层级"""
    if para.style and para.style.name.startswith('Heading'):
        try:
            return int(para.style.name.replace('Heading ', ''))
        except:
            return 0
    return 0

def find_table_caption(doc, target_table):
    """查找表格标题（通常在表格前一段）"""
    # 实现略
    pass

def extract_images_info(doc):
    """提取图片信息"""
    # 实现略
    pass
```

### 1.2 Markdown 文档解析

```python
import re

def parse_markdown(file_path):
    """解析Markdown文档"""
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    lines = content.split('\n')
    
    result = {
        'sections': [],
        'tables': [],
        'images': [],
        'references': []
    }
    
    current_section = None
    
    for i, line in enumerate(lines):
        # 检测标题
        heading_match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if heading_match:
            level = len(heading_match.group(1))
            title = heading_match.group(2)
            result['sections'].append({
                'line': i,
                'level': level,
                'title': title,
                'has_numbering': bool(re.match(r'^[\d一二三四五六七八九十]+[\.、]', title))
            })
        
        # 检测图片引用
        img_match = re.findall(r'!\[(.*?)\]\((.*?)\)', line)
        for alt, url in img_match:
            result['images'].append({
                'line': i,
                'alt': alt,
                'url': url
            })
        
        # 检测表格（简单检测）
        if line.strip().startswith('|'):
            # 表格检测逻辑
            pass
    
    return result
```

## Phase 2: 繁体中文检查

### 2.1 简繁混用检测

```python
from opencc import OpenCC

# 初始化转换器
cc_s2t = OpenCC('s2t')  # 简体到繁体
cc_t2s = OpenCC('t2s')  # 繁体到简体

# 常见简体特征词（繁体中不应出现）
SIMPLIFIED_MARKERS = [
    '软件', '程序', '数据', '网络', '系统', '配置', '设置',
    '用户', '文件', '信息', '服务', '功能', '接口', '模块'
]

# 对应的繁体词
TRADITIONAL_COUNTERPARTS = {
    '软件': '軟體',
    '程序': '程式',
    '数据': '資料',
    '网络': '網路',
    '系统': '系統',
    '配置': '設定',
    '设置': '設定',
    '用户': '使用者',
    '文件': '檔案',
    '信息': '資訊',
    '服务': '服務',
    '功能': '功能',  # 相同
    '接口': '介面',
    '模块': '模組'
}

def check_simplified_chinese(text):
    """检查文本中是否包含简体中文"""
    issues = []
    
    for simplified, traditional in TRADITIONAL_COUNTERPARTS.items():
        if simplified in text:
            issues.append({
                'type': 'simplified_detected',
                'original': simplified,
                'expected': traditional,
                'context': text[max(0, text.index(simplified)-20):text.index(simplified)+20+len(simplified)]
            })
    
    return issues

def validate_traditional_chinese(text):
    """验证文本是否为纯繁体中文"""
    # 检查是否包含简体中文字符
    simplified_chars = set()
    traditional_chars = set()
    
    # 这里需要一个完整的简繁字对照表
    # 可以使用 opencc 的内置词典
    pass
```

### 2.2 繁体中文专业术语验证

```python
# 台湾IT专业术语对照表（大陆术语 -> 台湾术语）
TW_IT_TERMS = {
    # 基础概念
    '服务器': '伺服器',
    '数据库': '資料庫',
    '操作系统': '作業系統',
    '笔记本电脑': '筆記型電腦',
    '台式电脑': '桌上型電腦',
    '手机': '手機',  # 相同
    '平板': '平板',  # 相同
    
    # 网络相关
    '路由器': '路由器',  # 相同
    '交换机': '交換器',
    '防火墙': '防火牆',
    '域名': '網域',
    '网址': '網址',
    '带宽': '頻寬',
    '下载': '下載',
    '上传': '上傳',
    
    # 软件开发
    '代码': '程式碼',
    '编程': '程式設計',
    '程序员': '程式設計師',
    '软件': '軟體',
    '固件': '韌體',
    '驱动程序': '驅動程式',
    '插件': '外掛',
    '开源': '開源',
    '闭源': '閉源',
    
    # 数据相关
    '数据': '資料',
    '大数据': '大資料',
    '云计算': '雲端運算',
    '人工智能': '人工智慧',
    '机器学习': '機器學習',
    '深度学习': '深度學習',
    
    # 界面相关
    '界面': '介面',
    '用户界面': '使用者介面',
    '图形界面': '圖形介面',
    '命令行': '命令列',
    '窗口': '視窗',
    
    # 存储相关
    '硬盘': '硬碟',
    '内存': '記憶體',
    '闪存': '快閃記憶體',
    'U盘': '隨身碟',
    '移动硬盘': '外接硬碟',
    
    # 办公相关
    '电子表格': '試算表',
    '演示文稿': '簡報',
    '文档': '文件',
    '幻灯片': '投影片',
    
    # 网络服务
    '网站': '網站',
    '网页': '網頁',
    '浏览器': '瀏覽器',
    '搜索引擎': '搜尋引擎',
    
    # 安全相关
    '密码': '密碼',
    '加密': '加密',  # 相同
    '解密': '解密',  # 相同
    '认证': '驗證',
    '授权': '授權',
    '漏洞': '漏洞',  # 相同
    '攻击': '攻擊',  # 相同
    
    # 其他常见术语
    '笔记本': '筆記型電腦',
    '鼠标': '滑鼠',
    '键盘': '鍵盤',
    '显示器': '螢幕',
    '打印机': '印表機',
    '扫描仪': '掃描器',
    '摄像头': '攝影機',
    '耳机': '耳機',
    '音箱': '喇叭',
    '电源': '電源',
    '电池': '電池',
    '充电': '充電',  # 相同
    '蓝牙': '藍牙',  # 相同
    '无线': '無線',  # 相同
    '有线': '有線',  # 相同
    '信号': '訊號',
    '频道': '頻道',
    '广播': '廣播',  # 相同
    '直播': '直播',  # 相同
}

def check_taiwan_terms(text):
    """检查文本中的术语是否符合台湾用法"""
    issues = []
    
    for mainland, taiwan in TW_IT_TERMS.items():
        if mainland != taiwan and mainland in text:
            issues.append({
                'type': 'term_mismatch',
                'mainland': mainland,
                'taiwan': taiwan,
                'context': text[max(0, text.index(mainland)-20):text.index(mainland)+20+len(mainland)]
            })
    
    return issues
```

## Phase 3: 章节序号检查

### 3.1 章节序号规则定义

```python
import re

class SectionNumberingRule:
    """章节序号规则"""
    
    # 标准章节序号模式
    PATTERNS = {
        'decimal': r'^(\d+(?:\.\d+)*)[\.、\s]',      # 1. 1.1 1.1.1
        'chinese': r'^([一二三四五六七八九十]+)[\.、\s]',  # 一、二、三、
        'paren': r'^\((\d+(?:\.\d+)*)\)[\.、\s]',    # (1) (1.1)
        'bullet': r'^[•●○◆◇▪▸➤→]\s',               # 项目符号
    }
    
    # 章节层级与序号模式映射
    LEVEL_PATTERNS = {
        1: 'decimal',    # 第一级：1. 2. 3.
        2: 'decimal',    # 第二级：1.1 1.2 1.3
        3: 'decimal',    # 第三级：1.1.1 1.1.2
        # 依此类推
    }

def extract_section_number(text, pattern_name='decimal'):
    """从文本中提取章节序号"""
    pattern = SectionNumberingRule.PATTERNS.get(pattern_name)
    if not pattern:
        return None
    
    match = re.match(pattern, text.strip())
    if match:
        return match.group(1)
    return None

def validate_section_numbering(sections):
    """验证章节序号连续性和层级规范"""
    issues = []
    
    # 按层级分组
    level_groups = {}
    for section in sections:
        level = section['level']
        if level not in level_groups:
            level_groups[level] = []
        level_groups[level].append(section)
    
    # 检查每个层级的序号连续性
    for level, group in level_groups.items():
        expected_pattern = SectionNumberingRule.LEVEL_PATTERNS.get(level, 'decimal')
        
        for i, section in enumerate(group):
            number = extract_section_number(section['title'], expected_pattern)
            
            if number is None and section.get('has_numbering', False):
                issues.append({
                    'type': 'invalid_numbering',
                    'level': level,
                    'title': section['title'],
                    'expected_pattern': expected_pattern,
                    'line': section.get('line')
                })
            
            # 检查序号连续性（需要更多上下文）
            # 这里简化处理，实际需要维护状态
    
    return issues
```

### 3.2 Markdown 章节序号检查

```python
def check_markdown_section_numbering(file_path):
    """检查Markdown文档的章节序号"""
    with open(file_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    issues = []
    section_stack = []  # 维护章节栈
    
    for i, line in enumerate(lines):
        heading_match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if not heading_match:
            continue
        
        level = len(heading_match.group(1))
        title = heading_match.group(2)
        
        # 提取序号
        number_match = re.match(r'^([\d\.]+)\s+', title)
        if number_match:
            number = number_match.group(1)
            parts = number.rstrip('.').split('.')
            
            # 验证层级与序号层级匹配
            if len(parts) != level:
                issues.append({
                    'type': 'level_number_mismatch',
                    'line': i + 1,
                    'title': title,
                    'level': level,
                    'number_parts': len(parts)
                })
            
            # 验证父章节存在
            if len(parts) > 1:
                parent_number = '.'.join(parts[:-1])
                if not any(s['number'] == parent_number for s in section_stack):
                    issues.append({
                        'type': 'parent_missing',
                        'line': i + 1,
                        'title': title,
                        'expected_parent': parent_number
                    })
            
            # 更新章节栈
            section_stack = [s for s in section_stack if s['level'] < level]
            section_stack.append({
                'level': level,
                'number': number,
                'title': title,
                'line': i + 1
            })
    
    return issues
```

## Phase 4: 图表序号检查

### 4.1 图表序号提取

```python
class FigureTableNumbering:
    """图表序号规则"""
    
    # 图标题模式
    FIGURE_PATTERNS = [
        r'^(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)[\.、:\s]',  # 圖 1.1 或 圖1-1
        r'^(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)\s*[\.、:\s]',
    ]
    
    # 表格标题模式
    TABLE_PATTERNS = [
        r'^(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)[\.、:\s]',  # 表 1.1
        r'^(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)\s*[\.、:\s]',
    ]

def extract_figure_number(text):
    """提取图序号"""
    for pattern in FigureTableNumbering.FIGURE_PATTERNS:
        match = re.match(pattern, text.strip())
        if match:
            return match.group(1)
    return None

def extract_table_number(text):
    """提取表序号"""
    for pattern in FigureTableNumbering.TABLE_PATTERNS:
        match = re.match(pattern, text.strip())
        if match.group(1):
            return match.group(1)
    return None

def check_figure_table_numbering(doc_info):
    """检查图表序号连续性"""
    issues = []
    
    figures = []
    tables = []
    
    # 收集所有图表
    for para in doc_info.get('paragraphs', []):
        text = para['text'].strip()
        
        fig_num = extract_figure_number(text)
        if fig_num:
            figures.append({
                'number': fig_num,
                'text': text,
                'line': para.get('index')
            })
        
        tab_num = extract_table_number(text)
        if tab_num:
            tables.append({
                'number': tab_num,
                'text': text,
                'line': para.get('index')
            })
    
    # 检查图序号连续性
    issues.extend(check_number_sequence(figures, 'figure'))
    
    # 检查表格序号连续性
    issues.extend(check_number_sequence(tables, 'table'))
    
    return issues

def check_number_sequence(items, item_type):
    """检查序号序列连续性"""
    issues = []
    
    if not items:
        return issues
    
    # 解析序号为数字元组
    def parse_number(num_str):
        # 处理 "1.1", "1-1", "1.1.1" 等格式
        parts = re.split(r'[-\.]', num_str)
        return tuple(int(p) for p in parts if p.isdigit())
    
    # 按章节分组（取第一个数字作为章节号）
    chapter_groups = {}
    for item in items:
        num_tuple = parse_number(item['number'])
        if num_tuple:
            chapter = num_tuple[0]
            if chapter not in chapter_groups:
                chapter_groups[chapter] = []
            chapter_groups[chapter].append(item)
    
    # 检查每个章节内的序号连续性
    for chapter, group in chapter_groups.items():
        numbers = [parse_number(item['number']) for item in group]
        numbers = [n for n in numbers if n]
        
        if len(numbers) < 2:
            continue
        
        # 排序
        numbers.sort()
        
        # 检查连续性
        for i in range(1, len(numbers)):
            prev = numbers[i-1]
            curr = numbers[i]
            
            # 简单检查：除了最后一个数字，其他应该连续
            if len(prev) == len(curr):
                for j in range(len(prev)-1):
                    if prev[j] != curr[j]:
                        break
                else:
                    # 检查最后一个数字
                    if curr[-1] - prev[-1] != 1:
                        issues.append({
                            'type': 'sequence_gap',
                            'item_type': item_type,
                            'chapter': chapter,
                            'expected': str(curr[-1]-1) + '.' + str(curr[-1]),
                            'line': next(item['line'] for item in group if item['number'] == '.'.join(map(str, curr)))
                        })
    
    return issues
```

## Phase 5: 引用一致性检查

### 5.1 引用提取

```python
class ReferenceExtractor:
    """引用提取器"""
    
    # 章节引用模式
    SECTION_REF_PATTERNS = [
        r'(?:參見|参见|见|See)\s*(?:第?\s*(\d+(?:[-\.]\d+)*)\s*章?)',
        r'(?:如|詳見|详见|as shown in)\s*(?:第?\s*(\d+(?:[-\.]\d+)*)\s*章?)',
        r'(\d+(?:[-\.]\d+)*)\s*節',  # X.Y 節
    ]
    
    # 图引用模式
    FIGURE_REF_PATTERNS = [
        r'(?:如|參見|参见|见|See)\s*(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)',
        r'(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]
    
    # 表引用模式
    TABLE_REF_PATTERNS = [
        r'(?:如|參見|参见|见|See)\s*(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)',
        r'(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]

def extract_references(text):
    """从文本中提取所有引用"""
    refs = {
        'sections': [],
        'figures': [],
        'tables': []
    }
    
    for pattern in ReferenceExtractor.SECTION_REF_PATTERNS:
        matches = re.finditer(pattern, text)
        for match in matches:
            refs['sections'].append(match.group(1))
    
    for pattern in ReferenceExtractor.FIGURE_REF_PATTERNS:
        matches = re.finditer(pattern, text)
        for match in matches:
            refs['figures'].append(match.group(1))
    
    for pattern in ReferenceExtractor.TABLE_REF_PATTERNS:
        matches = re.finditer(pattern, text)
        for match in matches:
            refs['tables'].append(match.group(1))
    
    return refs
```

### 5.2 引用一致性验证

```python
def validate_references(doc_info):
    """验证所有引用的一致性"""
    issues = []
    
    # 收集所有定义的章节、图、表
    defined_sections = set()
    defined_figures = set()
    defined_tables = set()
    
    for section in doc_info.get('sections', []):
        number = extract_section_number(section['title'])
        if number:
            defined_sections.add(number)
    
    for para in doc_info.get('paragraphs', []):
        text = para['text']
        
        fig_num = extract_figure_number(text)
        if fig_num:
            defined_figures.add(fig_num)
        
        tab_num = extract_table_number(text)
        if tab_num:
            defined_tables.add(tab_num)
    
    # 检查所有引用
    for para in doc_info.get('paragraphs', []):
        text = para['text']
        refs = extract_references(text)
        
        # 检查章节引用
        for ref in refs['sections']:
            if ref not in defined_sections:
                issues.append({
                    'type': 'undefined_section_ref',
                    'reference': ref,
                    'line': para.get('index'),
                    'context': text[:100]
                })
        
        # 检查图引用
        for ref in refs['figures']:
            if ref not in defined_figures:
                issues.append({
                    'type': 'undefined_figure_ref',
                    'reference': ref,
                    'line': para.get('index'),
                    'context': text[:100]
                })
        
        # 检查表引用
        for ref in refs['tables']:
            if ref not in defined_tables:
                issues.append({
                    'type': 'undefined_table_ref',
                    'reference': ref,
                    'line': para.get('index'),
                    'context': text[:100]
                })
    
    return issues
```

## Phase 6: 格式一致性检查

### 6.1 字体字号检查

```python
def check_font_consistency(doc):
    """检查字体字号一致性"""
    issues = []
    
    font_usage = {}
    
    for para in doc.paragraphs:
        for run in para.runs:
            if run.text.strip():
                font_name = run.font.name
                font_size = run.font.size
                
                if font_name or font_size:
                    key = (font_name, font_size)
                    if key not in font_usage:
                        font_usage[key] = 0
                    font_usage[key] += 1
    
    # 检查是否有异常的字体使用
    # 这里可以定义期望的字体规范
    expected_fonts = {
        'Normal': ('Microsoft YaHei', Pt(10.5)),  # 微软雅黑 10.5pt
        'Heading 1': ('Microsoft YaHei', Pt(18)),
        'Heading 2': ('Microsoft YaHei', Pt(16)),
        # ... 更多样式定义
    }
    
    # 实际检查逻辑
    # ...
    
    return issues
```

### 6.2 段落格式检查

```python
def check_paragraph_formatting(doc):
    """检查段落格式一致性"""
    issues = []
    
    # 检查首行缩进
    indent_values = set()
    for para in doc.paragraphs:
        if para.paragraph_format.first_line_indent:
            indent_values.add(para.paragraph_format.first_line_indent)
    
    if len(indent_values) > 1:
        issues.append({
            'type': 'inconsistent_indent',
            'values': list(indent_values)
        })
    
    # 检查行间距
    line_spacing_values = set()
    for para in doc.paragraphs:
        if para.paragraph_format.line_spacing:
            line_spacing_values.add(para.paragraph_format.line_spacing)
    
    if len(line_spacing_values) > 3:  # 允许一定差异
        issues.append({
            'type': 'inconsistent_line_spacing',
            'values': list(line_spacing_values)
        })
    
    return issues
```

## Phase 7: 其他检查

### 7.1 日期格式检查

```python
DATE_PATTERNS = {
    'tw_slash': r'\d{4}/\d{1,2}/\d{1,2}',      # 2024/06/30
    'tw_dash': r'\d{4}-\d{1,2}-\d{1,2}',        # 2024-06-30
    'cn_slash': r'\d{4}年\d{1,2}月\d{1,2}日',   # 2024年6月30日
    'en_month': r'\w+ \d{1,2},? \d{4}',         # June 30, 2024
}

def check_date_format(text):
    """检查日期格式是否符合台湾习惯"""
    issues = []
    
    # 台湾常用格式：2024/06/30 或 2024年6月30日
    # 不常用：2024-06-30（ISO格式）
    
    for pattern_name, pattern in DATE_PATTERNS.items():
        matches = re.finditer(pattern, text)
        for match in matches:
            # 检查是否使用了不推荐的格式
            if pattern_name == 'tw_dash':
                issues.append({
                    'type': 'date_format',
                    'format': pattern_name,
                    'value': match.group(),
                    'suggestion': '建議使用 2024/06/30 格式'
                })
    
    return issues
```

### 7.2 标点符号检查

```python
PUNCTUATION_CHECKS = {
    # 中文标点 vs 英文标点
    ',': '，',   # 英文逗号 -> 中文逗号
    ':': '：',   # 英文冒号 -> 中文冒号
    ';': '；',   # 英文分号 -> 中文分号
    '!': '！',   # 英文感叹号 -> 中文感叹号
    '?': '？',   # 英文问号 -> 中文问号
    '(': '（',   # 英文左括号 -> 中文左括号
    ')': '）',   # 英文右括号 -> 中文右括号
}

def check_punctuation(text, context='chinese'):
    """检查标点符号使用"""
    issues = []
    
    if context == 'chinese':
        # 在中文上下文中，应该使用中文标点
        for eng, chn in PUNCTUATION_CHECKS.items():
            # 简单检查：如果英文标点前后都是中文字符
            pattern = rf'[\u4e00-\u9fff]{re.escape(eng)}[\u4e00-\u9fff]'
            if re.search(pattern, text):
                issues.append({
                    'type': 'punctuation',
                    'english': eng,
                    'chinese': chn,
                    'context': text[max(0, text.index(eng)-10):text.index(eng)+10]
                })
    
    return issues
```

## Phase 7: 标点符号检查

### 7.1 标点符号规则定义

```python
class PunctuationRules:
    """标点符号规则"""
    
    # 中文标点符号（全角）
    CHINESE_PUNCTUATION = {
        '逗号': '，',
        '句号': '。',
        '分号': '；',
        '冒号': '：',
        '感叹号': '！',
        '问号': '？',
        '左引号': '"',
        '右引号': '"',
        '左单引号': ''',
        '右单引号': ''',
        '左括号': '（',
        '右括号': '）',
        '顿号': '、',
        '省略号': '……',
        '破折号': '——',
        '书名号': '《》',
    }
    
    # 英文标点符号（半角）
    ENGLISH_PUNCTUATION = {
        '逗号': ',',
        '句号': '.',
        '分号': ';',
        '冒号': ':',
        '感叹号': '!',
        '问号': '?',
        '左引号': '"',
        '右引号': '"',
        '左单引号': "'",
        '右单引号': "'",
        '左括号': '(',
        '右括号': ')',
        '连字符': '-',
        '破折号': '--',
    }
    
    # 常见错误：中文上下文使用英文标点
    COMMON_ERRORS = [
        # (错误模式, 正确模式, 说明)
        (r'[\u4e00-\u9fff],', '，', '中文后使用英文逗号'),
        (r'[\u4e00-\u9fff]\.', '。', '中文后使用英文句号'),
        (r'[\u4e00-\u9fff];', '；', '中文后使用英文分号'),
        (r'[\u4e00-\u9fff]:', '：', '中文后使用英文冒号'),
        (r'[\u4e00-\u9fff]!', '！', '中文后使用英文感叹号'),
        (r'[\u4e00-\u9fff]\?', '？', '中文后使用英文问号'),
        (r',[\u4e00-\u9fff]', '，', '中文前使用英文逗号'),
        (r'\.[\u4e00-\u9fff]', '。', '中文前使用英文句号'),
    ]
    
    # 数字后面的标点规则
    NUMBER_PUNCTUATION = [
        # (数字+标点, 说明)
        (r'\d%', '数字后使用%'),
        (r'\d℃', '数字后使用℃'),
        (r'\d°', '数字后使用°'),
    ]
```

### 7.2 标点符号检查函数

```python
def check_punctuation_rules(text: str, line: int = None) -> List[Issue]:
    """检查标点符号规则"""
    issues = []
    
    # 1. 检查中文上下文中的英文标点
    for error_pattern, correct, description in PunctuationRules.COMMON_ERRORS:
        matches = list(re.finditer(error_pattern, text))
        for match in matches:
            ctx_start = max(0, match.start() - 10)
            ctx_end = min(len(text), match.end() + 10)
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'{description}: "{match.group()}"',
                line=line,
                context=text[ctx_start:ctx_end],
                suggestion=f'建议使用中文标点 "{correct}"'
            ))
    
    # 2. 检查引号配对
    issues.extend(check_quote_pairing(text, line))
    
    # 3. 检查括号配对
    issues.extend(check_bracket_pairing(text, line))
    
    # 4. 检查标点符号重复
    issues.extend(check_duplicate_punctuation(text, line))
    
    # 5. 检查标点符号后的空格
    issues.extend(check_space_after_punctuation(text, line))
    
    # 6. 检查全角半角混用
    issues.extend(check_fullwidth_halfwidth(text, line))
    
    return issues


def check_quote_pairing(text: str, line: int = None) -> List[Issue]:
    """检查引号配对"""
    issues = []
    
    # 中文引号
    chinese_quotes = [('「', '」'), ('『', '』'), ('"', '"'), (''', ''')]
    # 英文引号
    english_quotes = [('"', '"'), ("'", "'")]
    
    for left, right in chinese_quotes:
        left_count = text.count(left)
        right_count = text.count(right)
        if left_count != right_count:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'中文引号不配对: "{left}" {left_count}个, "{right}" {right_count}个',
                line=line,
                suggestion='确保引号成对出现'
            ))
    
    for left, right in english_quotes:
        left_count = text.count(left)
        right_count = text.count(right)
        if left_count != right_count:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'英文引号不配对: "{left}" {left_count}个, "{right}" {right_count}个',
                line=line,
                suggestion='确保引号成对出现'
            ))
    
    return issues


def check_bracket_pairing(text: str, line: int = None) -> List[Issue]:
    """检查括号配对"""
    issues = []
    
    # 中文括号
    chinese_brackets = [('（', '）'), ('「', '」'), ('【', '】'), ('《', '》')]
    # 英文括号
    english_brackets = [('(', ')'), ('[', ']'), ('{', '}')]
    
    for left, right in chinese_brackets:
        left_count = text.count(left)
        right_count = text.count(right)
        if left_count != right_count:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'中文括号不配对: "{left}" {left_count}个, "{right}" {right_count}个',
                line=line,
                suggestion='确保括号成对出现'
            ))
    
    for left, right in english_brackets:
        left_count = text.count(left)
        right_count = text.count(right)
        if left_count != right_count:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'英文括号不配对: "{left}" {left_count}个, "{right}" {right_count}个',
                line=line,
                suggestion='确保括号成对出现'
            ))
    
    return issues


def check_duplicate_punctuation(text: str, line: int = None) -> List[Issue]:
    """检查标点符号重复"""
    issues = []

    
    # 不应重复的标点
    duplicate_patterns = [
        (r'。。', '句号重复'),
        (r'，，', '逗号重复'),
        (r'；；', '分号重复'),
        (r'：：', '冒号重复'),
        (r'！！', '感叹号重复'),
        (r'？？', '问号重复'),
        (r'\.\.', '句点重复'),
        (r',,', '逗号重复'),
        (r';;', '分号重复'),
        (r'::', '冒号重复'),
        (r'!!', '感叹号重复'),
        (r'\?\?', '问号重复'),
    ]
    
    for pattern, description in duplicate_patterns:
        matches = list(re.finditer(pattern, text))
        for match in matches:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.WARNING,
                message=f'{description}: "{match.group()}"',
                line=line,
                suggestion='检查是否为输入错误'
            ))
    
    return issues


def check_space_after_punctuation(text: str, line: int = None) -> List[Issue]:
    """检查标点符号后的空格"""
    issues = []
    
    # 英文标点后应有空格（句号、逗号、分号、冒号后）
    english_punct_patterns = [
        (r'\.[A-Za-z]', '英文句号后缺少空格'),
        (r',[A-Za-z]', '英文逗号后缺少空格'),
        (r';[A-Za-z]', '英文分号后缺少空格'),
        (r':[A-Za-z]', '英文冒号后缺少空格'),
    ]
    
    for pattern, description in english_punct_patterns:
        matches = list(re.finditer(pattern, text))
        for match in matches:
            issues.append(Issue(
                category='标点符号',
                severity=IssueSeverity.INFO,
                message=description,
                line=line,
                suggestion='英文标点后建议添加空格'
            ))
    
    return issues


def check_fullwidth_halfwidth(text: str, line: int = None) -> List[Issue]:
    """检查全角半角混用"""
    issues = []
    
    # 全角数字和字母
    fullwidth_chars = re.findall(r'[０-９Ａ-Ｚａ-ｚ]', text)
    if fullwidth_chars:
        issues.append(Issue(
            category='标点符号',
            severity=IssueSeverity.INFO,
            message=f'使用了全角字符: {"".join(fullwidth_chars[:5])}',
            line=line,
            suggestion='建议使用半角数字和字母'
        ))
    
    # 半角假名（应在日文上下文中使用）
    halfwidth_kana = re.findall(r'[ﾀ-ﾝ]', text)
    if halfwidth_kana:
        issues.append(Issue(
            category='标点符号',
            severity=IssueSeverity.INFO,
            message=f'使用了半角假名: {"".join(halfwidth_kana[:5])}',
            line=line,
            suggestion='中文文档中不应出现半角假名'
        ))
    
    return issues
```

## Phase 8: 代码排版检查

### 8.1 代码块检测

```python
class CodeBlockChecker:
    """代码排版检查器"""
    
    # Markdown 代码块模式
    CODE_BLOCK_PATTERNS = [
        r'```[\w]*\n(.*?)```',           # ```python ... ```
        r'~~~[\w]*\n(.*?)~~~',           # ~~~python ... ~~~
    ]
    
    # 行内代码模式
    INLINE_CODE_PATTERN = r'`([^`]+)`'
    
    # 常见代码关键字（用于检测非代码块中的代码）
    CODE_KEYWORDS = [
        'def ', 'class ', 'import ', 'from ', 'return ',
        'if ', 'else:', 'elif ', 'for ', 'while ',
        'function ', 'const ', 'let ', 'var ',
        'SELECT ', 'INSERT ', 'UPDATE ', 'DELETE ',
        'CREATE TABLE', 'ALTER TABLE', 'DROP TABLE',
    ]

def check_code_block_formatting(text: str, line: int = None) -> List[Issue]:
    """检查代码块排版"""
    issues = []
    
    # 检查代码块是否正确闭合
    code_block_count = text.count('```')
    if code_block_count % 2 != 0:
        issues.append(Issue(
            category='代码排版',
            severity=IssueSeverity.CRITICAL,
            message='代码块未正确闭合（缺少```）',
            line=line,
            suggestion='确保每个代码块都有开始和结束的```'
        ))
    
    # 检查代码块内容
    code_blocks = re.findall(r'```[\w]*\n(.*?)```', text, re.DOTALL)
    for block in code_blocks:
        # 检查代码块是否为空
        if not block.strip():
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.WARNING,
                message='代码块内容为空',
                line=line,
                suggestion='代码块应包含实际代码内容'
            ))
        
        # 检查代码块中的中文（可能是注释问题）
        chinese_in_code = re.findall(r'[\u4e00-\u9fff]+', block)
        if chinese_in_code:
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.INFO,
                message=f'代码块中包含中文字符: {chinese_in_code[:3]}',
                line=line,
                suggestion='检查是否为注释，建议使用英文注释'
            ))
    
    return issues

def check_inline_code_formatting(text: str, line: int = None) -> List[Issue]:
    """检查行内代码排版"""
    issues = []
    
    # 检查行内代码是否正确闭合
    inline_codes = re.findall(r'`([^`]*)`', text)
    backtick_count = text.count('`')
    
    # 排除代码块的反引号
    code_block_backticks = len(re.findall(r'```', text)) * 3
    remaining_backticks = backtick_count - code_block_backticks
    
    if remaining_backticks % 2 != 0:
        issues.append(Issue(
            category='代码排版',
            severity=IssueSeverity.WARNING,
            message='行内代码未正确闭合（缺少`）',
            line=line,
            suggestion='确保每个行内代码都有开始和结束的`'
        ))
    
    # 检查行内代码内容
    for code in inline_codes:
        if not code.strip():
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.WARNING,
                message='行内代码内容为空',
                line=line,
                suggestion='行内代码应包含实际内容'
            ))
        
        # 检查行内代码是否包含空格（可能是格式错误）
        if code.startswith(' ') or code.endswith(' '):
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.INFO,
                message=f'行内代码包含前后空格: `{code}`',
                line=line,
                suggestion='行内代码不应包含前后空格'
            ))
    
    return issues

def check_code_standalone(text: str, line: int = None) -> List[Issue]:
    """检查独立代码语句（非代码块中的代码）"""
    issues = []
    
    # 检测可能是代码的行
    code_indicators = [
        (r'^\s*(def|class|import|from|return)\s+', 'Python代码'),
        (r'^\s*(function|const|let|var)\s+', 'JavaScript代码'),
        (r'^\s*(SELECT|INSERT|UPDATE|DELETE)\s+', 'SQL代码'),
        (r'^\s*(if|else|elif|for|while)\s*\(', '控制语句'),
        (r'^\s*\w+\s*=\s*', '赋值语句'),
        (r'^\s*print\s*\(', 'print语句'),
        (r'^\s*console\.log\s*\(', 'console.log语句'),
    ]
    
    for pattern, code_type in code_indicators:
        if re.match(pattern, text.strip()):
            # 检查是否在代码块外
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.WARNING,
                message=f'检测到{code_type}，但未使用代码块包裹',
                line=line,
                suggestion=f'建议使用```代码块包裹{code_type}'
            ))
            break
    
    return issues
```

### 8.2 代码排版规范

```python
class CodeFormattingRules:
    """代码排版规范"""
    
    # 代码块语言标签规范
    VALID_LANGUAGE_TAGS = {
        'python', 'py', 'javascript', 'js', 'typescript', 'ts',
        'java', 'c', 'cpp', 'csharp', 'cs', 'go', 'rust',
        'sql', 'mysql', 'postgresql', 'sqlite',
        'html', 'css', 'scss', 'less',
        'bash', 'shell', 'sh', 'zsh', 'powershell',
        'json', 'yaml', 'yml', 'xml', 'toml',
        'markdown', 'md', 'plaintext', 'text',
        'dockerfile', 'docker', 'makefile',
        'php', 'ruby', 'perl', 'swift', 'kotlin',
        'r', 'matlab', 'scala', 'haskell', 'elixir',
    }
    
    # 缩进规范
    INDENTATION_RULES = {
        'python': 4,      # Python: 4空格
        'javascript': 2,  # JavaScript: 2空格
        'typescript': 2,  # TypeScript: 2空格
        'java': 4,        # Java: 4空格
        'c': 4,           # C: 4空格
        'cpp': 4,         # C++: 4空格
        'go': 4,          # Go: 4空格 (tab)
        'rust': 4,        # Rust: 4空格
        'sql': 4,         # SQL: 4空格
        'html': 2,        # HTML: 2空格
        'css': 2,         # CSS: 2空格
        'bash': 2,        # Bash: 2空格
        'json': 2,        # JSON: 2空格
        'yaml': 2,        # YAML: 2空格
    }

def check_code_language_tag(code_block: str, line: int = None) -> List[Issue]:
    """检查代码块语言标签"""
    issues = []
    
    # 提取语言标签
    match = re.match(r'^```(\w+)', code_block)
    if match:
        lang = match.group(1).lower()
        if lang not in CodeFormattingRules.VALID_LANGUAGE_TAGS:
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.INFO,
                message=f'未知的代码语言标签: {lang}',
                line=line,
                suggestion=f'有效的语言标签包括: {", ".join(list(CodeFormattingRules.VALID_LANGUAGE_TAGS)[:10])}...'
            ))
    else:
        issues.append(Issue(
            category='代码排版',
            severity=IssueSeverity.WARNING,
            message='代码块缺少语言标签',
            line=line,
            suggestion='建议添加语言标签以提高可读性，如```python'
        ))
    
    return issues

def check_code_indentation(code_block: str, expected_indent: int = None, line: int = None) -> List[Issue]:
    """检查代码缩进"""
    issues = []
    
    lines = code_block.split('\n')
    indent_style = None  # 'spaces' or 'tabs'
    indent_size = None
    
    for i, line_text in enumerate(lines):
        if not line_text.strip():
            continue
        
        # 检测缩进类型
        leading = line_text[:len(line_text) - len(line_text.lstrip())]
        if leading:
            if '\t' in leading:
                indent_style = 'tabs'
            elif ' ' in leading:
                indent_style = 'spaces'
                if indent_size is None:
                    indent_size = len(leading) - len(leading.lstrip())
    
    # 检查缩进一致性
    if indent_style and indent_size:
        for i, line_text in enumerate(lines):
            if not line_text.strip():
                continue
            leading = line_text[:len(line_text) - len(line_text.lstrip())]
            if indent_style == 'spaces' and ' ' in leading:
                current_indent = len(leading) - len(leading.lstrip())
                if current_indent % indent_size != 0:
                    issues.append(Issue(
                        category='代码排版',
                        severity=IssueSeverity.WARNING,
                        message=f'代码缩进不规范（第{i+1}行）',
                        line=line,
                        suggestion=f'建议使用{indent_size}个空格进行缩进'
                    ))
    
    return issues
```

## Phase 9: 标题格式一致性检查

### 9.1 标题格式检查

```python
class HeadingFormatChecker:
    """标题格式检查器"""
    
    def __init__(self):
        self.level_formats = {}  # 存储每个级别的格式信息
    
    def collect_heading_formats(self, doc_info: DocumentInfo) -> Dict:
        """收集所有标题的格式信息"""
        heading_formats = {}
        
        for para in doc_info.get('paragraphs', []):
            if para.get('level', 0) > 0:
                level = para['level']
                style = para.get('style', '')
                
                if level not in heading_formats:
                    heading_formats[level] = {
                        'count': 0,
                        'styles': set(),
                        'font_sizes': set(),
                        'font_names': set(),
                        'bold_values': set(),
                        'samples': []
                    }
                
                heading_formats[level]['count'] += 1
                heading_formats[level]['styles'].add(style)
                
                # 如果有字体信息，添加到集合
                if 'font_size' in para:
                    heading_formats[level]['font_sizes'].add(para['font_size'])
                if 'font_name' in para:
                    heading_formats[level]['font_names'].add(para['font_name'])
                if 'bold' in para:
                    heading_formats[level]['bold_values'].add(para['bold'])
                
                # 保存样本
                if len(heading_formats[level]['samples']) < 3:
                    heading_formats[level]['samples'].append(para['text'][:50])
        
        return heading_formats

def check_heading_format_consistency(doc_info: DocumentInfo) -> List[Issue]:
    """检查标题格式一致性"""
    issues = []
    
    checker = HeadingFormatChecker()
    heading_formats = checker.collect_heading_formats(doc_info)
    
    for level, format_info in heading_formats.items():
        # 检查样式一致性
        if len(format_info['styles']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'第{level}级标题使用了多种样式: {format_info["styles"]}',
                suggestion=f'建议统一使用相同的样式'
            ))
        
        # 检查字体大小一致性
        if len(format_info['font_sizes']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'第{level}级标题字体大小不一致: {format_info["font_sizes"]}',
                suggestion='建议统一字体大小'
            ))
        
        # 检查字体名称一致性
        if len(format_info['font_names']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'第{level}级标题字体名称不一致: {format_info["font_names"]}',
                suggestion='建议统一字体名称'
            ))
        
        # 检查加粗一致性
        if len(format_info['bold_values']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.INFO,
                message=f'第{level}级标题加粗设置不一致: {format_info["bold_values"]}',
                suggestion='建议统一加粗设置'
            ))
    
    return issues
```

### 9.2 Word 文档标题格式检查

```python
def check_docx_heading_formats(doc) -> List[Issue]:
    """检查Word文档标题格式"""
    issues = []
    
    # 按级别分组标题
    level_formats = {}
    
    for para in doc.paragraphs:
        if para.style and para.style.name.startswith('Heading'):
            try:
                level = int(para.style.name.replace('Heading ', ''))
            except:
                continue
            
            if level not in level_formats:
                level_formats[level] = {
                    'count': 0,
                    'font_sizes': set(),
                    'font_names': set(),
                    'bold_values': set(),
                    'colors': set()
                }
            
            level_formats[level]['count'] += 1
            
            # 收集所有run的格式
            for run in para.runs:
                if run.font.size:
                    level_formats[level]['font_sizes'].add(run.font.size)
                if run.font.name:
                    level_formats[level]['font_names'].add(run.font.name)
                if run.bold is not None:
                    level_formats[level]['bold_values'].add(run.bold)
                if run.font.color and run.font.color.rgb:
                    level_formats[level]['colors'].add(run.font.color.rgb)
    
    # 检查每个级别的格式一致性
    for level, format_info in level_formats.items():
        if format_info['count'] < 2:
            continue
        
        # 检查字体大小
        if len(format_info['font_sizes']) > 1:
            sizes_pt = [s / 12700 for s in format_info['font_sizes'] if s]
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'Heading {level} 字体大小不一致: {[round(s, 1) for s in sizes_pt]}pt',
                suggestion='建议统一字体大小'
            ))
        
        # 检查字体名称
        if len(format_info['font_names']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'Heading {level} 字体名称不一致: {format_info["font_names"]}',
                suggestion='建议统一字体名称'
            ))
        
        # 检查加粗
        if len(format_info['bold_values']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.INFO,
                message=f'Heading {level} 加粗设置不一致: {format_info["bold_values"]}',
                suggestion='建议统一加粗设置'
            ))
        
        # 检查颜色
        if len(format_info['colors']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.INFO,
                message=f'Heading {level} 颜色不一致: {format_info["colors"]}',
                suggestion='建议统一颜色'
            ))
    
    return issues
```

### 9.3 Markdown 标题格式检查

```python
def check_markdown_heading_formats(file_path: str) -> List[Issue]:
    """检查Markdown文档标题格式"""
    issues = []
    
    with open(file_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    # 收集标题信息
    headings = []
    for i, line in enumerate(lines):
        match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if match:
            level = len(match.group(1))
            title = match.group(2).strip()
            
            headings.append({
                'line': i + 1,
                'level': level,
                'title': title,
                'has_numbering': bool(re.match(r'^[\d\.]+\s', title)),
                'ends_with_period': title.endswith('.') or title.endswith('。'),
                'has_cjk': bool(re.search(r'[\u4e00-\u9fff]', title))
            })
    
    if len(headings) < 2:
        return issues
    
    # 检查编号一致性
    level_numbering = {}
    for heading in headings:
        level = heading['level']
        if level not in level_numbering:
            level_numbering[level] = []
        level_numbering[level].append(heading['has_numbering'])
    
    for level, numberings in level_numbering.items():
        if len(numberings) > 1 and len(set(numberings)) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'第{level}级标题编号风格不一致（部分有编号，部分无编号）',
                suggestion='建议统一标题编号风格'
            ))
    
    # 检查标题结尾标点一致性
    level_punctuation = {}
    for heading in headings:
        level = heading['level']
        if level not in level_punctuation:
            level_punctuation[level] = []
        level_punctuation[level].append(heading['ends_with_period'])
    
    for level, punctuations in level_punctuation.items():
        if len(punctuations) > 1 and len(set(punctuations)) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.INFO,
                message=f'第{level}级标题结尾标点不一致',
                suggestion='建议统一标题结尾是否使用句号'
            ))
    
    # 检查标题长度一致性（可选）
    level_lengths = {}
    for heading in headings:
        level = heading['level']
        if level not in level_lengths:
            level_lengths[level] = []
        level_lengths[level].append(len(heading['title']))
    
    for level, lengths in level_lengths.items():
        if len(lengths) > 3:
            avg_len = sum(lengths) / len(lengths)
            max_deviation = max(abs(l - avg_len) for l in lengths)
            if max_deviation > avg_len * 0.5:  # 偏差超过50%
                issues.append(Issue(
                    category='标题格式',
                    severity=IssueSeverity.INFO,
                    message=f'第{level}级标题长度差异较大（平均{avg_len:.0f}字，最大偏差{max_deviation:.0f}字）',
                    suggestion='建议标题长度保持相对一致'
                ))
    
    return issues
```

## Phase 11: 目录索引检查

### 11.1 目录索引检查规则

```python
class TOCIndexChecker:
    """目录索引检查器"""
    
    # 目录项模式（支持多种格式）
    TOC_PATTERNS = [
        # Markdown 目录格式
        r'^\s*[-*]\s+\[([^\]]+)\]\(#[^)]+\)',  # - [标题](#link)
        r'^\s*[-*]\s+(\d+(?:\.\d+)*)\s+(.+)',  # - 1.1 标题
        r'^\s*[-*]\s+(.+)',  # - 标题
        
        # Word 目录格式（提取的文字）
        r'^(\d+(?:\.\d+)*)\s+(.+)',  # 1.1 标题
        r'^([一二三四五六七八九十]+)[、.]\s*(.+)',  # 一、标题
    ]
    
    # 章节标题模式
    HEADING_PATTERNS = [
        r'^(#{1,6})\s+(.+)$',  # Markdown 标题
        r'^(\d+(?:\.\d+)*)\s+(.+)$',  # 数字序号标题
        r'^([一二三四五六七八九十]+)[、.]\s*(.+)$',  # 中文序号标题
    ]

def extract_toc_entries(text: str) -> List[Dict]:
    """提取目录条目"""
    entries = []
    
    lines = text.split('\n')
    in_toc = False
    
    for i, line in enumerate(lines):
        # 检测目录区域开始
        if re.match(r'^(#{1,6}\s+)?目[录錄]|^(#{1,6}\s+)?Table of Contents', line, re.IGNORECASE):
            in_toc = True
            continue
        
        # 检测目录区域结束（遇到非目录格式的行）
        if in_toc and line.strip() and not re.match(r'^\s*[-*]\s', line):
            # 检查是否是新的标题
            if re.match(r'^#{1,6}\s', line):
                in_toc = False
                continue
        
        if in_toc:
            # 提取目录条目
            for pattern in TOCIndexChecker.TOC_PATTERNS:
                match = re.match(pattern, line)
                if match:
                    groups = match.groups()
                    if len(groups) == 2:
                        number, title = groups
                    else:
                        number = None
                        title = groups[0]
                    
                    entries.append({
                        'line': i + 1,
                        'number': number,
                        'title': title.strip(),
                        'raw': line.strip()
                    })
                    break
    
    return entries

def extract_heading_entries(text: str) -> List[Dict]:
    """提取文档中的章节标题"""
    entries = []
    
    lines = text.split('\n')
    
    for i, line in enumerate(lines):
        for pattern in TOCIndexChecker.HEADING_PATTERNS:
            match = re.match(pattern, line)
            if match:
                groups = match.groups()
                if len(groups) == 2:
                    if groups[0].startswith('#'):
                        level = len(groups[0])
                        number = None
                    else:
                        level = None
                        number = groups[0]
                    title = groups[1]
                else:
                    level = None
                    number = None
                    title = groups[0]
                
                entries.append({
                    'line': i + 1,
                    'level': level,
                    'number': number,
                    'title': title.strip()
                })
                break
    
    return entries

def check_toc_index_consistency(toc_entries: List[Dict], heading_entries: List[Dict]) -> List[Issue]:
    """检查目录索引与文档章节的一致性"""
    issues = []
    
    # 1. 检查目录中的章节是否在文档中存在
    for toc_entry in toc_entries:
        found = False
        for heading_entry in heading_entries:
            # 通过标题匹配
            if toc_entry['title'] == heading_entry['title']:
                found = True
                # 检查序号是否一致
                if toc_entry['number'] and heading_entry['number']:
                    if toc_entry['number'] != heading_entry['number']:
                        issues.append(Issue(
                            category='目录索引',
                            severity=IssueSeverity.CRITICAL,
                            message=f'目录序号与文档序号不一致: "{toc_entry["title"]}"',
                            line=toc_entry['line'],
                            context=f'目录: {toc_entry["number"]}, 文档: {heading_entry["number"]}',
                            suggestion='确保目录序号与文档序号一致'
                        ))
                break
        
        if not found:
            issues.append(Issue(
                category='目录索引',
                severity=IssueSeverity.CRITICAL,
                message=f'目录中的章节在文档中不存在: "{toc_entry["title"]}"',
                line=toc_entry['line'],
                suggestion='检查章节是否被删除或标题是否被修改'
            ))
    
    # 2. 检查文档中的章节是否都在目录中
    for heading_entry in heading_entries:
        # 跳过太短的标题（可能是列表项）
        if len(heading_entry['title']) < 2:
            continue
        
        found = False
        for toc_entry in toc_entries:
            if toc_entry['title'] == heading_entry['title']:
                found = True
                break
        
        if not found:
            issues.append(Issue(
                category='目录索引',
                severity=IssueSeverity.WARNING,
                message=f'文档中的章节未在目录中列出: "{heading_entry["title"]}"',
                line=heading_entry['line'],
                suggestion='将该章节添加到目录中'
            ))
    
    # 3. 检查目录序号连续性
    issues.extend(check_toc_numbering_sequence(toc_entries))
    
    return issues

def check_toc_numbering_sequence(toc_entries: List[Dict]) -> List[Issue]:
    """检查目录序号连续性"""
    issues = []
    
    # 按层级分组
    level_entries = {}
    for entry in toc_entries:
        if entry['number']:
            parts = entry['number'].rstrip('.').split('.')
            level = len(parts)
            if level not in level_entries:
                level_entries[level] = []
            level_entries[level].append(entry)
    
    # 检查每个层级的序号连续性
    for level, entries in level_entries.items():
        if len(entries) < 2:
            continue
        
        for i in range(1, len(entries)):
            prev = entries[i-1]['number']
            curr = entries[i]['number']
            
            try:
                prev_parts = prev.rstrip('.').split('.')
                curr_parts = curr.rstrip('.').split('.')
                
                # 检查同级序号连续性
                if len(prev_parts) == len(curr_parts):
                    for j in range(len(prev_parts)-1):
                        if prev_parts[j] != curr_parts[j]:
                            break
                    else:
                        if int(curr_parts[-1]) - int(prev_parts[-1]) != 1:
                            issues.append(Issue(
                                category='目录索引',
                                severity=IssueSeverity.WARNING,
                                message=f'目录序号不连续: "{prev}" -> "{curr}"',
                                line=entries[i]['line'],
                                suggestion='检查是否有章节被遗漏'
                            ))
            except (ValueError, IndexError):
                pass
    
    return issues
```

### 11.2 目录索引检查集成

```python
def check_document_toc(file_path: str, content: str) -> List[Issue]:
    """检查文档目录索引"""
    issues = []
    
    # 提取目录条目
    toc_entries = extract_toc_entries(content)
    
    # 提取文档章节
    heading_entries = extract_heading_entries(content)
    
    # 检查一致性
    if toc_entries:
        issues.extend(check_toc_index_consistency(toc_entries, heading_entries))
    
    return issues
```

## Phase 13: 文件名检查

### 13.1 文件名检查规则

```python
class FileNameChecker:
    """文件名检查器"""
    
    # 文件名长度限制
    MAX_FILENAME_LENGTH = 255
    RECOMMENDED_FILENAME_LENGTH = 100
    
    # 禁止的字符
    FORBIDDEN_CHARS = ['<', '>', ':', '"', '/', '\\', '|', '?', '*']
    
    # 文件名模式
    FILENAME_PATTERNS = {
        # 日期格式
        'date_ymd': r'\d{4}[-_]\d{2}[-_]\d{2}',  # 2024-01-01 或 2024_01_01
        'date_ym': r'\d{4}[-_]\d{2}',  # 2024-01 或 2024_01
        
        # 版本号
        'version_v': r'v\d+(\.\d+)*',  # v1.0, v1.0.1
        'version_ver': r'ver\d+(\.\d+)*',  # ver1.0, ver1.0.1
        'version_number': r'\d+\.\d+(\.\d+)*',  # 1.0, 1.0.1
        
        # 文档类型
        'doc_type': r'(技术规范|用户手册|设计文档|测试报告|需求文档|操作手册|部署文档)',
    }
    
    # 台湾地区常用文件名术语
    TW_FILENAME_TERMS = {
        '说明书': '說明書',
        '规格书': '規格書',
        '设计书': '設計書',
        '操作手册': '操作手冊',
        '用户手册': '使用者手冊',
        '技术文档': '技術文件',
        '测试报告': '測試報告',
        '需求文档': '需求文件',
        '部署文档': '部署文件',
        '安装指南': '安裝指南',
        '培训材料': '培訓材料',
        '会议纪要': '會議紀錄',
        '项目计划': '專案計畫',
        '工作总结': '工作總結',
        '述职报告': '述職報告',
    }

def check_filename(file_path: str) -> List[Issue]:
    """检查文件名"""
    issues = []
    
    # 获取文件名
    filename = os.path.basename(file_path)
    name_without_ext = os.path.splitext(filename)[0]
    ext = os.path.splitext(filename)[1]
    
    # 1. 检查文件名长度
    if len(filename) > FileNameChecker.MAX_FILENAME_LENGTH:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.CRITICAL,
            message=f'文件名过长: {len(filename)} 字符（最大 {FileNameChecker.MAX_FILENAME_LENGTH}）',
            suggestion=f'建议缩短文件名至 {FileNameChecker.RECOMMENDED_FILENAME_LENGTH} 字符以内'
        ))
    elif len(filename) > FileNameChecker.RECOMMENDED_FILENAME_LENGTH:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.WARNING,
            message=f'文件名较长: {len(filename)} 字符',
            suggestion=f'建议缩短文件名至 {FileNameChecker.RECOMMENDED_FILENAME_LENGTH} 字符以内'
        ))
    
    # 2. 检查禁止字符
    for char in FileNameChecker.FORBIDDEN_CHARS:
        if char in filename:
            issues.append(Issue(
                category='文件名',
                severity=IssueSeverity.CRITICAL,
                message=f'文件名包含禁止字符: "{char}"',
                suggestion='使用下划线或连字符替代'
            ))
    
    # 3. 检查文件名中的简体中文
    issues.extend(check_filename_simplified_chinese(name_without_ext))
    
    # 4. 检查文件名中的术语
    issues.extend(check_filename_terms(name_without_ext))
    
    # 5. 检查文件名格式
    issues.extend(check_filename_format(name_without_ext))
    
    # 6. 检查文件扩展名
    issues.extend.check_filename_extension(filename, ext)
    
    return issues


def check_filename_simplified_chinese(name: str) -> List[Issue]:
    """检查文件名中的简体中文"""
    issues = []
    
    # 文件名中常见的简体中文
    simplified_in_filename = {
        '说明书': '說明書',
        '规格书': '規格書',
        '设计书': '設計書',
        '操作手册': '操作手冊',
        '用户手册': '使用者手冊',
        '技术文档': '技術文件',
        '测试报告': '測試報告',
        '需求文档': '需求文件',
        '部署文档': '部署文件',
        '安装指南': '安裝指南',
        '培训材料': '培訓材料',
        '会议纪要': '會議紀錄',
        '项目计划': '專案計畫',
        '工作总结': '工作總結',
        '述职报告': '述職報告',
    }
    
    for simplified, traditional in simplified_in_filename.items():
        if simplified in name:
            issues.append(Issue(
                category='文件名',
                severity=IssueSeverity.WARNING,
                message=f'文件名包含简体中文: "{simplified}"',
                suggestion=f'建议替换为繁体: "{traditional}"'
            ))
    
    return issues


def check_filename_terms(name: str) -> List[Issue]:
    """检查文件名中的术语"""
    issues = []
    
    # 检查台湾地区常用术语
    for mainland, taiwan in FileNameChecker.TW_FILENAME_TERMS.items():
        if mainland in name and mainland != taiwan:
            issues.append(Issue(
                category='文件名',
                severity=IssueSeverity.INFO,
                message=f'文件名术语: "{mainland}" -> "{taiwan}"',
                suggestion=f'建议使用台湾术语: "{taiwan}"'
            ))
    
    return issues


def check_filename_format(name: str) -> List[Issue]:
    """检查文件名格式"""
    issues = []
    
    # 检查是否包含空格
    if ' ' in name:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.INFO,
            message='文件名包含空格',
            suggestion='建议使用下划线或连字符替代空格'
        ))
    
    # 检查是否以数字开头
    if name and name[0].isdigit():
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.INFO,
            message='文件名以数字开头',
            suggestion='建议以字母或中文开头'
        ))
    
    # 检查是否包含特殊字符
    special_chars = re.findall(r'[!@#$%^&()\[\]{}+=|\\:;"\',.<>?/]', name)
    if special_chars:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.WARNING,
            message=f'文件名包含特殊字符: {"".join(set(special_chars))}',
            suggestion='建议移除或替换特殊字符'
        ))
    
    # 检查日期格式
    for pattern_name, pattern in FileNameChecker.FILENAME_PATTERNS.items():
        if re.search(pattern, name):
            if pattern_name.startswith('date'):
                # 检查日期格式是否使用了横线（台湾常用斜线）
                if '-' in re.search(pattern, name).group():
                    issues.append(Issue(
                        category='文件名',
                        severity=IssueSeverity.INFO,
                        message='文件名中的日期使用了横线',
                        suggestion='建议使用斜线或下划线，如 2024/01/01 或 2024_01_01'
                    ))
    
    return issues


def check_filename_extension(filename: str, ext: str) -> List[Issue]:
    """检查文件扩展名"""
    issues = []
    
    # 有效的文档扩展名
    valid_extensions = {
        '.docx', '.doc', '.pdf', '.md', '.txt', '.rst', '.html', '.htm',
        '.xlsx', '.xls', '.pptx', '.ppt', '.csv', '.json', '.yaml', '.yml'
    }
    
    # 检查扩展名是否有效
    if ext.lower() not in valid_extensions:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.WARNING,
            message=f'不常见的文件扩展名: "{ext}"',
            suggestion=f'建议使用常见的文档扩展名: {", ".join(list(valid_extensions)[:5])} 等'
        ))
    
    # 检查扩展名大小写
    if ext != ext.lower():
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.INFO,
            message=f'文件扩展名大小写不一致: "{ext}"',
            suggestion='建议使用小写扩展名'
        ))
    
    return issues
```

### 13.2 文件名检查集成

```python
def check_document_filename(file_path: str) -> List[Issue]:
    """检查文档文件名"""
    return check_filename(file_path)
```

## Phase 15: Word文档图表居中检查

### 15.1 图表居中检查规则

```python
class DocxFigureTableChecker:
    """Word文档图表居中检查器"""
    
    # 检查段落对齐方式
    ALIGNMENT_TYPES = {
        0: 'LEFT',      # 左对齐
        1: 'CENTER',    # 居中
        2: 'RIGHT',     # 右对齐
        3: 'JUSTIFY',   # 两端对齐
    }
    
    # 图表标题模式
    FIGURE_CAPTION_PATTERNS = [
        r'^(?:圖|图|Figure|Fig\.?)\s*\d+',  # 圖 1.1 或 Figure 1.1
        r'^(?:圖|图|Figure|Fig\.?)\s*[-—]\s*',  # 圖 - 或 Figure -
    ]
    
    TABLE_CAPTION_PATTERNS = [
        r'^(?:表|Table|Tab\.?)\s*\d+',  # 表 1.1 或 Table 1.1
        r'^(?:表|Table|Tab\.?)\s*[-—]\s*',  # 表 - 或 Table -
    ]

def check_docx_figure_table_centering(doc) -> List[Issue]:
    """检查Word文档中的图、表格是否居中"""
    issues = []
    
    # 遍历所有段落
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        
        # 检查是否是图片（通过分析段落中的run是否包含图片）
        has_image = False
        for run in para.runs:
            # 检查run的XML中是否包含图片元素
            if run._r.xml and 'drawing' in run._r.xml:
                has_image = True
                break
        
        # 如果是图片段落，检查是否居中
        if has_image:
            alignment = para.alignment
            if alignment is None or alignment != 1:  # 1 = CENTER
                alignment_name = DocxFigureTableChecker.ALIGNMENT_TYPES.get(alignment, '未知')
                issues.append(Issue(
                    category='图表居中',
                    severity=IssueSeverity.WARNING,
                    message=f'图片未居中（行{i+1}）',
                    line=i+1,
                    context=f'当前对齐方式: {alignment_name}',
                    suggestion='建议将图片设置为居中对齐'
                ))
        
        # 检查是否是图标题
        for pattern in DocxFigureTableChecker.FIGURE_CAPTION_PATTERNS:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = DocxFigureTableChecker.ALIGNMENT_TYPES.get(alignment, '未知')
                    issues.append(Issue(
                        category='图表居中',
                        severity=IssueSeverity.WARNING,
                        message=f'图标题未居中: "{text[:30]}..."',
                        line=i+1,
                        context=f'当前对齐方式: {alignment_name}',
                        suggestion='建议将图标题设置为居中对齐'
                    ))
                break
        
        # 检查是否是表标题
        for pattern in DocxFigureTableChecker.TABLE_CAPTION_PATTERNS:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = DocxFigureTableChecker.ALIGNMENT_TYPES.get(alignment, '未知')
                    issues.append(Issue(
                        category='图表居中',
                        severity=IssueSeverity.WARNING,
                        message=f'表标题未居中: "{text[:30]}..."',
                        line=i+1,
                        context=f'当前对齐方式: {alignment_name}',
                        suggestion='建议将表标题设置为居中对齐'
                    ))
                break
    
    # 检查表格
    for i, table in enumerate(doc.tables):
        # 获取表格的对齐方式
        # 表格对齐方式在表格的属性中
        try:
            tbl = table._tbl
            tblPr = tbl.tblPr if tbl.tblPr is not None else tbl._add_tblPr()
            
            # 检查表格对齐方式
            jc = tblPr.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}jc')
            if jc is not None:
                val = jc.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')
                if val != 'center':
                    issues.append(Issue(
                        category='图表居中',
                        severity=IssueSeverity.WARNING,
                        message=f'表格未居中（第{i+1}个表格）',
                        suggestion='建议将表格设置为居中对齐'
                    ))
            else:
                # 如果没有设置对齐方式，默认是左对齐
                issues.append(Issue(
                    category='图表居中',
                    severity=IssueSeverity.WARNING,
                    message=f'表格未设置对齐方式（第{i+1}个表格，默认左对齐）',
                    suggestion='建议将表格设置为居中对齐'
                ))
        except Exception as e:
            # 如果检查表格属性时出错，记录但不中断
            pass
    
    return issues


def check_docx_captions_centering(doc) -> List[Issue]:
    """检查Word文档中的标题是否居中"""
    issues = []
    
    # 图表标题模式
    figure_patterns = [
        r'^(?:圖|图|Figure|Fig\.?)\s*\d+',
        r'^(?:圖|图|Figure|Fig\.?)\s*[-—]\s*',
    ]
    
    table_patterns = [
        r'^(?:表|Table|Tab\.?)\s*\d+',
        r'^(?:表|Table|Tab\.?)\s*[-—]\s*',
    ]
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        
        # 检查图标题
        for pattern in figure_patterns:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = DocxFigureTableChecker.ALIGNMENT_TYPES.get(alignment, '未知')
                    issues.append(Issue(
                        category='图表居中',
                        severity=IssueSeverity.WARNING,
                        message=f'图标题未居中: "{text[:30]}..."',
                        line=i+1,
                        context=f'当前对齐方式: {alignment_name}',
                        suggestion='建议将图标题设置为居中对齐'
                    ))
                break
        
        # 检查表标题
        for pattern in table_patterns:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = DocxFigureTableChecker.ALIGNMENT_TYPES.get(alignment, '未知')
                    issues.append(Issue(
                        category='图表居中',
                        severity=IssueSeverity.WARNING,
                        message=f'表标题未居中: "{text[:30]}..."',
                        line=i+1,
                        context=f'当前对齐方式: {alignment_name}',
                        suggestion='建议将表标题设置为居中对齐'
                    ))
                break
    
    return issues
```

### 15.2 图表居中检查集成

```python
def check_docx_alignment(doc) -> List[Issue]:
    """检查Word文档中的对齐方式"""
    issues = []
    
    # 检查图片和表格居中
    issues.extend(check_docx_figure_table_centering(doc))
    
    # 检查标题居中
    issues.extend(check_docx_captions_centering(doc))
    
    return issues
```

## Phase 16: 综合报告生成

### 8.1 检查报告

```python
def generate_review_report(doc_path, issues):
    """生成检查报告"""
    report = {
        'document': doc_path,
        'summary': {
            'total_issues': len(issues),
            'critical': len([i for i in issues if i.get('severity') == 'critical']),
            'warning': len([i for i in issues if i.get('severity') == 'warning']),
            'info': len([i for i in issues if i.get('severity') == 'info'])
        },
        'categories': {},
        'issues': issues
    }
    
    # 按类别分组
    for issue in issues:
        category = issue.get('category', 'other')
        if category not in report['categories']:
            report['categories'][category] = []
        report['categories'][category].append(issue)
    
    return report

def print_report(report):
    """打印检查报告"""
    print(f"=" * 60)
    print(f"文档检查报告")
    print(f"=" * 60)
    print(f"文件: {report['document']}")
    print(f"总问题数: {report['summary']['total_issues']}")
    print(f"  - 严重: {report['summary']['critical']}")
    print(f"  - 警告: {report['summary']['warning']}")
    print(f"  - 信息: {report['summary']['info']}")
    print()
    
    for category, issues in report['categories'].items():
        print(f"【{category}】")
        for issue in issues:
            print(f"  - {issue.get('message', str(issue))}")
        print()
```

## 完整检查流程

```python
def review_taiwan_document(file_path):
    """完整检查流程"""
    print(f"开始检查文档: {file_path}")
    
    # 1. 解析文档
    if file_path.endswith('.docx'):
        doc_info = parse_docx(file_path)
    elif file_path.endswith('.md'):
        doc_info = parse_markdown(file_path)
    else:
        raise ValueError("不支持的文件格式")
    
    # 2. 收集所有问题
    all_issues = []
    
    # 语言检查
    for para in doc_info.get('paragraphs', []):
        text = para['text']
        all_issues.extend(check_simplified_chinese(text))
        all_issues.extend(check_taiwan_terms(text))
    
    # 章节序号检查
    all_issues.extend(validate_section_numbering(doc_info.get('sections', [])))
    
    # 图表序号检查
    all_issues.extend(check_figure_table_numbering(doc_info))
    
    # 引用一致性检查
    all_issues.extend(validate_references(doc_info))
    
    # 格式检查
    # ...
    
    # 3. 生成报告
    report = generate_review_report(file_path, all_issues)
    print_report(report)
    
    return report
```
## 完整检查流程
## 使用模式（重要：默认不修改文档）

| 模式 | 命令 | 行为 |
|------|------|------|
| 仅检查（默认） | `python check_taiwan_doc.py document.md` | 生成报告+PLAN，不修改文件 |
| 生成修改计划 | `python check_taiwan_doc.py document.md --plan-only -o plan.txt` | 仅输出PLAN |
| 自动修复 | `python check_taiwan_doc.py document.md --auto-fix` | 自动修复所有问题 |
| 交互式修复 | `python check_taiwan_doc.py document.md --interactive` | 逐个确认修复 |

**默认行为原则：** 用户说"检查文档"时，只出报告和PLAN，不改文件。用户说"修改"或"修复"时，才执行修改。用户说"发现了就改"时，使用 `--auto-fix`。

## 检查项总览

| 类别 | 检查内容 | 优先级 |
|------|---------|--------|
| 语言 | 繁体中文验证、简繁混用检测 | P0 |
| 术语 | 台湾IT专业术语验证（200+对照） | P0 |
| 结构 | 章节序号连续性、层级规范 | P1 |
| 图表 | 图表序号连续性、标题规范 | P1 |
| 引用 | 引用源存在性、序号一致性 | P1 |
| 目录 | 目录索引与文档章节一致性 | P1 |
| 标题 | 同级标题格式一致性（字体/大小/加粗） | P1 |
| 代码 | 代码块闭合、语言标签、行内代码 | P1 |
| 标点 | 中英文标点规则、配对、全角半角 | P2 |
| 格式 | 字体字号、段落格式 | P2 |
| 其他 | 日期/数字格式 | P2 |
│  2. 执行所有检查                                               │
│     ↓                                                        │
│  3. 生成检查报告                                               │
│     ↓                                                        │
│  4. 生成修改计划（PLAN）                                        │
│     ↓                                                        │
│  5. 展示给用户确认                                              │
│     ↓                                                        │
│  ┌─────────────────┐                                          │
│  │ 用户确认修改？    │                                          │
│  └─────────────────┘                                          │
│     ↓            ↓                                            │
│   [确认]      [取消]                                           │
│     ↓            ↓                                            │
│  6. 执行修改     7. 结束                                        │
│     ↓                                                        │
│  8. 生成修改报告                                               │
└─────────────────────────────────────────────────────────────┘
```

## 修改计划（PLAN）格式

```markdown
# 文档检查修改计划

## 检查摘要
- 文档: document.md
- 总问题数: 25
- 严重: 3, 警告: 18, 信息: 4

## 修改项目

### 1. [严重] 语言检查
**问题**: 检测到简体中文 "文件" (行36)
**修改**: "文件" → "檔案"
**位置**: 第36行

### 2. [警告] 代码排版
**问题**: 代码块缺少语言标签 (行62)
**修改**: 添加语言标签 ```bash
**位置**: 第62行

### 3. [信息] 标题格式
**问题**: 第2级标题编号风格不一致
**修改**: 建议统一标题编号风格
**位置**: 第16, 26, 32行

---

## 执行选项
1. 全部修改 (y)
2. 选择性修改 (s)
3. 取消 (n)
```

## 使用示例

### 检查 Word 文档

```python
# 检查单个文档
report = review_taiwan_document('/path/to/document.docx')

# 批量检查
import glob
for doc in glob.glob('/path/to/docs/*.docx'):
    review_taiwan_document(doc)
```

### 检查 Markdown 文档

```python
# 检查单个文档
report = review_taiwan_document('/path/to/document.md')
```

### 自定义术语表

```python
# 扩展术语表
CUSTOM_TERMS = {
    '自定义术语1': '台灣對應術語1',
    '自定义术语2': '台灣對應術語2',
}

# 在检查时使用
def check_custom_terms(text, terms):
    issues = []
    for mainland, taiwan in terms.items():
        if mainland != taiwan and mainland in text:
            issues.append({
                'type': 'custom_term',
                'mainland': mainland,
                'taiwan': taiwan
            })
    return issues
```

## 常见问题

### Q1: 如何处理简体转繁体后的术语问题？
A: 简单的简繁转换可能产生不符合台湾习惯的术语。建议：
1. 先进行简繁转换
2. 再进行术语替换
3. 最后进行人工校对

### Q2: 如何自定义检查规则？
A: 可以通过扩展 `TW_IT_TERMS` 字典或创建自定义检查函数来实现。

### Q3: 如何处理特殊领域的术语？
A: 建议创建领域特定的术语表，如医疗、法律等专业术语表。

## 依赖库

```bash
pip install python-docx opencc-python-reimplemented
```

## Pitfalls

### Python dataclass 定义顺序
`@dataclass` 装饰器必须在类定义之前，且所有被引用的类型必须先定义。常见错误：先写类体再补装饰器，或重复定义同一个类。

### dataclass vs dict 访问方式
dataclass 实例用属性访问（`info.paragraphs`），**不是** `info.get('paragraphs')`。`get()` 是 dict 方法，对 dataclass 会报 `AttributeError`。

### 目录匹配中的短标题陷阱
匹配目录条目和文档章节时，短标题（如"目录"、"概述"）容易误匹配。匹配包含关系时必须设置最小长度阈值（如 `len(title) > 3`），否则"目录"会匹配到"目录中存在但文档中不存在"这样的文本。

### 代码块反引号计数
检查行内代码闭合时，必须排除代码块的 ` ``` ` 反引号。直接 `text.count('`')` 会包含代码块的6个反引号，导致误判。

### 报告显示截断
`generate_report` 默认限制每类显示20条。如果问题超过20条，需要调高限制或输出 JSON 格式。

## 更新记录

- 2026-07-01: 初始版本，包含语言/术语/序号/引用/标点/代码/标题/目录检查
- 2026-07-01: 增加修改计划（PLAN）功能，默认不修改文档
