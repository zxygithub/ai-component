#!/usr/bin/env python3
"""
台湾交付文档质量检查脚本

使用方法:
    python check_taiwan_doc.py <文件路径> [选项]

选项:
    --output, -o    输出报告文件路径
    --format, -f    输出格式 (text/json/html)
    --verbose, -v   显示详细信息
    --fix           自动修复简单问题
"""

import sys
import os
import re
import json
import argparse
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Set
from dataclasses import dataclass, field, asdict
from enum import Enum

# 尝试导入依赖
try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False
    print("警告: python-docx 未安装，无法检查 Word 文档")
    print("安装命令: pip install python-docx")

try:
    from opencc import OpenCC
    HAS_OPENCC = True
except ImportError:
    HAS_OPENCC = False
    print("警告: opencc-python-reimplemented 未安装，简繁检查功能受限")
    print("安装命令: pip install opencc-python-reimplemented")


# ==================== 配置 ====================
class IssueSeverity(Enum):
    CRITICAL = "critical"
    WARNING = "warning"
    INFO = "info"


@dataclass
class Issue:
    """文档问题"""
    category: str
    severity: IssueSeverity
    message: str
    line: Optional[int] = None
    context: Optional[str] = None
    suggestion: Optional[str] = None
    fix_action: Optional[str] = None  # 修复动作描述
    fix_position: Optional[Dict] = None  # 修复位置信息


@dataclass
class FixPlan:
    """修改计划"""
    issue: Issue
    action: str  # 修复动作
    old_text: Optional[str] = None  # 原文本
    new_text: Optional[str] = None  # 新文本
    confirmed: bool = False  # 是否已确认


def generate_fix_plan(issues: List[Issue]) -> List[FixPlan]:
    """生成修改计划"""
    plans = []
    
    for issue in issues:
        plan = FixPlan(
            issue=issue,
            action=issue.fix_action or issue.suggestion or "需要手动检查",
            old_text=issue.context,
            new_text=None
        )
        
        # 根据问题类型生成具体的修复建议
        if issue.category == '语言检查':
            if '简体中文' in issue.message:
                # 提取简体词和繁体词
                match = re.search(r'"(.+?)"', issue.message)
                if match:
                    simplified = match.group(1)
                    # 查找对应的繁体词
                    if simplified in SIMPLIFIED_MARKERS:
                        traditional = SIMPLIFIED_MARKERS[simplified]
                        plan.action = f'替换简体词: "{simplified}" → "{traditional}"'
                        plan.old_text = simplified
                        plan.new_text = traditional
        
        elif issue.category == '术语检查':
            if '术语不符' in issue.message:
                match = re.search(r'"(.+?)" -> "(.+?)"', issue.message)
                if match:
                    plan.old_text = match.group(1)
                    plan.new_text = match.group(2)
                    plan.action = f'替换术语: "{match.group(1)}" → "{match.group(2)}"'
        
        elif issue.category == '代码排版':
            if '缺少语言标签' in issue.message:
                plan.action = '添加语言标签（如```python）'
            elif '未正确闭合' in issue.message:
                plan.action = '添加缺失的```闭合标记'
            elif '内容为空' in issue.message:
                plan.action = '填充代码内容或删除空代码块'
        
        plans.append(plan)
    
    return plans


def format_fix_plan(file_path: str, issues: List[Issue], plans: List[FixPlan]) -> str:
    """格式化修改计划"""
    lines = []
    lines.append("# 文档检查修改计划")
    lines.append("")
    lines.append("## 检查摘要")
    lines.append(f"- 文档: {file_path}")
    lines.append(f"- 总问题数: {len(issues)}")
    
    critical = len([i for i in issues if i.severity == IssueSeverity.CRITICAL])
    warning = len([i for i in issues if i.severity == IssueSeverity.WARNING])
    info = len([i for i in issues if i.severity == IssueSeverity.INFO])
    lines.append(f"- 严重: {critical}, 警告: {warning}, 信息: {info}")
    lines.append("")
    lines.append("## 修改项目")
    lines.append("")
    
    # 按类别分组
    categories = {}
    for i, (issue, plan) in enumerate(zip(issues, plans)):
        cat = issue.category
        if cat not in categories:
            categories[cat] = []
        categories[cat].append((i + 1, issue, plan))
    
    item_num = 1
    for cat, items in categories.items():
        lines.append(f"### {cat}")
        for idx, issue, plan in items:
            severity_map = {
                IssueSeverity.CRITICAL: "严重",
                IssueSeverity.WARNING: "警告",
                IssueSeverity.INFO: "信息"
            }
            severity_text = severity_map.get(issue.severity, "未知")
            
            lines.append(f"**{idx}. [{severity_text}] {issue.message}**")
            lines.append(f"- 位置: {'行' + str(issue.line) if issue.line else '未知'}")
            lines.append(f"- 修改建议: {plan.action}")
            if plan.old_text and plan.new_text:
                lines.append(f"- 修改内容: \"{plan.old_text}\" → \"{plan.new_text}\"")
            lines.append("")
    
    lines.append("---")
    lines.append("")
    lines.append("## 执行选项")
    lines.append("1. 全部修改 (y)")
    lines.append("2. 选择性修改 (s)")
    lines.append("3. 取消 (n)")
    
    return "\n".join(lines)


@dataclass
class DocumentInfo:
    """文档信息"""
    file_path: str
    file_type: str
    paragraphs: List[Dict] = field(default_factory=list)
    sections: List[Dict] = field(default_factory=list)
    tables: List[Dict] = field(default_factory=list)
    figures: List[Dict] = field(default_factory=list)
    images: List[Dict] = field(default_factory=list)


# ==================== 术语表 ====================

# 台湾IT专业术语对照表（大陆 -> 台湾）
TW_IT_TERMS = {
    # 基础概念
    '服务器': '伺服器',
    '数据库': '資料庫',
    '操作系统': '作業系統',
    '笔记本电脑': '筆記型電腦',
    '台式电脑': '桌上型電腦',
    '软件': '軟體',
    '硬件': '硬體',
    '固件': '韌體',
    
    # 网络相关
    '交换机': '交換器',
    '防火墙': '防火牆',
    '域名': '網域',
    '网址': '網址',
    '带宽': '頻寬',
    '信号': '訊號',
    '频道': '頻道',
    
    # 软件开发
    '代码': '程式碼',
    '编程': '程式設計',
    '程序员': '程式設計師',
    '驱动程序': '驅動程式',
    '插件': '外掛',
    '接口': '介面',
    '模块': '模組',
    '框架': '架構',
    '库': '函式庫',
    '编译器': '編譯器',
    '解释器': '直譯器',
    '调试器': '除錯器',
    
    # 数据相关
    '数据': '資料',
    '大数据': '大資料',
    '云计算': '雲端運算',
    '人工智能': '人工智慧',
    '机器学习': '機器學習',
    '深度学习': '深度學習',
    '算法': '演算法',
    '数据挖掘': '資料探勘',
    '数据分析': '資料分析',
    '数据集': '資料集',
    
    # 界面相关
    '用户界面': '使用者介面',
    '图形界面': '圖形介面',
    '命令行': '命令列',
    '窗口': '視窗',
    '图标': '圖示',
    '菜单': '選單',
    '工具栏': '工具列',
    '状态栏': '狀態列',
    '对话框': '對話方塊',
    
    # 存储相关
    '硬盘': '硬碟',
    '内存': '記憶體',
    '闪存': '快閃記憶體',
    'U盘': '隨身碟',
    '移动硬盘': '外接硬碟',
    '缓存': '快取',
    '队列': '佇列',
    '栈': '堆疊',
    
    # 办公相关
    '电子表格': '試算表',
    '演示文稿': '簡報',
    '幻灯片': '投影片',
    '收件箱': '收件匣',
    '发件匣': '寄件匣',
    '已发送': '已傳送',
    '已删除': '已刪除',
    
    # 网络服务
    '网站': '網站',
    '网页': '網頁',
    '浏览器': '瀏覽器',
    '搜索引擎': '搜尋引擎',
    '搜索': '搜尋',
    '链接': '連結',
    '收藏夹': '收藏夾',
    '历史记录': '歷史紀錄',
    '刷新': '重新整理',
    '加载': '載入',
    
    # 安全相关
    '密码': '密碼',
    '认证': '驗證',
    '授权': '授權',
    '病毒': '病毒',
    '木马': '木馬',
    '恶意软件': '惡意軟體',
    '入侵检测': '入侵偵測',
    '访问控制': '存取控制',
    
    # 硬件设备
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
    '蓝牙': '藍牙',
    
    # 操作系统
    '文件管理器': '檔案總管',
    '任务管理器': '工作管理員',
    '控制面板': '控制台',
    '注册表': '登錄檔',
    '命令提示符': '命令提示字元',
    '终端': '終端機',
    '任务栏': '工作列',
    '剪贴簿': '剪貼簿',
    '快捷方式': '捷徑',
    '属性': '內容',
    '设置': '設定',
    
    # 云服务
    '云存储': '雲端儲存',
    '虚拟机': '虛擬機',
    '微服务': '微服務',
    '负载均衡': '負載平衡',
    '弹性伸缩': '彈性伸縮',
    '无服务器': '無伺服器',
    '边缘计算': '邊緣運算',
    '物联网': '物聯網',
    '区块链': '區塊鏈',
    
    # 开发工具
    '集成开发环境': '整合開發環境',
    '版本控制': '版本控制',
    '代码审查': '程式碼審查',
    '持续集成': '持續整合',
    '持续交付': '持續交付',
    '自动化测试': '自動化測試',
    '单元测试': '單元測試',
    '集成测试': '整合測試',
    '压力测试': '壓力測試',
    '性能测试': '效能測試',
    '部署': '部署',
    '发布': '發布',
    '回滚': '回復',
    
    # 移动开发
    '应用程序': '應用程式',
    '应用商店': '應用程式商店',
    '推送通知': '推播通知',
    '位置服务': '定位服務',
    '离线模式': '離線模式',
    '后台运行': '背景執行',
    '权限': '權限',
    '沙盒': '沙箱',
    
    # 网络协议
    '协议': '協定',
    '数据包': '封包',
    '端口': '埠',
    '套接字': '插座',
    '连接': '連線',
    '断开': '斷線',
    '握手': '交握',
    '超时': '逾時',
    '重试': '重試',
    '负载': '負載',
}

# 常见简体中文特征词（在繁体文档中不应出现）
SIMPLIFIED_MARKERS = {
    '软件': '軟體',
    '程序': '程式',
    '数据': '資料',
    '网络': '網路',
    '系统': '系統',
    '配置': '設定',
    '用户': '使用者',
    '文件': '檔案',
    '信息': '資訊',
    '服务': '服務',
    '接口': '介面',
    '模块': '模組',
    '代码': '程式碼',
    '编程': '程式設計',
    '数据库': '資料庫',
    '服务器': '伺服器',
    '浏览器': '瀏覽器',
    '网站': '網站',
    '下载': '下載',
    '上传': '上傳',
}


# ==================== 文档解析 ====================

def parse_docx(file_path: str) -> DocumentInfo:
    """解析Word文档"""
    if not HAS_DOCX:
        raise ImportError("需要安装 python-docx: pip install python-docx")
    
    doc = Document(file_path)
    info = DocumentInfo(file_path=file_path, file_type='docx')
    
    # 解析段落
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue
        
        para_info = {
            'index': i,
            'text': text,
            'style': para.style.name if para.style else None,
            'level': get_heading_level(para),
            'has_numbering': bool(re.match(r'^[\d一二三四五六七八九十]+[\.、\s]', text))
        }
        info.paragraphs.append(para_info)
        
        # 提取章节信息
        if para_info['level'] > 0:
            info.sections.append({
                'index': i,
                'level': para_info['level'],
                'title': text,
                'has_numbering': para_info['has_numbering']
            })
    
    # 解析表格
    for i, table in enumerate(doc.tables):
        rows = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(cells)
        info.tables.append({
            'index': i,
            'rows': rows
        })
    
    return info


def get_heading_level(para) -> int:
    """获取标题层级"""
    if para.style and para.style.name.startswith('Heading'):
        try:
            return int(para.style.name.replace('Heading ', ''))
        except:
            return 0
    return 0


def parse_markdown(file_path: str) -> DocumentInfo:
    """解析Markdown文档"""
    with open(file_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    lines = content.split('\n')
    info = DocumentInfo(file_path=file_path, file_type='md')
    
    for i, line in enumerate(lines):
        # 检测标题
        heading_match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if heading_match:
            level = len(heading_match.group(1))
            title = heading_match.group(2).strip()
            info.sections.append({
                'index': i,
                'level': level,
                'title': title,
                'has_numbering': bool(re.match(r'^[\d一二三四五六七八九十]+[\.、\s]', title))
            })
            info.paragraphs.append({
                'index': i,
                'text': title,
                'style': f'Heading {level}',
                'level': level,
                'has_numbering': bool(re.match(r'^[\d一二三四五六七八九十]+[\.、\s]', title))
            })
        
        # 检测图片引用
        img_matches = re.findall(r'!\[(.*?)\]\((.*?)\)', line)
        for alt, url in img_matches:
            info.figures.append({
                'index': i,
                'alt': alt,
                'url': url
            })
        
        # 检测表格行（简单检测）
        if line.strip().startswith('|') and '|' in line[1:]:
            # 跳过分隔行
            if re.match(r'^\|[\s\-:]+\|', line):
                continue
            cells = [c.strip() for c in line.split('|')[1:-1]]
            if cells:
                info.paragraphs.append({
                    'index': i,
                    'text': ' '.join(cells),
                    'style': 'Table',
                    'level': 0,
                    'has_numbering': False
                })
    
    return info


# ==================== 检查函数 ====================

def check_simplified_chinese(text: str, line: int = None) -> List[Issue]:
    """检查简体中文"""
    issues = []
    
    for simplified, traditional in SIMPLIFIED_MARKERS.items():
        if simplified in text:
            ctx_start = max(0, text.index(simplified) - 20)
            ctx_end = min(len(text), text.index(simplified) + len(simplified) + 20)
            issues.append(Issue(
                category='语言检查',
                severity=IssueSeverity.CRITICAL,
                message=f'检测到简体中文: "{simplified}"',
                line=line,
                context=text[ctx_start:ctx_end],
                suggestion=f'建议替换为繁体: "{traditional}"'
            ))
    
    return issues


def check_taiwan_terms(text: str, line: int = None) -> List[Issue]:
    """检查台湾术语"""
    issues = []
    
    for mainland, taiwan in TW_IT_TERMS.items():
        if mainland != taiwan and mainland in text:
            ctx_start = max(0, text.index(mainland) - 20)
            ctx_end = min(len(text), text.index(mainland) + len(mainland) + 20)
            issues.append(Issue(
                category='术语检查',
                severity=IssueSeverity.WARNING,
                message=f'术语不符: "{mainland}" -> "{taiwan}"',
                line=line,
                context=text[ctx_start:ctx_end],
                suggestion=f'建议使用台湾术语: "{taiwan}"'
            ))
    
    return issues


def check_section_numbering(sections: List[Dict]) -> List[Issue]:
    """检查章节序号"""
    issues = []
    
    if not sections:
        return issues
    
    # 按层级分组
    level_groups: Dict[int, List[Dict]] = {}
    for section in sections:
        level = section['level']
        if level not in level_groups:
            level_groups[level] = []
        level_groups[level].append(section)
    
    # 检查每个层级的序号连续性
    for level, group in level_groups.items():
        if len(group) < 2:
            continue
        
        # 提取序号
        numbers = []
        for section in group:
            match = re.match(r'^([\d\.]+)\s', section['title'])
            if match:
                numbers.append(match.group(1))
        
        if len(numbers) < 2:
            continue
        
        # 检查连续性
        for i in range(1, len(numbers)):
            prev = numbers[i-1]
            curr = numbers[i]
            
            # 简单检查：主版本号应该连续
            try:
                prev_parts = prev.rstrip('.').split('.')
                curr_parts = curr.rstrip('.').split('.')
                
                # 检查层级是否匹配
                if len(curr_parts) != level:
                    issues.append(Issue(
                        category='章节序号',
                        severity=IssueSeverity.WARNING,
                        message=f'序号层级不匹配: "{curr}" (期望层级 {level})',
                        line=group[i].get('index'),
                        context=group[i]['title']
                    ))
                    continue
                
                # 检查连续性（仅检查同级）
                if len(prev_parts) == len(curr_parts):
                    for j in range(len(prev_parts)-1):
                        if prev_parts[j] != curr_parts[j]:
                            break
                    else:
                        if int(curr_parts[-1]) - int(prev_parts[-1]) != 1:
                            issues.append(Issue(
                                category='章节序号',
                                severity=IssueSeverity.CRITICAL,
                                message=f'序号不连续: "{prev}" -> "{curr}"',
                                line=group[i].get('index'),
                                context=group[i]['title']
                            ))
            except (ValueError, IndexError):
                pass
    
    return issues


def check_figure_table_numbering(info: DocumentInfo) -> List[Issue]:
    """检查图表序号"""
    issues = []
    
    figures = []
    tables = []
    
    # 图标题模式
    fig_patterns = [
        r'^(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)[\.、:\s]',
        r'^(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]
    
    # 表标题模式
    tab_patterns = [
        r'^(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)[\.、:\s]',
        r'^(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]
    
    for para in info.paragraphs:
        text = para['text'].strip()
        
        # 检查图
        for pattern in fig_patterns:
            match = re.match(pattern, text)
            if match:
                figures.append({
                    'number': match.group(1),
                    'text': text,
                    'line': para.get('index')
                })
                break
        
        # 检查表
        for pattern in tab_patterns:
            match = re.match(pattern, text)
            if match:
                tables.append({
                    'number': match.group(1),
                    'text': text,
                    'line': para.get('index')
                })
                break
    
    # 检查图序号连续性
    issues.extend(_check_number_sequence(figures, '图'))
    
    # 检查表格序号连续性
    issues.extend(_check_number_sequence(tables, '表'))
    
    return issues


def _check_number_sequence(items: List[Dict], item_type: str) -> List[Issue]:
    """检查序号序列连续性"""
    issues = []
    
    if len(items) < 2:
        return issues
    
    def parse_number(num_str: str) -> Tuple:
        parts = re.split(r'[-\.]', num_str)
        return tuple(int(p) for p in parts if p.isdigit())
    
    # 按章节分组
    chapter_groups: Dict[int, List] = {}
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
        
        numbers.sort()
        
        for i in range(1, len(numbers)):
            prev = numbers[i-1]
            curr = numbers[i]
            
            if len(prev) == len(curr):
                for j in range(len(prev)-1):
                    if prev[j] != curr[j]:
                        break
                else:
                    if curr[-1] - prev[-1] != 1:
                        issues.append(Issue(
                            category=f'{item_type}序号',
                            severity=IssueSeverity.CRITICAL,
                            message=f'{item_type}序号不连续: {prev} -> {curr}',
                            line=group[i].get('line'),
                            context=group[i]['text'][:50]
                        ))
    
    return issues


def check_references(info: DocumentInfo) -> List[Issue]:
    """检查引用一致性"""
    issues = []
    
    # 收集所有定义的章节、图、表
    defined_sections: Set[str] = set()
    defined_figures: Set[str] = set()
    defined_tables: Set[str] = set()
    
    for section in info.sections:
        match = re.match(r'^([\d\.]+)\s', section['title'])
        if match:
            defined_sections.add(match.group(1))
    
    for para in info.paragraphs:
        text = para['text']
        
        # 图
        fig_match = re.match(r'^(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)', text)
        if fig_match:
            defined_figures.add(fig_match.group(1))
        
        # 表
        tab_match = re.match(r'^(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)', text)
        if tab_match:
            defined_tables.add(tab_match.group(1))
    
    # 引用模式
    section_ref_patterns = [
        r'(?:參見|参见|见|See)\s*(?:第?\s*(\d+(?:[-\.]\d+)*)\s*章?)',
        r'(\d+(?:[-\.]\d+)*)\s*節',
    ]
    
    figure_ref_patterns = [
        r'(?:如|參見|参见|见|See)\s*(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)',
        r'(?:圖|图|Figure|Fig\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]
    
    table_ref_patterns = [
        r'(?:如|參見|参见|见|See)\s*(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)',
        r'(?:表|Table|Tab\.?)\s*(\d+(?:[-\.]\d+)*)',
    ]
    
    # 检查所有引用
    for para in info.paragraphs:
        text = para['text']
        
        # 章节引用
        for pattern in section_ref_patterns:
            for match in re.finditer(pattern, text):
                ref = match.group(1)
                if ref not in defined_sections:
                    issues.append(Issue(
                        category='引用检查',
                        severity=IssueSeverity.CRITICAL,
                        message=f'章节引用不存在: "{ref}"',
                        line=para.get('index'),
                        context=text[:50]
                    ))
        
        # 图引用
        for pattern in figure_ref_patterns:
            for match in re.finditer(pattern, text):
                ref = match.group(1)
                if ref not in defined_figures:
                    issues.append(Issue(
                        category='引用检查',
                        severity=IssueSeverity.CRITICAL,
                        message=f'图引用不存在: "{ref}"',
                        line=para.get('index'),
                        context=text[:50]
                    ))
        
        # 表引用
        for pattern in table_ref_patterns:
            for match in re.finditer(pattern, text):
                ref = match.group(1)
                if ref not in defined_tables:
                    issues.append(Issue(
                        category='引用检查',
                        severity=IssueSeverity.CRITICAL,
                        message=f'表引用不存在: "{ref}"',
                        line=para.get('index'),
                        context=text[:50]
                    ))
    
    return issues


def check_punctuation(text: str, line: int = None) -> List[Issue]:
    """检查标点符号"""
    issues = []
    
    # 1. 检查中文上下文中的英文标点
    common_errors = [
        (r'[\u4e00-\u9fff],', '，', '中文后使用英文逗号'),
        (r'[\u4e00-\u9fff]\.', '。', '中文后使用英文句号'),
        (r'[\u4e00-\u9fff];', '；', '中文后使用英文分号'),
        (r'[\u4e00-\u9fff]:', '：', '中文后使用英文冒号'),
        (r'[\u4e00-\u9fff]!', '！', '中文后使用英文感叹号'),
        (r'[\u4e00-\u9fff]\?', '？', '中文后使用英文问号'),
        (r',[\u4e00-\u9fff]', '，', '中文前使用英文逗号'),
        (r'\.[\u4e00-\u9fff]', '。', '中文前使用英文句号'),
    ]
    
    for error_pattern, correct, description in common_errors:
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


def check_date_format(text: str, line: int = None) -> List[Issue]:
    """检查日期格式"""
    issues = []
    
    # ISO格式在台湾不常用
    iso_pattern = r'\d{4}-\d{2}-\d{2}'
    for match in re.finditer(iso_pattern, text):
        issues.append(Issue(
            category='日期格式',
            severity=IssueSeverity.INFO,
            message=f'使用了ISO日期格式: "{match.group()}"',
            line=line,
            suggestion='建议使用 2024/06/30 或 2024年6月30日 格式'
        ))
    
    return issues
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
    
    # 如果没有找到代码块，但有```标记，尝试查找未闭合的代码块
    if not code_blocks and '```' in text:
        # 查找所有```的位置
        positions = [m.start() for m in re.finditer(r'```', text)]
        if len(positions) % 2 != 0:
            # 有未闭合的代码块
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.CRITICAL,
                message='代码块未正确闭合（缺少```）',
                line=line,
                suggestion='确保每个代码块都有开始和结束的```'
            ))
    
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


def check_code_language_tag(text: str, line: int = None) -> List[Issue]:
    """检查代码块语言标签"""
    issues = []
    
    # 有效的语言标签
    valid_language_tags = {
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
    
    # 提取语言标签
    match = re.match(r'^```(\w+)', text.strip())
    if match:
        lang = match.group(1).lower()
        if lang not in valid_language_tags:
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.INFO,
                message=f'未知的代码语言标签: {lang}',
                line=line,
                suggestion=f'有效的语言标签包括: python, javascript, sql, bash 等'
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
            issues.append(Issue(
                category='代码排版',
                severity=IssueSeverity.WARNING,
                message=f'检测到{code_type}，但未使用代码块包裹',
                line=line,
                suggestion=f'建议使用```代码块包裹{code_type}'
            ))
            break
    
    return issues


def check_heading_format_consistency(doc_info: DocumentInfo) -> List[Issue]:
    """检查标题格式一致性"""
    issues = []
    
    # 按级别分组标题
    level_formats = {}
    
    for para in doc_info.paragraphs:
        level = para.get('level', 0)
        if level > 0:
            if level not in level_formats:
                level_formats[level] = {
                    'count': 0,
                    'styles': set(),
                    'font_sizes': set(),
                    'font_names': set(),
                    'bold_values': set(),
                    'samples': []
                }
            
            level_formats[level]['count'] += 1
            level_formats[level]['styles'].add(para.get('style', ''))
            
            # 收集格式信息（如果有）
            if 'font_size' in para:
                level_formats[level]['font_sizes'].add(para['font_size'])
            if 'font_name' in para:
                level_formats[level]['font_names'].add(para['font_name'])
            if 'bold' in para:
                level_formats[level]['bold_values'].add(para['bold'])
            
            # 保存样本
            if len(level_formats[level]['samples']) < 3:
                level_formats[level]['samples'].append(para['text'][:50])
    
    # 检查每个级别的格式一致性
    for level, format_info in level_formats.items():
        if format_info['count'] < 2:
            continue
        
        # 检查样式一致性
        if len(format_info['styles']) > 1:
            issues.append(Issue(
                category='标题格式',
                severity=IssueSeverity.WARNING,
                message=f'第{level}级标题使用了多种样式: {format_info["styles"]}',
                suggestion='建议统一使用相同的样式'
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
def check_filename(file_path: str) -> List[Issue]:
    """检查文件名"""
    issues = []
    
    # 获取文件名
    filename = os.path.basename(file_path)
    name_without_ext = os.path.splitext(filename)[0]
    ext = os.path.splitext(filename)[1]
    
    # 1. 检查文件名长度
    if len(filename) > 255:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.CRITICAL,
            message=f'文件名过长: {len(filename)} 字符（最大 255）',
            suggestion='建议缩短文件名至 100 字符以内'
        ))
    elif len(filename) > 100:
        issues.append(Issue(
            category='文件名',
            severity=IssueSeverity.WARNING,
            message=f'文件名较长: {len(filename)} 字符',
            suggestion='建议缩短文件名至 100 字符以内'
        ))
    
    # 2. 检查禁止字符
    forbidden_chars = ['<', '>', ':', '"', '/', '\\', '|', '?', '*']
    for char in forbidden_chars:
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
    issues.extend(check_filename_extension(filename, ext))
    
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
    tw_filename_terms = {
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
    
    for mainland, taiwan in tw_filename_terms.items():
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
    date_patterns = [
        (r'\d{4}[-_]\d{2}[-_]\d{2}', 'date_ymd'),
        (r'\d{4}[-_]\d{2}', 'date_ym'),
    ]
    
    for pattern, pattern_name in date_patterns:
        match = re.search(pattern, name)
        if match:
            if '-' in match.group():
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
def check_docx_alignment(doc) -> List[Issue]:
    """检查Word文档中的对齐方式"""
    issues = []
    
    # 检查图片和表格居中
    issues.extend(check_docx_figure_table_centering(doc))
    
    # 检查标题居中
    issues.extend(check_docx_captions_centering(doc))
    
    return issues


def check_docx_figure_table_centering(doc) -> List[Issue]:
    """检查Word文档中的图、表格是否居中"""
    issues = []
    
    # 对齐方式映射
    alignment_types = {
        0: 'LEFT',      # 左对齐
        1: 'CENTER',    # 居中
        2: 'RIGHT',     # 右对齐
        3: 'JUSTIFY',   # 两端对齐
    }
    
    # 图标题模式
    figure_patterns = [
        r'^(?:圖|图|Figure|Fig\.?)\s*\d+',
        r'^(?:圖|图|Figure|Fig\.?)\s*[-—]\s*',
    ]
    
    # 表标题模式
    table_patterns = [
        r'^(?:表|Table|Tab\.?)\s*\d+',
        r'^(?:表|Table|Tab\.?)\s*[-—]\s*',
    ]
    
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
                alignment_name = alignment_types.get(alignment, '未知')
                issues.append(Issue(
                    category='图表居中',
                    severity=IssueSeverity.WARNING,
                    message=f'图片未居中（行{i+1}）',
                    line=i+1,
                    context=f'当前对齐方式: {alignment_name}',
                    suggestion='建议将图片设置为居中对齐'
                ))
        
        # 检查是否是图标题
        for pattern in figure_patterns:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = alignment_types.get(alignment, '未知')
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
        for pattern in table_patterns:
            if re.match(pattern, text):
                alignment = para.alignment
                if alignment is None or alignment != 1:  # 1 = CENTER
                    alignment_name = alignment_types.get(alignment, '未知')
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
                    alignment_name = alignment_types.get(alignment, '未知')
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
                    alignment_name = alignment_types.get(alignment, '未知')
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
            # Markdown 目录格式: - [标题](#link) 或 - 1.1 标题
            match = re.match(r'^\s*[-*]\s+\[([^\]]+)\]\(#[^)]+\)', line)
            if match:
                entries.append({
                    'line': i + 1,
                    'number': None,
                    'title': match.group(1).strip(),
                    'raw': line.strip()
                })
                continue
            
            match = re.match(r'^\s*[-*]\s+(\d+(?:\.\d+)*)\s+(.+)', line)
            if match:
                entries.append({
                    'line': i + 1,
                    'number': match.group(1),
                    'title': match.group(2).strip(),
                    'raw': line.strip()
                })
                continue
            
            match = re.match(r'^\s*[-*]\s+(.+)', line)
            if match:
                entries.append({
                    'line': i + 1,
                    'number': None,
                    'title': match.group(1).strip(),
                    'raw': line.strip()
                })
                continue
    
    return entries


def extract_heading_entries(text: str) -> List[Dict]:
    """提取文档中的章节标题"""
    entries = []
    
    lines = text.split('\n')
    
    for i, line in enumerate(lines):
        # Markdown 标题
        match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if match:
            level = len(match.group(1))
            entries.append({
                'line': i + 1,
                'level': level,
                'number': None,
                'title': match.group(2).strip()
            })
            continue
        
        # 数字序号标题
        match = re.match(r'^(\d+(?:\.\d+)*)\s+(.+)$', line)
        if match:
            entries.append({
                'line': i + 1,
                'level': None,
                'number': match.group(1),
                'title': match.group(2).strip()
            })
            continue
        
        # 中文序号标题
        match = re.match(r'^([一二三四五六七八九十]+)[、.]\s*(.+)$', line)
        if match:
            entries.append({
                'line': i + 1,
                'level': None,
                'number': match.group(1),
                'title': match.group(2).strip()
            })
    
    return entries


def check_toc_index_consistency(toc_entries: List[Dict], heading_entries: List[Dict]) -> List[Issue]:
    """检查目录索引与文档章节的一致性"""
    issues = []
    
    # 1. 检查目录中的章节是否在文档中存在
    for toc_entry in toc_entries:
        found = False
        for heading_entry in heading_entries:
            # 通过标题匹配（支持多种匹配方式）
            toc_title = toc_entry['title']
            heading_title = heading_entry['title']
            
            # 方式1: 完全匹配
            if toc_title == heading_title:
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
            
            # 方式2: 去除序号后匹配（如 "2.1 作業系統" 匹配 "作業系統"）
            heading_title_no_number = re.sub(r'^\d+(?:\.\d+)*\s+', '', heading_title)
            if toc_title == heading_title_no_number:
                found = True
                break
            
            # 方式3: 目录标题包含在文档标题中（但排除短标题如"目录"）
            if len(toc_title) > 3 and toc_title in heading_title:
                found = True
                break
            
            # 方式4: 文档标题包含在目录标题中
            if len(heading_title) > 3 and heading_title in toc_title:
                found = True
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
            toc_title = toc_entry['title']
            heading_title = heading_entry['title']
            
            # 方式1: 完全匹配
            if toc_title == heading_title:
                found = True
                break
            
            # 方式2: 去除序号后匹配
            heading_title_no_number = re.sub(r'^\d+(?:\.\d+)*\s+', '', heading_title)
            if toc_title == heading_title_no_number:
                found = True
                break
            
            # 方式3: 目录标题包含在文档标题中（但排除短标题如"目录"）
            if len(toc_title) > 3 and toc_title in heading_title:
                found = True
                break
            
            # 方式4: 文档标题包含在目录标题中
            if len(heading_title) > 3 and heading_title in toc_title:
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




# ==================== 主检查函数 ====================

def review_document(file_path: str, verbose: bool = False) -> List[Issue]:
    """检查文档"""
    all_issues = []
    
    print(f"正在检查: {file_path}")
    
    # 文件名检查
    print("  检查文件名...")
    all_issues.extend(check_filename(file_path))
    
    # 解析文档
    try:
        if file_path.endswith('.docx'):
            info = parse_docx(file_path)
            # Word文档图表居中检查
            print("  检查图表居中...")
            if HAS_DOCX:
                doc = Document(file_path)
                all_issues.extend(check_docx_alignment(doc))
        elif file_path.endswith('.md'):
            info = parse_markdown(file_path)
        else:
            print(f"不支持的文件格式: {file_path}")
            return []
    except Exception as e:
        print(f"解析文档失败: {e}")
        return []
    
    print(f"  段落数: {len(info.paragraphs)}")
    print(f"  章节数: {len(info.sections)}")
    
    # 语言检查
    print("  检查语言...")
    for para in info.paragraphs:
        text = para['text']
        all_issues.extend(check_simplified_chinese(text, para.get('index')))
        all_issues.extend(check_taiwan_terms(text, para.get('index')))
    
    # 章节序号检查
    print("  检查章节序号...")
    all_issues.extend(check_section_numbering(info.sections))
    
    # 图表序号检查
    print("  检查图表序号...")
    all_issues.extend(check_figure_table_numbering(info))
    
    # 引用一致性检查
    print("  检查引用...")
    all_issues.extend(check_references(info))
    
    # 标点符号检查
    print("  检查标点符号...")
    for para in info.paragraphs:
        all_issues.extend(check_punctuation(para['text'], para.get('index')))
    
    # 日期格式检查
    print("  检查日期格式...")
    for para in info.paragraphs:
        all_issues.extend(check_date_format(para['text'], para.get('index')))
    
    # 代码排版检查
    print("  检查代码排版...")
    # 收集整个文档内容进行代码块检查
    full_text = '\n'.join([p['text'] for p in info.paragraphs])
    all_issues.extend(check_code_block_formatting(full_text))
    
    # 检查每个段落的行内代码和独立代码
    for para in info.paragraphs:
        text = para['text']
        all_issues.extend(check_inline_code_formatting(text, para.get('index')))
        all_issues.extend(check_code_standalone(text, para.get('index')))
    
    # 检查代码块语言标签
    in_code_block = False
    full_lines = full_text.split('\n')
    for i, line in enumerate(full_lines):
        if line.strip().startswith('```'):
            if not in_code_block:
                all_issues.extend(check_code_language_tag(line, i + 1))
            in_code_block = not in_code_block
    
    # 标题格式一致性检查
    print("  检查标题格式...")
    all_issues.extend(check_heading_format_consistency(info))
    
    # 目录索引检查
    print("  检查目录索引...")
    full_text = '\n'.join([p['text'] for p in info.paragraphs])
    toc_entries = extract_toc_entries(full_text)
    heading_entries = extract_heading_entries(full_text)
    if toc_entries:
        all_issues.extend(check_toc_index_consistency(toc_entries, heading_entries))
    
    return all_issues


def review_and_generate_plan(file_path: str, verbose: bool = False) -> Tuple[List[Issue], List[FixPlan], str]:
    """检查文档并生成修改计划"""
    # 执行检查
    issues = review_document(file_path, verbose)
    
    # 生成修改计划
    plans = generate_fix_plan(issues)
    
    # 格式化修改计划
    plan_text = format_fix_plan(file_path, issues, plans)
    
    return issues, plans, plan_text


def generate_report(issues: List[Issue], output_format: str = 'text') -> str:
    """生成报告"""
    if output_format == 'json':
        return json.dumps([asdict(i) for i in issues], ensure_ascii=False, indent=2)
    
    # 文本格式
    lines = []
    lines.append("=" * 60)
    lines.append("台湾交付文档检查报告")
    lines.append("=" * 60)
    lines.append("")
    
    # 统计
    critical = len([i for i in issues if i.severity == IssueSeverity.CRITICAL])
    warning = len([i for i in issues if i.severity == IssueSeverity.WARNING])
    info = len([i for i in issues if i.severity == IssueSeverity.INFO])
    
    lines.append(f"总计: {len(issues)} 个问题")
    lines.append(f"  严重: {critical}")
    lines.append(f"  警告: {warning}")
    lines.append(f"  信息: {info}")
    lines.append("")
    
    # 按类别分组
    categories: Dict[str, List[Issue]] = {}
    for issue in issues:
        if issue.category not in categories:
            categories[issue.category] = []
        categories[issue.category].append(issue)
    
    for category, cat_issues in categories.items():
        lines.append(f"【{category}】 ({len(cat_issues)} 个问题)")
        lines.append("-" * 40)
        for issue in cat_issues[:50]:  # 增加显示数量
            prefix = "  "
            if issue.line is not None:
                prefix = f"  行{issue.line}: "
            lines.append(f"{prefix}{issue.message}")
            if issue.suggestion:
                lines.append(f"    -> {issue.suggestion}")
        if len(cat_issues) > 50:
            lines.append(f"  ... 还有 {len(cat_issues) - 50} 个问题")
        lines.append("")
    
    return "\n".join(lines)


# ==================== 命令行入口 ====================
def main():
    parser = argparse.ArgumentParser(
        description='台湾交付文档质量检查工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  %(prog)s document.docx
  %(prog)s document.md -o report.txt
  %(prog)s *.docx --format json -o results.json
   %(prog)s document.md --plan-only
   %(prog)s document.md --auto-fix
       """
    )
    
    parser.add_argument('files', nargs='+', help='要检查的文件路径')
    parser.add_argument('-o', '--output', help='输出报告文件路径')
    parser.add_argument('-f', '--format', choices=['text', 'json'], default='text',
                       help='输出格式 (默认: text)')
    parser.add_argument('-v', '--verbose', action='store_true', help='显示详细信息')
    parser.add_argument('--plan-only', action='store_true', 
                       help='仅生成修改计划，不执行修改')
    parser.add_argument('--auto-fix', action='store_true',
                       help='自动修复所有问题（无需确认）')
    parser.add_argument('--interactive', action='store_true',
                       help='交互式修复（逐个确认）')
    
    args = parser.parse_args()
    
    # 检查文件
    all_issues = []
    all_plans = []
    
    for file_path in args.files:
        if not os.path.exists(file_path):
            print(f"文件不存在: {file_path}")
            continue
        
        # 根据模式执行检查
        if args.plan_only or args.interactive:
            # 生成修改计划
            issues, plans, plan_text = review_and_generate_plan(file_path, args.verbose)
            all_issues.extend(issues)
            all_plans.extend(plans)
            
            # 输出修改计划
            if args.output:
                with open(args.output, 'w', encoding='utf-8') as f:
                    f.write(plan_text)
                print(f"\n修改计划已保存到: {args.output}")
            else:
                print("\n" + plan_text)
        elif args.auto_fix:
            # 自动修复模式
            print(f"\n⚠️  自动修复模式：将直接修改文件 {file_path}")
            issues = review_document(file_path, args.verbose)
            all_issues.extend(issues)
            
            # TODO: 实现自动修复逻辑
            print("⚠️  自动修复功能尚未实现")
        else:
            # 默认模式：仅检查
            issues = review_document(file_path, args.verbose)
            all_issues.extend(issues)
    
    # 输出检查报告（非plan-only模式）
    if not args.plan_only:
        report = generate_report(all_issues, args.format)
        
        if args.output:
            with open(args.output, 'w', encoding='utf-8') as f:
                f.write(report)
            print(f"\n报告已保存到: {args.output}")
        else:
            print("\n" + report)
    
    # 返回码
    critical = len([i for i in all_issues if i.severity == IssueSeverity.CRITICAL])
    sys.exit(1 if critical > 0 else 0)


if __name__ == '__main__':
    main()
