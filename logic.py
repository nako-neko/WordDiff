import docx
from docx.oxml.ns import qn  # 用于定位 Word XML 的命名空间
import difflib
import re
import os

def check_revisions(path):
    """
    检查 Word 文档底层 XML 是否包含未接受的修订痕迹。
    
    Args:
        path (str): Word 文档路径
        
    Returns:
        bool: 如果发现 <w:ins> (插入) 或 <w:del> (删除) 标签，返回 True
    """
    try:
        doc = docx.Document(path)
        # 获取文档主体的 XML 字符串
        body_element = doc._element.body
        xml_str = body_element.xml
        
        # 简单字符串匹配查找标签
        has_ins = "<w:ins " in xml_str
        has_del = "<w:del " in xml_str
        
        return has_ins or has_del
    except Exception:
        return False

def get_para_text_final_view(paragraph):
    """
    [核心函数] 解析段落 XML，模拟“接受所有修订”后的最终文本视图。
    
    原理:
    python-docx 默认的 .text 属性可能无法准确读取未接受的修订。
    我们需要遍历 XML 子节点：
    1. 跳过 <w:del> (删除的内容)。
    2. 提取 <w:ins> (新增的内容) 内部的文本。
    3. 提取 <w:r> (常规内容) 内部的文本。
    
    Args:
        paragraph (docx.text.paragraph.Paragraph): docx 段落对象
        
    Returns:
        str: 处理后的纯文本
    """
    text = ""
    # 遍历段落下的所有子元素 (Child Elements)
    for child in paragraph._element:
        tag = child.tag
        
        # Case 1: 删除修订 (<w:del>)
        # 用户在 Word 中删除了但这部分还没接受。我们应当忽略它。
        if tag == qn('w:del'):
            continue
        
        # Case 2: 插入修订 (<w:ins>) 或 常规文本 (<w:r>)
        # 我们需要深入节点内部寻找 <w:t> (Text) 标签
        # child.iter(qn('w:t')) 会递归查找该节点下所有的文本节点
        for text_node in child.iter(qn('w:t')):
            if text_node.text:
                text += text_node.text
                
    return text

def get_doc_content(path):
    """
    读取整个 Word 文档，返回拼接后的文本字符串。
    
    Returns:
        str: 使用换行符拼接的全文。
        None: 读取失败。
    """
    try:
        doc = docx.Document(path)
        # 列表推导式：只保留非空段落
        paragraphs = [get_para_text_final_view(p) for p in doc.paragraphs]
        # 过滤掉纯空白段落后拼接
        return "\n".join([p for p in paragraphs if p.strip()])
    except Exception as e:
        print(f"Error reading {path}: {e}")
        return None

def get_doc_paragraphs(path):
    """
    读取整个 Word 文档，返回段落列表。
    """
    try:
        doc = docx.Document(path)
        return [get_para_text_final_view(p) for p in doc.paragraphs if get_para_text_final_view(p).strip()]
    except Exception as e:
        print(f"Error reading {path}: {e}")
        return None

def tokenize_words(text):
    """
    分词逻辑。
    将文本切分为单词、标点、空白符、换行符的列表。
    
    正则解释:
    \w+       : 单词
    [^\w\s]   : 标点符号
    \n+       : 换行符 (作为独立 Token，重要！)
    [ \t]+    : 空格或制表符
    """
    return re.findall(r'\w+|[^\w\s]|\n+|[ \t]+', text)

def split_sentences_smart(text):
    """
    智能分句逻辑。
    
    策略:
    1. 先按换行符 (\n+) 强行切分，确保换行符独立。
    2. 再按标点符号 (.!?) 切分句子。
    这样可以防止句子因为粘连换行符而被判定为不同。
    """
    # 第一步：分离换行符
    primary_chunks = re.split(r'(\n+)', text)
    final_sentences = []
    
    for chunk in primary_chunks:
        # 如果是纯换行符，直接加入
        if re.match(r'^\n+$', chunk):
            final_sentences.append(chunk)
            continue
        
        # 过滤空块
        if not chunk: continue
        
        # 第二步：按标点分句
        # 正则: 匹配标点+空白 (不含换行)
        pattern = r'([.!?]+[ \t]*)'
        parts = re.split(pattern, chunk)
        
        current_sent = ""
        for part in parts:
            current_sent += part
            # 如果当前部分以 "标点+空白" 结尾，或者已经是该块的最后一部分
            if re.search(r'[.!?]+[ \t]*$', part) or part == parts[-1]:
                if current_sent: final_sentences.append(current_sent)
                current_sent = ""
                
        # 收尾检查
        if current_sent: final_sentences.append(current_sent)
            
    return final_sentences
