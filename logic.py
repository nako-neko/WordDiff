import docx
from docx.oxml.ns import qn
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

def get_para_text_with_mode(paragraph, mode="accept"):
    """
    [核心函数] 解析段落 XML，根据模式提取文本。
    
    原理:
    python-docx 默认的 .text 属性可能无法准确读取未接受的修订。
    我们需要遍历 XML 子节点：
    1. 跳过 <w:del> (删除的内容)。
    2. 提取 <w:ins> (新增的内容) 内部的文本。
    3. 提取 <w:r> (常规内容) 内部的文本。
    
    Args:
        paragraph: docx 段落对象
        mode (str): 
            'accept' - 模拟接受所有修订 (最终版: 读ins, 忽略del)
            'reject' - 模拟拒绝所有修订 (原始版: 忽略ins, 读del)
    """
    text = ""
    for child in paragraph._element:
        tag = child.tag
        
        # === 模式 1: 接受所有修订 (最终版) ===
        if mode == "accept":
            # 忽略删除标记
            if tag == qn('w:del'):
                continue
            # 读取插入标记 和 普通文本
            # 插入内容的文本在 <w:t> 中
            for text_node in child.iter(qn('w:t')):
                if text_node.text: text += text_node.text

        # === 模式 2: 拒绝所有修订 (原始版) ===
        elif mode == "reject":
            # 忽略插入标记 (因为这是后来加的)
            if tag == qn('w:ins'):
                continue
            
            # 读取删除标记 (因为这是原本有的)
            if tag == qn('w:del'):
                # 注意：删除线里的文字通常在 <w:delText> 标签里
                for text_node in child.iter(qn('w:delText')):
                    if text_node.text: text += text_node.text
            else:
                # 普通文本 (没动的)
                for text_node in child.iter(qn('w:t')):
                    if text_node.text: text += text_node.text
                    
    return text

def get_doc_content(path, mode="accept"):
    """
    读取整个 Word 文档，返回拼接后的文本字符串。
    
    Returns:
        str: 使用换行符拼接的全文。
        None: 读取失败。
    """
    try:
        doc = docx.Document(path)
        # 将 mode 传递给解析函数
        paragraphs = [get_para_text_with_mode(p, mode) for p in doc.paragraphs]
        return "\n".join([p for p in paragraphs if p.strip()])
    except Exception as e:
        print(f"Error reading {path}: {e}")
        return None

def get_doc_paragraphs(path, mode="accept"): # 增加 mode 参数
    """
    读取整个 Word 文档，返回段落列表。
    """
    try:
        doc = docx.Document(path)
        return [get_para_text_with_mode(p, mode) for p in doc.paragraphs if get_para_text_with_mode(p, mode).strip()]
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
