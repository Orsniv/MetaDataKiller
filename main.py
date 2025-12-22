from docx import Document
print(1)

def remove_author_info(docx_path, output_path=None):
    """
    删除Word文档中的作者信息
    
    参数:
        docx_path (str): 输入的Word文档路径
        output_path (str, optional): 输出文档路径，如果为None则覆盖原文件
    """
    if output_path is None:
        output_path = docx_path
    
    # 打开文档
    doc = Document(docx_path)
    
    # 获取核心属性
    core_props = doc.core_properties
    
    # 删除作者信息（核心属性）
    core_props.author = ""  # 清空作者字段
    # 其他可能包含作者信息的字段
    core_props.last_modified_by = ""  # 清空最后修改者
    
    # 注意：python-docx对自定义属性的处理能力有限
    # 更复杂的元数据清理可能需要其他库
    
    # 保存文档
    doc.save(output_path)



# 使用示例
remove_author_info(r"D:\Work\25081901_ZH_虚实结合\25082503_目的需求\目的需求.docx", r"D:\Work\25081901_ZH_虚实结合\25082503_目的需求\目的需求1.docx")

