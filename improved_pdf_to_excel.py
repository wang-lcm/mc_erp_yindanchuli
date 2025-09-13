import pdfplumber
import pandas as pd
import os
import re
import sys
from io import StringIO
from contextlib import contextmanager
from typing import List, Tuple, Dict

@contextmanager
def suppress_stdout_stderr(suppress_stdout=True, suppress_stderr=True):
    """\临时重定向 stdout 和 stderr 到 StringIO，用于抑制不需要的输出"""
    # 保存原始的文件描述符
    original_stdout = sys.stdout
    original_stderr = sys.stderr
    
    # 创建 StringIO 对象来捕获输出
    devnull_stdout = StringIO() if suppress_stdout else original_stdout
    devnull_stderr = StringIO() if suppress_stderr else original_stderr
    
    try:
        # 重定向输出
        sys.stdout = devnull_stdout
        sys.stderr = devnull_stderr
        yield
    finally:
        # 恢复原始输出
        sys.stdout = original_stdout
        sys.stderr = original_stderr


def extract_text_with_format(text: str) -> Tuple[str, str, str]:
    """
    处理文本内容，区分冒号分隔的内容和普通文本
    返回: (类型, 列1内容, 列2内容)
    类型: 'colon' 表示冒号分隔, 'normal' 表示普通文本
    """
    if ':' in text:
        parts = text.split(':', 1)
        return 'colon', parts[0].strip(), parts[1].strip()
    return 'normal', text.strip(), ''


def process_pdf(pdf_path: str) -> Tuple[List[pd.DataFrame], List[Tuple[str, str, str]]]:
    """
    处理PDF文件，提取表格和文本内容
    返回: (表格列表, 文本内容列表)
    """
    tables = []
    texts = []
    
    try:
        # 使用上下文管理器抑制 pdfplumber 产生的 CropBox 警告
        with suppress_stdout_stderr(suppress_stderr=True):
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    # 提取表格
                    page_tables = page.extract_tables()
                    for table in page_tables:
                        if table:  # 确保表格不为空
                            df = pd.DataFrame(table)  # 转换为DataFrame
                            # 如果第一行可能是表头，将其设置为列名
                            if not df.empty:
                                df.columns = df.iloc[0]  # 第一行作为列名
                                df = df.iloc[1:]  # 去掉第一行，保留数据行
                            tables.append(df)   # 添加到表格列表
                    
                    # 提取文本
                    text = page.extract_text()
                    if text:
                        # 按行分割文本
                        lines = text.split('\n')
                        for line in lines:
                            line = line.strip()
                            if line:  # 忽略空行
                                # 检查这行是否已经在表格中
                                is_in_table = any(line in str(table) for table in page_tables)
                                if not is_in_table:
                                    texts.append(extract_text_with_format(line))
    
    except Exception as e:
        print(f"处理PDF文件时出错: {str(e)}")
        raise
    
    return tables, texts


def create_excel(tables: List[pd.DataFrame], texts: List[Tuple[str, str, str]], output_path: str):
    """
    创建Excel文件，包含表格和文本内容，处理文件冲突
    """
    # 处理文件冲突
    base_output_path = output_path
    counter = 1
    while os.path.exists(output_path):
        name, ext = os.path.splitext(base_output_path)
        output_path = f"{name}_{counter}{ext}"
        counter += 1
    
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 写入原始表格
            for i, table in enumerate(tables):
                sheet_name = f'Table_{i+1}' if i > 0 else 'Sheet1'
                # 限制 sheet 名称长度
                if len(sheet_name) > 31:
                    sheet_name = sheet_name[:31]
                table.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # 处理文本内容
            # 分离冒号分隔的文本和普通文本
            colon_texts = [t for t in texts if t[0] == 'colon']
            normal_texts = [t for t in texts if t[0] == 'normal']
            
            # 创建额外内容工作表
            if colon_texts or normal_texts:
                # 创建冒号分隔内容的DataFrame
                colon_data = {
                    'Key': [t[1] for t in colon_texts],
                    'Value': [t[2] for t in colon_texts]
                }
                colon_df = pd.DataFrame(colon_data)
                
                # 创建普通文本的DataFrame
                normal_data = {
                    'Content': [t[1] for t in normal_texts]
                }
                normal_df = pd.DataFrame(normal_data)
                
                # 计算需要的行数
                total_rows = len(colon_df) + (2 if normal_texts else 0) + len(normal_df)
                
                # 创建完整的DataFrame
                full_df = pd.DataFrame(index=range(total_rows))
                
                # 添加冒号分隔内容
                if not colon_df.empty:
                    full_df.loc[0:len(colon_df)-1, 'Key'] = colon_df['Key']
                    full_df.loc[0:len(colon_df)-1, 'Value'] = colon_df['Value']
                
                # 添加普通文本
                if not normal_df.empty:
                    start_row = len(colon_df) + (2 if colon_df.empty else 0)
                    full_df.loc[start_row:start_row+len(normal_df)-1, 'Content'] = normal_df['Content']
                
                # 写入Excel
                sheet_name = 'Additional_Content' if len('Additional_Content') <= 31 else 'Additional_Content'[:31]
                full_df.to_excel(writer, sheet_name=sheet_name, index=False)
        
        print(f"成功创建Excel文件: {output_path}")
        return output_path
    
    except Exception as e:
        print(f"创建Excel文件时出错: {str(e)}")
        raise


def main():
    # 获取当前目录下的所有PDF文件
    pdf_files = [f for f in os.listdir('.') if f.endswith('.pdf')]
    
    if not pdf_files:
        print("当前目录下没有找到PDF文件")
        return
    
    for pdf_file in pdf_files:
        try:
            print(f"正在处理: {pdf_file}")
            
            # 生成输出文件名
            output_file = pdf_file.rsplit('.', 1)[0] + '.xlsx'
            
            # 处理PDF文件
            tables, texts = process_pdf(pdf_file)
            
            if not tables and not texts:
                print(f"警告: 文件 {pdf_file} 中未提取到任何内容")
                continue
            
            # 创建Excel文件
            create_excel(tables, texts, output_file)
            
            print(f"转换完成: {pdf_file}")
            
        except Exception as e:
            print(f"处理文件 {pdf_file} 时出错: {str(e)}")
            continue


if __name__ == "__main__":
    main()