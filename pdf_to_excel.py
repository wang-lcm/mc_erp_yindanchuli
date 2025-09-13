import pdfplumber
import pandas as pd
import os
import re
from typing import List, Tuple, Dict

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
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                # 提取表格
                page_tables = page.extract_tables() # 提取表格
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
    创建Excel文件，包含表格和文本内容
    """
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 写入原始表格
            for i, table in enumerate(tables):
                sheet_name = f'Table_{i+1}' if i > 0 else 'Sheet1'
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
                full_df.to_excel(writer, sheet_name='Additional_Content', index=False)
            
    except Exception as e:
        print(f"创建Excel文件时出错: {str(e)}")
        raise

def main():
    # 获取当前目录下的所有PDF文件
    pdf_files = [f for f in os.listdir('.') if f.endswith('.pdf')]
    
    for pdf_file in pdf_files:
        try:
            print(f"正在处理: {pdf_file}")
            
          
            # 生成输出文件名
            output_file = pdf_file.rsplit('.', 1)[0] + '.xlsx'
            
            # 处理PDF文件
            tables, texts = process_pdf(pdf_file)
            
            # 创建Excel文件
            create_excel(tables, texts, output_file)
            
            print(f"转换完成: {output_file}")
            
        except Exception as e:
            print(f"处理文件 {pdf_file} 时出错: {str(e)}")
            continue

if __name__ == "__main__":
    main()