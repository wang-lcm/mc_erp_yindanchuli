import pdfplumber
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


import os

class PDFTableExtractor:
    def __init__(self):
        self.window = tk.Tk()
        self.window.title("PDF表格提取工具")
        self.window.geometry("600x400")
        
        self.setup_ui()
        
    def setup_ui(self):
        # 文件选择区域
        file_frame = ttk.LabelFrame(self.window, text="文件选择", padding=10)
        file_frame.pack(fill="x", padx=10, pady=5)
        
        ttk.Button(file_frame, text="选择PDF文件", command=self.select_pdf).pack(side="left", padx=5)
        self.pdf_path = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.pdf_path, width=50).pack(side="left", padx=5, fill="x", expand=True)
        
        ttk.Button(file_frame, text="选择保存位置", command=self.select_output).pack(side="left", padx=5)
        self.output_path = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.output_path, width=50).pack(side="left", padx=5, fill="x", expand=True)
        
        # 选项区域
        options_frame = ttk.LabelFrame(self.window, text="提取选项", padding=10)
        options_frame.pack(fill="x", padx=10, pady=5)
        
        ttk.Label(options_frame, text="页面范围:").grid(row=0, column=0, sticky="w")
        self.page_range = ttk.Entry(options_frame, width=20)
        self.page_range.grid(row=0, column=1, sticky="w", padx=5)
        self.page_range.insert(0, "全部")
        
        ttk.Label(options_frame, text="表格策略:").grid(row=1, column=0, sticky="w")
        self.strategy = tk.StringVar(value="lines")
        ttk.Combobox(options_frame, textvariable=self.strategy, 
                    values=["lines", "text", "explicit"], width=18).grid(row=1, column=1, sticky="w", padx=5)
        
        ttk.Checkbutton(options_frame, text="高亮空单元格").grid(row=2, column=0, sticky="w", columnspan=2)
        self.highlight_empty = tk.BooleanVar(value=True)
        
        # 进度条
        self.progress = ttk.Progressbar(self.window, mode='indeterminate')
        self.progress.pack(fill="x", padx=10, pady=5)
        
        # 操作按钮
        button_frame = ttk.Frame(self.window)
        button_frame.pack(fill="x", padx=10, pady=10)
        
        ttk.Button(button_frame, text="提取表格", command=self.extract_tables).pack(side="right", padx=5)
        ttk.Button(button_frame, text="退出", command=self.window.quit).pack(side="right", padx=5)
        
        # 日志区域
        log_frame = ttk.LabelFrame(self.window, text="日志", padding=10)
        log_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        self.log = tk.Text(log_frame, height=10)
        self.log.pack(fill="both", expand=True)
        
    def select_pdf(self):
        filepath = filedialog.askopenfilename(filetypes=[("PDF文件", "*.pdf")])
        if filepath:
            self.pdf_path.set(filepath)
            if not self.output_path.get():
                default_output = os.path.splitext(filepath)[0] + ".xlsx"
                self.output_path.set(default_output)
                
    def select_output(self):
        filepath = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                               filetypes=[("Excel文件", "*.xlsx")])
        if filepath:
            self.output_path.set(filepath)
            
    def log_message(self, message):
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.window.update()
        
    def extract_tables(self):
        pdf_path = self.pdf_path.get()
        output_path = self.output_path.get()
        
        if not pdf_path or not output_path:
            messagebox.showerror("错误", "请选择PDF文件和输出位置")
            return
            
        try:
            self.progress.start()
            self.log_message("开始提取表格...")
            
            # 获取页面范围
            page_range = self.parse_page_range()
            
            # 提取表格
            all_tables = []
            with pdfplumber.open(pdf_path) as pdf:
                total_pages = len(pdf.pages)
                pages_to_process = page_range if page_range else range(total_pages)
                
                for i, page_num in enumerate(pages_to_process):
                    self.log_message(f"处理第 {page_num+1} 页...")
                    page = pdf.pages[page_num]
                    
                    # 提取表格
                    tables = page.extract_tables({
                        "vertical_strategy": self.strategy.get(),
                        "horizontal_strategy": self.strategy.get()
                    })
                    
                    for table in tables:
                        # 清理数据
                        cleaned_table = []
                        for row in table:
                            cleaned_row = []
                            for cell in row:
                                if cell is None or cell.strip() == "":
                                    cleaned_row.append("")
                                else:
                                    cleaned_row.append(cell.strip())
                            cleaned_table.append(cleaned_row)
                        all_tables.append(cleaned_table)
            
            # 保存到Excel
            self.save_to_excel(all_tables, output_path)
            
            self.progress.stop()
            self.log_message("提取完成！")
            messagebox.showinfo("成功", f"表格已提取到 {output_path}")
            
        except Exception as e:
            self.progress.stop()
            self.log_message(f"错误: {str(e)}")
            messagebox.showerror("错误", f"提取过程中发生错误: {str(e)}")
            
    def parse_page_range(self):
        range_str = self.page_range.get().strip()
        if not range_str or range_str == "全部":
            return None
            
        try:
            if "-" in range_str:
                start, end = map(int, range_str.split("-"))
                return range(start-1, end)
            else:
                return [int(range_str)-1]
        except:
            messagebox.showerror("错误", "页面范围格式无效，请使用'全部'或'起始页-结束页'格式")
            return None
            
    def save_to_excel(self, tables, output_path):
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for i, table in enumerate(tables):
                df = pd.DataFrame(table)
                df.to_excel(writer, sheet_name=f"Table_{i+1}", index=False, header=False)
                
                # 高亮空单元格
                if self.highlight_empty.get():
                    workbook = writer.book
                    worksheet = workbook[f"Table_{i+1}"]
                    
                    # 黄色填充
                    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                    
                    for row in worksheet.iter_rows():
                        for cell in row:
                            if cell.value is None or str(cell.value).strip() == "":
                                cell.fill = yellow_fill

if __name__ == "__main__":
    app = PDFTableExtractor()
    app.window.mainloop()