"""
Excel to JSON 转换器的GUI界面
提供友好的图形用户界面
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import json
from pathlib import Path
from excel_to_json import ExcelToJsonConverter


class ExcelToJsonGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel to JSON 转换器")
        self.root.geometry("800x600")
        
        # 创建主框架
        self.create_widgets()
        
        # 存储当前任务
        self.current_converter = None
        self.output_data = None
        
    def create_widgets(self):
        """创建GUI组件"""
        # 创建笔记本控件（标签页）
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 转换页面
        self.create_convert_tab(notebook)
        
        # 分析页面
        self.create_analyze_tab(notebook)
        
        # 批量处理页面
        self.create_batch_tab(notebook)
    
    def create_convert_tab(self, notebook):
        """创建转换标签页"""
        convert_frame = ttk.Frame(notebook)
        notebook.add(convert_frame, text="文件转换")
        
        # 文件选择区域
        file_frame = ttk.LabelFrame(convert_frame, text="文件选择", padding=10)
        file_frame.pack(fill='x', padx=10, pady=5)
        
        self.file_path_var = tk.StringVar()
        ttk.Label(file_frame, text="Excel文件:").pack(anchor='w')
        
        file_input_frame = ttk.Frame(file_frame)
        file_input_frame.pack(fill='x', pady=5)
        
        ttk.Entry(file_input_frame, textvariable=self.file_path_var, width=60).pack(side='left', fill='x', expand=True)
        ttk.Button(file_input_frame, text="浏览", command=self.browse_file).pack(side='right', padx=(5, 0))
        
        # 输出设置区域
        output_frame = ttk.LabelFrame(convert_frame, text="输出设置", padding=10)
        output_frame.pack(fill='x', padx=10, pady=5)
        
        # 输出目录
        self.output_dir_var = tk.StringVar(value="output")
        ttk.Label(output_frame, text="输出目录:").pack(anchor='w')
        
        output_input_frame = ttk.Frame(output_frame)
        output_input_frame.pack(fill='x', pady=5)
        
        ttk.Entry(output_input_frame, textvariable=self.output_dir_var, width=60).pack(side='left', fill='x', expand=True)
        ttk.Button(output_input_frame, text="选择", command=self.browse_output_dir).pack(side='right', padx=(5, 0))
        
        # 输出格式
        ttk.Label(output_frame, text="输出格式:").pack(anchor='w', pady=(10, 0))
        
        self.format_var = tk.StringVar(value="detailed")
        format_frame = ttk.Frame(output_frame)
        format_frame.pack(fill='x', pady=5)
        
        ttk.Radiobutton(format_frame, text="详细模式 (包含公式和合并单元格)", 
                       variable=self.format_var, value="detailed").pack(anchor='w')
        ttk.Radiobutton(format_frame, text="简单模式 (仅基本数据)", 
                       variable=self.format_var, value="simple").pack(anchor='w')
        ttk.Radiobutton(format_frame, text="表格模式 (行列格式)", 
                       variable=self.format_var, value="table").pack(anchor='w')
        
        # 表头行设置（仅在表格模式下有效）
        header_frame = ttk.Frame(output_frame)
        header_frame.pack(fill='x', pady=5)
        
        ttk.Label(header_frame, text="表头行号 (表格模式):").pack(side='left')
        self.header_row_var = tk.StringVar(value="1")
        ttk.Entry(header_frame, textvariable=self.header_row_var, width=5).pack(side='left', padx=(5, 0))
        
        # 转换按钮
        button_frame = ttk.Frame(convert_frame)
        button_frame.pack(fill='x', padx=10, pady=10)
        
        ttk.Button(button_frame, text="开始转换", command=self.start_conversion).pack(side='left')
        ttk.Button(button_frame, text="预览结果", command=self.preview_result).pack(side='left', padx=(10, 0))
        
        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(convert_frame, variable=self.progress_var, mode='indeterminate')
        self.progress_bar.pack(fill='x', padx=10, pady=5)
        
        # 日志区域
        log_frame = ttk.LabelFrame(convert_frame, text="转换日志", padding=10)
        log_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, height=10)
        self.log_text.pack(fill='both', expand=True)
    
    def create_analyze_tab(self, notebook):
        """创建分析标签页"""
        analyze_frame = ttk.Frame(notebook)
        notebook.add(analyze_frame, text="文件分析")
        
        # 文件选择
        file_frame = ttk.LabelFrame(analyze_frame, text="文件选择", padding=10)
        file_frame.pack(fill='x', padx=10, pady=5)
        
        self.analyze_file_var = tk.StringVar()
        ttk.Label(file_frame, text="Excel文件:").pack(anchor='w')
        
        analyze_input_frame = ttk.Frame(file_frame)
        analyze_input_frame.pack(fill='x', pady=5)
        
        ttk.Entry(analyze_input_frame, textvariable=self.analyze_file_var, width=60).pack(side='left', fill='x', expand=True)
        ttk.Button(analyze_input_frame, text="浏览", command=self.browse_analyze_file).pack(side='right', padx=(5, 0))
        
        # 分析按钮
        ttk.Button(file_frame, text="开始分析", command=self.start_analysis).pack(pady=10)
        
        # 分析结果
        result_frame = ttk.LabelFrame(analyze_frame, text="分析结果", padding=10)
        result_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        self.analyze_text = scrolledtext.ScrolledText(result_frame)
        self.analyze_text.pack(fill='both', expand=True)
    
    def create_batch_tab(self, notebook):
        """创建批量处理标签页"""
        batch_frame = ttk.Frame(notebook)
        notebook.add(batch_frame, text="批量处理")
        
        # 输入设置
        input_frame = ttk.LabelFrame(batch_frame, text="输入设置", padding=10)
        input_frame.pack(fill='x', padx=10, pady=5)
        
        self.batch_pattern_var = tk.StringVar(value="*.xlsx")
        ttk.Label(input_frame, text="文件模式 (如: *.xlsx, data/*.xls):").pack(anchor='w')
        ttk.Entry(input_frame, textvariable=self.batch_pattern_var, width=60).pack(fill='x', pady=5)
        
        ttk.Button(input_frame, text="选择目录", command=self.browse_batch_dir).pack()
        
        # 输出设置
        batch_output_frame = ttk.LabelFrame(batch_frame, text="输出设置", padding=10)
        batch_output_frame.pack(fill='x', padx=10, pady=5)
        
        self.batch_output_var = tk.StringVar(value="batch_output")
        ttk.Label(batch_output_frame, text="输出目录:").pack(anchor='w')
        
        batch_output_input_frame = ttk.Frame(batch_output_frame)
        batch_output_input_frame.pack(fill='x', pady=5)
        
        ttk.Entry(batch_output_input_frame, textvariable=self.batch_output_var, width=60).pack(side='left', fill='x', expand=True)
        ttk.Button(batch_output_input_frame, text="选择", command=self.browse_batch_output).pack(side='right', padx=(5, 0))
        
        # 格式选择
        self.batch_format_var = tk.StringVar(value="detailed")
        ttk.Label(batch_output_frame, text="输出格式:").pack(anchor='w', pady=(10, 0))
        
        batch_format_frame = ttk.Frame(batch_output_frame)
        batch_format_frame.pack(fill='x', pady=5)
        
        ttk.Radiobutton(batch_format_frame, text="详细模式", variable=self.batch_format_var, value="detailed").pack(side='left')
        ttk.Radiobutton(batch_format_frame, text="简单模式", variable=self.batch_format_var, value="simple").pack(side='left')
        ttk.Radiobutton(batch_format_frame, text="表格模式", variable=self.batch_format_var, value="table").pack(side='left')
        
        # 处理按钮
        ttk.Button(batch_frame, text="开始批量处理", command=self.start_batch_processing).pack(pady=10)
        
        # 批量处理日志
        batch_log_frame = ttk.LabelFrame(batch_frame, text="处理日志", padding=10)
        batch_log_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        self.batch_log_text = scrolledtext.ScrolledText(batch_log_frame)
        self.batch_log_text.pack(fill='both', expand=True)
    
    def browse_file(self):
        """浏览并选择Excel文件"""
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.file_path_var.set(file_path)
    
    def browse_output_dir(self):
        """选择输出目录"""
        dir_path = filedialog.askdirectory(title="选择输出目录")
        if dir_path:
            self.output_dir_var.set(dir_path)
    
    def browse_analyze_file(self):
        """浏览分析文件"""
        file_path = filedialog.askopenfilename(
            title="选择要分析的Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.analyze_file_var.set(file_path)
    
    def browse_batch_dir(self):
        """选择批量处理目录"""
        dir_path = filedialog.askdirectory(title="选择包含Excel文件的目录")
        if dir_path:
            pattern = os.path.join(dir_path, "*.xlsx")
            self.batch_pattern_var.set(pattern)
    
    def browse_batch_output(self):
        """选择批量输出目录"""
        dir_path = filedialog.askdirectory(title="选择批量输出目录")
        if dir_path:
            self.batch_output_var.set(dir_path)
    
    def log_message(self, message, text_widget=None):
        """在日志区域添加消息"""
        if text_widget is None:
            text_widget = self.log_text
        
        text_widget.insert(tk.END, f"{message}\n")
        text_widget.see(tk.END)
        self.root.update()
    
    def start_conversion(self):
        """开始转换"""
        file_path = self.file_path_var.get()
        if not file_path:
            messagebox.showerror("错误", "请选择Excel文件")
            return
        
        if not os.path.exists(file_path):
            messagebox.showerror("错误", "文件不存在")
            return
        
        # 清空日志
        self.log_text.delete(1.0, tk.END)
        
        # 开始进度条
        self.progress_bar.start()
        
        # 在新线程中执行转换
        threading.Thread(target=self._do_conversion, daemon=True).start()
    
    def _do_conversion(self):
        """执行转换（在单独线程中运行）"""
        try:
            file_path = self.file_path_var.get()
            output_dir = self.output_dir_var.get()
            format_type = self.format_var.get()
            header_row = int(self.header_row_var.get())
            
            self.log_message(f"开始转换: {file_path}")
            
            # 创建转换器
            converter = ExcelToJsonConverter(file_path)
            self.current_converter = converter
            
            # 创建输出目录
            os.makedirs(output_dir, exist_ok=True)
            
            # 执行转换
            self.log_message(f"输出格式: {format_type}")
            data = converter.convert_all_sheets(output_format=format_type)
            self.output_data = data
            
            # 保存文件
            base_name = Path(file_path).stem
            output_file = os.path.join(output_dir, f"{base_name}_{format_type}.json")
            converter.save_json(data, output_file)
            
            self.log_message(f"转换完成: {output_file}")
            
            # 停止进度条
            self.progress_bar.stop()
            
            messagebox.showinfo("成功", f"转换完成！\n输出文件: {output_file}")
            
        except Exception as e:
            self.progress_bar.stop()
            error_msg = f"转换失败: {str(e)}"
            self.log_message(error_msg)
            messagebox.showerror("错误", error_msg)
    
    def preview_result(self):
        """预览转换结果"""
        if not self.output_data:
            messagebox.showwarning("警告", "请先执行转换")
            return
        
        # 创建预览窗口
        preview_window = tk.Toplevel(self.root)
        preview_window.title("转换结果预览")
        preview_window.geometry("600x400")
        
        # 创建文本区域
        text_area = scrolledtext.ScrolledText(preview_window)
        text_area.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 显示JSON数据（格式化）
        try:
            json_str = json.dumps(self.output_data, ensure_ascii=False, indent=2, default=str)
            text_area.insert(1.0, json_str)
        except Exception as e:
            text_area.insert(1.0, f"预览失败: {str(e)}")
    
    def start_analysis(self):
        """开始分析"""
        file_path = self.analyze_file_var.get()
        if not file_path:
            messagebox.showerror("错误", "请选择Excel文件")
            return
        
        if not os.path.exists(file_path):
            messagebox.showerror("错误", "文件不存在")
            return
        
        # 清空结果
        self.analyze_text.delete(1.0, tk.END)
        
        # 在新线程中执行分析
        threading.Thread(target=self._do_analysis, args=(file_path,), daemon=True).start()
    
    def _do_analysis(self, file_path):
        """执行分析"""
        try:
            self.log_message("开始分析...", self.analyze_text)
            
            converter = ExcelToJsonConverter(file_path)
            converter.load_excel()
            
            self.log_message(f"文件: {file_path}", self.analyze_text)
            self.log_message(f"工作表数量: {len(converter.workbook.sheetnames)}", self.analyze_text)
            self.log_message("", self.analyze_text)
            
            for sheet_name in converter.workbook.sheetnames:
                worksheet = converter.workbook[sheet_name]
                merged_cells = converter.analyze_merged_cells(worksheet)
                
                self.log_message(f"=== 工作表: {sheet_name} ===", self.analyze_text)
                self.log_message(f"尺寸: {worksheet.max_row} 行 x {worksheet.max_column} 列", self.analyze_text)
                self.log_message(f"合并单元格数量: {len(merged_cells)}", self.analyze_text)
                
                # 统计公式
                formula_count = 0
                for row in worksheet.iter_rows():
                    for cell in row:
                        if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                            formula_count += 1
                
                self.log_message(f"公式数量: {formula_count}", self.analyze_text)
                self.log_message("", self.analyze_text)
            
            self.log_message("分析完成！", self.analyze_text)
            
        except Exception as e:
            self.log_message(f"分析失败: {str(e)}", self.analyze_text)
    
    def start_batch_processing(self):
        """开始批量处理"""
        pattern = self.batch_pattern_var.get()
        if not pattern:
            messagebox.showerror("错误", "请设置文件模式")
            return
        
        # 清空日志
        self.batch_log_text.delete(1.0, tk.END)
        
        # 在新线程中执行批量处理
        threading.Thread(target=self._do_batch_processing, daemon=True).start()
    
    def _do_batch_processing(self):
        """执行批量处理"""
        try:
            import glob
            
            pattern = self.batch_pattern_var.get()
            output_dir = self.batch_output_var.get()
            format_type = self.batch_format_var.get()
            
            # 查找文件
            files = glob.glob(pattern)
            
            if not files:
                self.log_message(f"未找到匹配的文件: {pattern}", self.batch_log_text)
                return
            
            self.log_message(f"找到 {len(files)} 个文件", self.batch_log_text)
            
            # 创建输出目录
            os.makedirs(output_dir, exist_ok=True)
            
            success_count = 0
            fail_count = 0
            
            for file_path in files:
                try:
                    self.log_message(f"处理: {file_path}", self.batch_log_text)
                    
                    converter = ExcelToJsonConverter(file_path)
                    data = converter.convert_all_sheets(output_format=format_type)
                    
                    base_name = Path(file_path).stem
                    output_file = os.path.join(output_dir, f"{base_name}_{format_type}.json")
                    converter.save_json(data, output_file)
                    
                    self.log_message(f"✓ 成功: {output_file}", self.batch_log_text)
                    success_count += 1
                    
                except Exception as e:
                    self.log_message(f"✗ 失败: {file_path} - {str(e)}", self.batch_log_text)
                    fail_count += 1
            
            self.log_message("", self.batch_log_text)
            self.log_message(f"批量处理完成:", self.batch_log_text)
            self.log_message(f"  成功: {success_count} 个文件", self.batch_log_text)
            self.log_message(f"  失败: {fail_count} 个文件", self.batch_log_text)
            
            messagebox.showinfo("完成", f"批量处理完成！\n成功: {success_count}\n失败: {fail_count}")
            
        except Exception as e:
            error_msg = f"批量处理失败: {str(e)}"
            self.log_message(error_msg, self.batch_log_text)
            messagebox.showerror("错误", error_msg)


def main():
    root = tk.Tk()
    app = ExcelToJsonGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()