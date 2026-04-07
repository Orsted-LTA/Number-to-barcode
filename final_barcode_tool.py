import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import barcode
from barcode.writer import ImageWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os
import glob
import threading
import math
import sys
import xlrd
import openpyxl

class BarcodeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("订单条形码生成器 (日期修正版) / Phần mềm tạo mã vạch (Fix Date)")
        self.root.geometry("700x600")
        
        # 变量
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        
        self.create_widgets()
        
    def create_widgets(self):
        # 1. 输入
        frame_input = tk.LabelFrame(self.root, text="Step 1: 选择数据源 (CSV/Excel) / Chọn file", padx=10, pady=10)
        frame_input.pack(fill="x", padx=10, pady=5)
        tk.Entry(frame_input, textvariable=self.input_path, width=50).pack(side="left", padx=5)
        tk.Button(frame_input, text="浏览 / Duyệt", command=self.select_input).pack(side="left")

        # 2. 输出
        frame_output = tk.LabelFrame(self.root, text="Step 2: 保存 PDF 位置 / Nơi lưu PDF", padx=10, pady=10)
        frame_output.pack(fill="x", padx=10, pady=5)
        tk.Entry(frame_output, textvariable=self.output_path, width=50).pack(side="left", padx=5)
        tk.Button(frame_output, text="另存为 / Lưu", command=self.select_output).pack(side="left")

        # 3. 按钮
        frame_action = tk.Frame(self.root, pady=10)
        frame_action.pack()
        self.btn_run = tk.Button(frame_action, text="🚀 开始生成 (纯日期)\nBắt đầu tạo (Chỉ ngày)", command=self.start_generation, 
                                 bg="#4CAF50", fg="white", font=("Arial", 11, "bold"), height=3, width=35)
        self.btn_run.pack()

        # 4. 日志
        frame_log = tk.LabelFrame(self.root, text="运行日志 / Nhật ký", padx=10, pady=10)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)
        self.log_text = scrolledtext.ScrolledText(frame_log, height=12)
        self.log_text.pack(fill="both", expand=True)

    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)

    def select_input(self):
        filename = filedialog.askopenfilename(filetypes=[("Data Files", "*.csv *.xlsx *.xls")])
        if filename: self.input_path.set(filename)

    def select_output(self):
        filename = filedialog.asksaveasfilename(defaultextension=".pdf", 
                                                filetypes=[("PDF Files", "*.pdf")],
                                                initialfile="Order_Barcodes_DateFixed.pdf")
        if filename: self.output_path.set(filename)

    def start_generation(self):
        if not self.input_path.get() or not self.output_path.get():
            messagebox.showwarning("提示", "请先选择文件！/ Vui lòng chọn file!")
            return
        self.btn_run.config(state="disabled", text="处理中... / Đang xử lý...")
        threading.Thread(target=self.run_process).start()

    def run_process(self):
        input_file = self.input_path.get()
        output_file = self.output_path.get()
        temp_dir = "temp_barcodes_v5"
        
        try:
            if not os.path.exists(temp_dir): os.makedirs(temp_dir)

            # 1. 字体配置
            font_path = r"C:\Windows\Fonts\simhei.ttf"
            chinese_font_name = "SimHei"
            try:
                pdfmetrics.registerFont(TTFont(chinese_font_name, font_path))
            except:
                self.log("⚠️ Warn: SimHei not found, using default font.")
                chinese_font_name = "Helvetica-Bold"

            # 2. 读取文件
            self.log(f"读取文件 / Đọc file: {os.path.basename(input_file)}")
            if input_file.lower().endswith(('.xlsx', '.xls')):
                df = pd.read_excel(input_file)
            else:
                try:
                    df = pd.read_csv(input_file, encoding='utf-8-sig')
                except:
                    df = pd.read_csv(input_file, encoding='gbk')
            
            # --- 核心修改：日期格式化 (去掉时间) ---
            if '基本完成日期' in df.columns:
                self.log("正在格式化日期 / Đang định dạng ngày...")
                try:
                    # 强制转为 datetime 对象，处理错误
                    df['基本完成日期'] = pd.to_datetime(df['基本完成日期'], errors='coerce')
                    # 格式化为 YYYY-MM-DD 字符串 (去掉时间)
                    df['基本完成日期'] = df['基本完成日期'].dt.strftime('%Y-%m-%d')
                    # 将空值填充为空字符串
                    df['基本完成日期'] = df['基本完成日期'].fillna('')
                except Exception as e:
                    self.log(f"⚠️ 日期转换警告: {e}")
            # -----------------------------------

            if '产线' not in df.columns:
                raise Exception("找不到'产线'列 / Không tìm thấy cột '产线'")
            df['产线'] = df['产线'].astype(str).str.strip()

            # 3. 分组配置
            groups = [
                {"name": "Group 1: 501 & 504", "type": "split", "left_lines": ["501"], "right_lines": ["504"]},
                {"name": "Group 2: 701 & 401", "type": "split", "left_lines": ["701"], "right_lines": ["401"]},
                {"name": "Group 3: 702 & 502", "type": "split", "left_lines": ["702"], "right_lines": ["502"]},
                {"name": "Group 4: 503",       "type": "mixed", "target_lines": ["503"]}
            ]

            # 4. PDF 设置
            c = canvas.Canvas(output_file, pagesize=A4)
            width, height = A4
            ROWS_PER_PAGE = 6
            margin_y = 10 * mm
            row_height = (height - 2 * margin_y) / ROWS_PER_PAGE
            col_1_center = width * 0.25
            col_2_center = width * 0.75
            
            FONT_HEADER = 14
            FONT_DESC = 12
            FONT_NUMBER = 24
            BARCODE_W = 85 * mm
            BARCODE_H = 20 * mm
            
            code128 = barcode.get_barcode_class('code128')
            writer = ImageWriter()
            
            # 5. 循环处理
            for grp_idx, grp in enumerate(groups):
                grp_name = grp["name"]
                self.log(f"\n>>> 处理 / Xử lý: {grp_name}")
                
                list_left = []
                list_right = []
                
                if grp["type"] == "split":
                    df_left = df[df['产线'].isin(grp["left_lines"])]
                    list_left = df_left.to_dict('records')
                    df_right = df[df['产线'].isin(grp["right_lines"])]
                    list_right = df_right.to_dict('records')
                    self.log(f"   L: {len(list_left)} | R: {len(list_right)}")
                    
                elif grp["type"] == "mixed":
                    df_target = df[df['产线'].isin(grp["target_lines"])]
                    all_records = df_target.to_dict('records')
                    list_left = all_records[0::2]
                    list_right = all_records[1::2]
                    self.log(f"   Total: {len(all_records)}")

                if not list_left and not list_right:
                    continue

                max_len = max(len(list_left), len(list_right))
                
                for i in range(max_len):
                    row_idx = i % ROWS_PER_PAGE
                    if row_idx == 0 and i > 0:
                        c.showPage()
                    
                    y_top = height - margin_y - (row_idx * row_height)
                    
                    def draw_item(item, center_x, base_y):
                        if not item: return
                        order = str(item.get('订单', ''))
                        # 这里取到的 date 已经是处理过的纯日期字符串
                        date = str(item.get('基本完成日期', ''))
                        line = str(item.get('产线', ''))
                        desc = str(item.get('物料描述', ''))
                        if pd.isna(item.get('物料描述')): desc = ""

                        c.setFont("Helvetica-Bold", FONT_HEADER)
                        c.drawCentredString(center_x, base_y - 8*mm, f"{date}   {line}")
                        
                        c.setFont(chinese_font_name, FONT_DESC)
                        c.drawCentredString(center_x, base_y - 14*mm, desc)
                        
                        y_b = base_y - 14*mm - BARCODE_H - 2*mm
                        temp_name = os.path.join(temp_dir, f"{grp_idx}_{i}_{order}")
                        try:
                            my_code = code128(order, writer=writer)
                            saved = my_code.save(temp_name, options={"write_text": False, "module_height": 10.0, "quiet_zone": 1.0})
                            c.drawImage(saved, center_x - BARCODE_W/2, y_b, width=BARCODE_W, height=BARCODE_H)
                        except: pass

                        c.setFont("Helvetica-Bold", FONT_NUMBER)
                        c.drawCentredString(center_x, y_b - 8*mm, order)

                    item_l = list_left[i] if i < len(list_left) else None
                    draw_item(item_l, col_1_center, y_top)
                    item_r = list_right[i] if i < len(list_right) else None
                    draw_item(item_r, col_2_center, y_top)
                    
                    c.setDash(3, 3)
                    c.setLineWidth(0.5)
                    c.line(width/2, y_top, width/2, y_top - row_height)
                    c.line(10*mm, y_top - row_height, width-10*mm, y_top - row_height)
                    c.setDash(1, 0)

                c.showPage() 

            c.save()
            self.log(f"\n✅ 完成！/ Hoàn tất!")
            messagebox.showinfo("成功", f"PDF Done:\n{output_file}")
            
        except Exception as e:
            self.log(f"❌ Error: {str(e)}")
            messagebox.showerror("Error", str(e))
        finally:
            for f in glob.glob(os.path.join(temp_dir, "*.png")):
                try: os.remove(f)
                except: pass
            try: os.rmdir(temp_dir)
            except: pass
            self.btn_run.config(state="normal", text="🚀 开始生成 (纯日期)")

if __name__ == "__main__":
    root = tk.Tk()
    app = BarcodeApp(root)
    root.mainloop()