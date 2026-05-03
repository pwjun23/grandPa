import openpyxl
import re
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from copy import copy
from datetime import datetime
import threading

class ExcelSplitterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("출입국접수대장 통합 분류기 (v3.1 - 크기조절 가능)")
        self.root.geometry("600x600")
        self.root.minsize(500, 500) # 최소 크기 제한

        # 상단 고정 영역
        top_frame = tk.Frame(root)
        top_frame.pack(pady=10, fill="x")

        tk.Label(top_frame, text="아버님, 파일을 선택하고 시작을 눌러주세요.", font=("맑은 고딕", 11, "bold")).pack()
        
        self.btn_select = tk.Button(top_frame, text="1. 원본 파일 선택하기", command=self.select_file, width=30, height=2)
        self.btn_select.pack(pady=10)
        
        self.lbl_filename = tk.Label(top_frame, text="선택된 파일 없음", fg="blue", wraplength=500)
        self.lbl_filename.pack()

        self.mode = tk.StringVar(value="year")
        frame_option = tk.LabelFrame(top_frame, text="분류 기준")
        frame_option.pack(pady=10, padx=20, fill="x")
        tk.Radiobutton(frame_option, text="연도별 통합", variable=self.mode, value="year").pack(side="left", padx=40)
        tk.Radiobutton(frame_option, text="상/하반기별 통합", variable=self.mode, value="half").pack(side="left", padx=40)

        self.btn_run = tk.Button(top_frame, text="2. 작업 시작 (누락 방지 모드)", command=self.start_process_thread, width=30, height=2, bg="#2E7D32", fg="white")
        self.btn_run.pack(pady=10)

        self.progress = ttk.Progressbar(top_frame, orient="horizontal", length=500, mode="determinate")
        self.progress.pack(pady=10, padx=20)

        self.lbl_status = tk.Label(top_frame, text="대기 중...", font=("맑은 고딕", 9))
        self.lbl_status.pack()

        # 하단 가변 영역 (로그 창 - 창 크기에 따라 늘어남)
        log_frame = tk.LabelFrame(root, text="작업 기록 (실시간 로그)")
        log_frame.pack(pady=10, padx=10, fill="both", expand=True)

        self.log_text = tk.Text(log_frame, font=("돋움", 9))
        self.log_text.pack(side="left", fill="both", expand=True)

        scrollbar = tk.Scrollbar(log_frame, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        self.file_path = ""

    def log(self, message):
        self.log_text.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {message}\n")
        self.log_text.see(tk.END)

    def select_file(self):
        self.file_path = filedialog.askopenfilename(title="엑셀 파일 선택", filetypes=[("Excel files", "*.xlsx")])
        if self.file_path:
            self.lbl_filename.config(text=f"선택됨: {os.path.basename(self.file_path)}")
            self.log(f"파일 선택 완료: {os.path.basename(self.file_path)}")

    def start_process_thread(self):
        if not self.file_path:
            messagebox.showwarning("경고", "먼저 파일을 선택해 주세요.")
            return
        self.btn_run.config(state="disabled")
        self.btn_select.config(state="disabled")
        thread = threading.Thread(target=self.process_excel)
        thread.daemon = True
        thread.start()

    def analyze_sheet_name(self, name):
        clean_name = name.replace("Copy of ", "").strip()
        regex1 = re.search(r'(.+?)(\d+건)(\d{5,8})', clean_name)
        regex2 = re.search(r'(.+?)(\d{6})', clean_name)

        if regex1:
            content, count, date_part = regex1.group(1).strip(), regex1.group(2), regex1.group(3)
            if len(date_part) == 5: fixed_date = date_part[:2] + "0" + date_part[2:]
            elif len(date_part) > 6: fixed_date = date_part[:2] + date_part[-4:]
            else: fixed_date = date_part
            year = "20" + fixed_date[:2]
            month = int(fixed_date[2:4])
            half = "상반기" if 1 <= month <= 6 else "하반기"
            return f"{fixed_date}_{content}_{count}", year, half
        elif regex2:
            content, date_part = regex2.group(1).strip(), regex2.group(2)
            year = "20" + date_part[:2]
            month = int(date_part[2:4])
            half = "상반기" if 1 <= month <= 6 else "하반기"
            return f"{date_part}_{content}", year, half
        return clean_name, "기타_연도미상", "기타"

    def copy_sheet(self, source_ws, target_wb, new_name):
        forbidden = [':', '\\', '/', '?', '*', '[', ']']
        for char in forbidden: new_name = new_name.replace(char, "")
        target_ws = target_wb.create_sheet(title=new_name[:31])
        for row in source_ws.iter_rows():
            for cell in row:
                new_cell = target_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                if cell.has_style:
                    new_cell.font, new_cell.border = copy(cell.font), copy(cell.border)
                    new_cell.fill, new_cell.number_format = copy(cell.fill), copy(cell.number_format)
                    new_cell.alignment = copy(cell.alignment)
        for range_ in source_ws.merged_cells.ranges:
            try: target_ws.merge_cells(str(range_))
            except: pass
        for col, dim in source_ws.column_dimensions.items(): target_ws.column_dimensions[col].width = dim.width
        for row, dim in source_ws.row_dimensions.items(): target_ws.row_dimensions[row].height = dim.height

    def process_excel(self):
        try:
            self.log("파일 분석 중...")
            wb_source = openpyxl.load_workbook(self.file_path, data_only=False)
            sheet_names = wb_source.sheetnames
            self.progress["maximum"] = len(sheet_names)
            
            output_workbooks, report_list = {}, []

            for i, name in enumerate(sheet_names):
                new_sheet_name, year, half = self.analyze_sheet_name(name)
                group_key = f"{year}년" if self.mode.get() == "year" else f"{year}_{half}"
                
                if group_key not in output_workbooks:
                    new_wb = Workbook()
                    new_wb.active.title = "TEMP_DEL"
                    output_workbooks[group_key] = new_wb
                
                self.copy_sheet(wb_source[name], output_workbooks[group_key], new_sheet_name)
                report_list.append([name, group_key, new_sheet_name, "포함완료"])
                self.log(f"[{i+1}/{len(sheet_names)}] {name} -> {group_key}")
                self.progress["value"] = i + 1

            save_dir = os.path.dirname(self.file_path)
            for key, wb in output_workbooks.items():
                if "TEMP_DEL" in wb.sheetnames: del wb["TEMP_DEL"]
                wb.save(os.path.join(save_dir, f"{key}출입국접수대장.xlsx"))

            report_wb = Workbook()
            report_wb.active.append(["기존 시트명", "파일명", "변경 시트명", "결과"])
            for r in report_list: report_wb.active.append(r)
            report_wb.save(os.path.join(save_dir, "00_작업결과_보고서.xlsx"))

            self.log("모든 파일 저장 완료!")
            messagebox.showinfo("완료", f"전체 {len(sheet_names)}개 시트 분류 완료.\n\n결과 보고서를 확인하세요.")
        except Exception as e:
            messagebox.showerror("에러", str(e))
        finally:
            self.btn_run.config(state="normal")
            self.btn_select.config(state="normal")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelSplitterApp(root)
    root.mainloop()