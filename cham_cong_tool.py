import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from datetime import datetime, timedelta
import calendar
import re
import os
import shutil
import threading


class ChamCongTool:
    def __init__(self, root):
        self.root = root
        self.root.title("Tool Chấm Công - Công Nhân và Tài Xế")
        self.root.geometry("600x400")
        
        self.file_dieu_dong = None
        self.file_hcns = None
        self.selected_month = None
        self.selected_year = None
        
        self.create_widgets()
    
    def create_widgets(self):
        frame = tk.Frame(self.root, padx=20, pady=20)
        frame.pack(expand=True, fill='both')
        
        tk.Label(frame, text="TOOL CHẤM CÔNG, CN & TÀI XẾ", 
                font=('Arial', 14, 'bold')).grid(row=0, column=0, columnspan=3, pady=10)
        
        tk.Button(frame, text="Chọn File Lệnh Điều Động", 
                 command=self.select_dieu_dong, width=25, height=2).grid(row=1, column=0, padx=5, pady=10)
        self.label_dieu_dong = tk.Label(frame, text="Chưa chọn file", fg="red")
        self.label_dieu_dong.grid(row=1, column=1, columnspan=2, sticky='w', padx=5)
        
        tk.Button(frame, text="Chọn File Chấm Công", 
                 command=self.select_hcns, width=25, height=2).grid(row=2, column=0, padx=5, pady=10)
        self.label_hcns = tk.Label(frame, text="Chưa chọn file", fg="red")
        self.label_hcns.grid(row=2, column=1, columnspan=2, sticky='w', padx=5)
        
        tk.Label(frame, text="Chọn Tháng:", font=('Arial', 10)).grid(row=3, column=0, sticky='e', padx=5, pady=10)
        self.month_combo = ttk.Combobox(frame, values=list(range(1, 13)), width=10, state='readonly')
        self.month_combo.grid(row=3, column=1, sticky='w', padx=5)
        self.month_combo.current(0)
        
        tk.Label(frame, text="Chọn Năm:", font=('Arial', 10)).grid(row=4, column=0, sticky='e', padx=5, pady=10)
        self.year_combo = ttk.Combobox(frame, values=list(range(2020, 2031)), width=10, state='readonly')
        self.year_combo.grid(row=4, column=1, sticky='w', padx=5)
        current_year_index = 2025 - 2020
        if current_year_index < len(list(range(2020, 2031))):
            self.year_combo.current(current_year_index)
        
        self.btn_process = tk.Button(frame, text="Xuất Excel", command=self.process, 
                 width=30, height=2, bg='#4CAF50', fg='white', 
                 font=('Arial', 12, 'bold'))
        self.btn_process.grid(row=5, column=0, columnspan=3, pady=20)
        
        self.status_label = tk.Label(frame, text="", font=('Arial', 10), fg='blue')
        self.status_label.grid(row=6, column=0, columnspan=3, pady=5)
    
    def select_dieu_dong(self):
        filename = filedialog.askopenfilename(
            title="Chọn file Lệnh Điều Động",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.file_dieu_dong = filename
            self.label_dieu_dong.config(text=os.path.basename(filename), fg="green")
    
    def select_hcns(self):
        filename = filedialog.askopenfilename(
            title="Chọn file HCNS",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.file_hcns = filename
            self.label_hcns.config(text=os.path.basename(filename), fg="green")
    
    def parse_time_cong_tac(self, time_str, year, month):
        if not time_str or str(time_str).strip() == '':
            return []
        
        time_str = str(time_str).strip()
        dates = []
        
        try:
            parts = time_str.split('/')
            if len(parts) >= 2:
                month_str = parts[-2].strip()
                year_str = parts[-1].strip()
                
                try:
                    extracted_month = int(month_str)
                    extracted_year = int(year_str)
                except:
                    extracted_month = month
                    extracted_year = year
                
                day_part = parts[0]
                day_tokens = re.split(r'[,\s]+', day_part)
                
                for token in day_tokens:
                    token = token.strip()
                    if '-' in token:
                        range_parts = token.split('-')
                        if len(range_parts) == 2 and range_parts[0].isdigit() and range_parts[1].isdigit():
                            start_day = int(range_parts[0])
                            end_day = int(range_parts[1])
                            for day in range(start_day, end_day + 1):
                                if 1 <= day <= 31:
                                    try:
                                        date = datetime(extracted_year, extracted_month, day)
                                        dates.append(date)
                                    except:
                                        pass
                    elif token and token.isdigit():
                        day = int(token)
                        if 1 <= day <= 31:
                            try:
                                date = datetime(extracted_year, extracted_month, day)
                                dates.append(date)
                            except:
                                pass
        except Exception as e:
            print(f"Lỗi parse thời gian: {time_str}, Error: {e}")
        
        return dates
    
    def parse_dia_diem(self, dia_diem_str):
        if not dia_diem_str or str(dia_diem_str).strip() == '':
            return ''
        
        dia_diem_str = str(dia_diem_str).strip()
        
        if 'Tây Ninh' in dia_diem_str and 'Long An' in dia_diem_str:
            return 'LA'
        
        if 'Miền Đông' in dia_diem_str and 'Tây Nguyên' in dia_diem_str:
            return 'MĐ'
        
        dia_diem_str = re.sub(r'\([^)]*\)', '', dia_diem_str).strip()
        
        mapping = {
            'Đồng Tháp': 'ĐT',
            'Vĩnh Long': 'VL',
            'Cần Thơ': 'CT',
            'Sóc Trăng': 'ST',
            'Cà Mau': 'CM',
            'Bạc Liêu': 'BL',
            'An Giang': 'AG',
            'Kiên Giang': 'KG',
            'Hậu Giang': 'HG',
            'Trà Vinh': 'TV',
            'Bến Tre': 'BT',
            'Tiền Giang': 'TG',
            'Long An': 'LA',
            'Tây Ninh': 'TN',
            'Miền Đông': 'MĐ',
            'Tây Nguyên': 'TN'
        }
        
        found_codes = []
        for place, code in mapping.items():
            if place in dia_diem_str:
                if code not in found_codes:
                    found_codes.append(code)
        
        if found_codes:
            return '-'.join(found_codes)
        
        return dia_diem_str
    
    def normalize_name(self, name):
        if not name:
            return ''
        name_str = str(name).strip()
        if '(' in name_str:
            name_str = name_str.split('(')[0].strip()
        name_lower = name_str.lower()
        
        if name_lower == 'la':
            return 'tiên la'
        
        return name_lower
    
    def read_hcns(self, month, year):
        try:
            wb = load_workbook(self.file_hcns, data_only=True)
            ws = wb.active
            
            cham_cong_dict = {}
            
            for row in ws.iter_rows(min_row=2, values_only=False):
                time_cell = row[3]
                if time_cell.value:
                    try:
                        if isinstance(time_cell.value, datetime):
                            date = time_cell.value
                        elif isinstance(time_cell.value, str):
                            try:
                                date = datetime.strptime(str(time_cell.value), '%d/%m/%Y')
                            except:
                                date = datetime.strptime(str(time_cell.value), '%Y-%m-%d %H:%M:%S')
                        else:
                            continue
                        
                        if date.month == month and date.year == year:
                            name_cell = row[1] if len(row) > 1 else None
                            if name_cell and name_cell.value:
                                name = str(name_cell.value).strip()
                                name_key = self.normalize_name(name)
                                if name_key not in cham_cong_dict:
                                    cham_cong_dict[name_key] = []
                                cham_cong_dict[name_key].append(date.date())
                    except Exception as e:
                        pass
            
            wb.close()
            return cham_cong_dict
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể đọc file HCNS: {str(e)}")
            return {}
    
    def read_dieu_dong(self, month, year):
        try:
            wb = load_workbook(self.file_dieu_dong, data_only=True)
            ws = wb.active
            
            dieu_dong_data = []
            
            for row in ws.iter_rows(min_row=2, values_only=False):
                tt_cell = row[1] if len(row) > 1 else None
                
                if tt_cell and tt_cell.value:
                    try:
                        tt_value = float(tt_cell.value)
                        if tt_value == 0:
                            continue
                    except:
                        continue
                    
                    tai_xe = row[17].value if len(row) > 17 else None
                    cong_nhan = row[18].value if len(row) > 18 else None
                    dia_diem = row[20].value if len(row) > 20 else None
                    thoi_gian = row[22].value if len(row) > 22 else None
                    
                    if thoi_gian:
                        dates = self.parse_time_cong_tac(thoi_gian, year, month)
                        dia_diem_code = self.parse_dia_diem(dia_diem)
                        
                        for date in dates:
                            if date.month == month and date.year == year:
                                if tai_xe:
                                    dieu_dong_data.append({
                                        'name': self.normalize_name(tai_xe),
                                        'date': date.date(),
                                        'dia_diem': dia_diem_code
                                    })
                                if cong_nhan:
                                    dieu_dong_data.append({
                                        'name': self.normalize_name(cong_nhan),
                                        'date': date.date(),
                                        'dia_diem': dia_diem_code
                                    })
            
            wb.close()
            return dieu_dong_data
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể đọc file Lệnh Điều Động: {str(e)}")
            return []
    
    def convert_xls_to_xlsx(self, xls_path, xlsx_path):
        try:
            import win32com.client
            import pythoncom
            
            xls_path_abs = os.path.abspath(xls_path)
            xlsx_path_abs = os.path.abspath(xlsx_path)
            
            pythoncom.CoInitialize()
            
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            
            wb = excel.Workbooks.Open(xls_path_abs)
            wb.SaveAs(xlsx_path_abs, FileFormat=51)
            wb.Close()
            
            excel.Quit()
            pythoncom.CoUninitialize()
            
            return True
        except Exception as e:
            print(f"Lỗi convert xls sang xlsx: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def create_output_file(self, month, year, cham_cong_dict, dieu_dong_data):
        try:
            base_dir = os.path.dirname(self.file_hcns or self.file_dieu_dong)
            template_xls = os.path.join(base_dir, 'template.xls')
            template_xlsx = os.path.join(base_dir, 'template.xlsx')
            
            if os.path.exists(template_xlsx):
                template_path = template_xlsx
            elif os.path.exists(template_xls):
                if not self.convert_xls_to_xlsx(template_xls, template_xlsx):
                    messagebox.showerror("Lỗi", "Không thể convert file template.xls sang .xlsx")
                    return
                template_path = template_xlsx
            else:
                messagebox.showerror("Lỗi", f"Không tìm thấy file template.xls hoặc template.xlsx tại: {base_dir}")
                return
            
            wb = load_workbook(template_path)
            
            all_names_normalized = set()
            for name in cham_cong_dict.keys():
                all_names_normalized.add(name)
            for item in dieu_dong_data:
                all_names_normalized.add(item['name'])
            
            if not all_names_normalized:
                messagebox.showwarning("Cảnh báo", "Không tìm thấy dữ liệu công nhân/tài xế")
                wb.close()
                return
            
            num_days = calendar.monthrange(year, month)[1]
            day_names_vn = ['Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy', 'Chủ Nhật']
            yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
            
            for sheet in wb.worksheets:
                name_to_col = {}
                col_ngay_chung = 2
                
                for col_idx in range(1, sheet.max_column + 1):
                    cell_value = sheet.cell(row=1, column=col_idx).value
                    if cell_value and str(cell_value).strip() and str(cell_value).strip() != '#VALUE!':
                        name = str(cell_value).strip()
                        name_normalized = self.normalize_name(name)
                        if name_normalized in all_names_normalized:
                            name_to_col[name_normalized] = col_idx
                
                if not name_to_col:
                    continue
                
                start_row = 4
                for day in range(1, num_days + 1):
                    date = datetime(year, month, day).date()
                    weekday = date.weekday()
                    day_name = day_names_vn[weekday]
                    is_sunday = (weekday == 6)
                    
                    row = start_row + day - 1
                    
                    cell_thu = sheet.cell(row=row, column=1, value=day_name)
                    cell_ngay = sheet.cell(row=row, column=col_ngay_chung, value=date.strftime('%d/%m/%Y'))
                    
                    if is_sunday:
                        cell_thu.fill = yellow_fill
                        cell_ngay.fill = yellow_fill
                    
                    for name, name_col in name_to_col.items():
                        col_quet = name_col
                        col_lydo = name_col + 1
                        
                        if name in cham_cong_dict and date in cham_cong_dict[name]:
                            sheet.cell(row=row, column=col_quet, value=date.strftime('%d/%m/%Y'))
                        else:
                            sheet.cell(row=row, column=col_quet, value='#N/A')
                        
                        ly_do_list = []
                        for item in dieu_dong_data:
                            if item['name'] == name and item['date'] == date:
                                ly_do_list.append(item['dia_diem'])
                        
                        cell_lydo = sheet.cell(row=row, column=col_lydo)
                        if ly_do_list:
                            cell_lydo.value = ', '.join(ly_do_list)
                        else:
                            cell_lydo.value = ''
                        
                        cell_lydo.font = Font(color='000000')
                        
                        if is_sunday:
                            cell_lydo.fill = yellow_fill
            
            output_filename = f"Cham cong tong tinh luong T{month:02d} {year}_ketQua.xlsx"
            output_path = os.path.join(base_dir, output_filename)
            
            wb.save(output_path)
            wb.close()
            
            return output_filename
        
        except Exception as e:
            raise Exception(f"Không thể tạo file kết quả: {str(e)}")
    
    def process_worker(self, month, year):
        try:
            self.status_label.config(text="Đang đọc file HCNS...", fg='blue')
            self.root.update_idletasks()
            cham_cong_dict = self.read_hcns(month, year)
            
            self.status_label.config(text="Đang đọc file Lệnh Điều Động...", fg='blue')
            self.root.update_idletasks()
            dieu_dong_data = self.read_dieu_dong(month, year)
            
            self.status_label.config(text="Đang tạo file kết quả...", fg='blue')
            self.root.update_idletasks()
            output_filename = self.create_output_file(month, year, cham_cong_dict, dieu_dong_data)
            
            self.status_label.config(text=f"Hoàn thành! File: {output_filename}", fg='green')
            self.root.after(0, lambda: messagebox.showinfo("Thành công", f"Đã tạo file kết quả:\n{output_filename}"))
        except Exception as e:
            self.status_label.config(text=f"Lỗi: {str(e)[:50]}...", fg='red')
            self.root.after(0, lambda: messagebox.showerror("Lỗi", f"Lỗi xử lý: {str(e)}"))
        finally:
            self.btn_process.config(state='normal')
    
    def process(self):
        if not self.file_dieu_dong:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Lệnh Điều Động")
            return
        
        if not self.file_hcns:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file HCNS")
            return
        
        try:
            month = int(self.month_combo.get())
            year = int(self.year_combo.get())
        except:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn tháng và năm")
            return
        
        self.btn_process.config(state='disabled')
        self.status_label.config(text="Đang bắt đầu xử lý...", fg='blue')
        
        thread = threading.Thread(target=self.process_worker, args=(month, year))
        thread.daemon = True
        thread.start()


if __name__ == "__main__":
    root = tk.Tk()
    app = ChamCongTool(root)
    root.mainloop()
