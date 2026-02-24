#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime, time

# 課程資料
courses = [
    {"name": "電子實習", "teacher": "邱聰輝", "day": "週一", "start": "08:00", "end": "11:00"},
    {"name": "嵌入式系統實務", "teacher": "王得貴", "day": "週一", "start": "11:00", "end": "12:00"},
    {"name": "嵌入式系統實務", "teacher": "王得貴", "day": "週一", "start": "13:00", "end": "15:00"},
    {"name": "體育(四)桌球", "teacher": "陳建彰", "day": "週一", "start": "15:00", "end": "17:00"},
    {"name": "微處理機應用實務", "teacher": "羅慶權", "day": "週二", "start": "11:00", "end": "12:00"},
    {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "start": "13:00", "end": "16:00"},
    {"name": "人工智慧概論", "teacher": "賴文政", "day": "週三", "start": "08:00", "end": "09:00"},
    {"name": "工程數學(二)", "teacher": "郭慶祥", "day": "週三", "start": "09:00", "end": "11:00"},
    {"name": "專題製作(一)", "teacher": "邱機平", "day": "週三", "start": "15:00", "end": "16:00"},
    {"name": "英語聽講(中級)(二)", "teacher": "劉學真", "day": "週四", "start": "08:00", "end": "09:00"},
    {"name": "微處理機應用實務", "teacher": "羅慶權", "day": "週四", "start": "10:00", "end": "12:00"},
    {"name": "自動控制與實習", "teacher": "謝飛虎", "day": "週四", "start": "13:00", "end": "17:00"},
    {"name": "工程數學(二)", "teacher": "郭慶祥", "day": "週五", "start": "08:00", "end": "09:00"},
    {"name": "人工智慧概論", "teacher": "賴文政", "day": "週五", "start": "09:00", "end": "11:00"},
]

# 時間字符轉換為分鐘（用於比較）
def time_to_minutes(time_str):
    h, m = map(int, time_str.split(':'))
    return h * 60 + m

# 檢測衝突
def detect_conflicts():
    conflicts = {}
    for i, course1 in enumerate(courses):
        for j, course2 in enumerate(courses):
            if i >= j or course1["day"] != course2["day"]:
                continue
            
            start1 = time_to_minutes(course1["start"])
            end1 = time_to_minutes(course1["end"])
            start2 = time_to_minutes(course2["start"])
            end2 = time_to_minutes(course2["end"])
            
            # 檢查是否重疊
            if not (end1 <= start2 or end2 <= start1):
                key = (course1["day"], i, j)
                conflicts[key] = (course1, course2)
                print(f"⚠️  衝突警告: {course1['day']}")
                print(f"   {course1['name']} (老師: {course1['teacher']}) {course1['start']}~{course1['end']}")
                print(f"   {course2['name']} (老師: {course2['teacher']}) {course2['start']}~{course2['end']}")
                print()
    
    return conflicts

# 生成課表
def generate_timetable():
    # 檢測衝突
    conflicts = detect_conflicts()
    
    # 創建工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "課表"
    
    # 天數和時間槽
    days = ["週一", "週二", "週三", "週四", "週五"]
    hours = list(range(8, 17))  # 08:00 到 17:00
    
    # 設置列寬
    ws.column_dimensions['A'].width = 12
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 18
    
    # 設置邊框和填充樣式
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    center_alignment = Alignment(
        horizontal='center',
        vertical='center',
        wrap_text=True
    )
    
    # 寫入表頭
    ws['A1'] = "時間"
    ws['A1'].alignment = center_alignment
    ws['A1'].border = thin_border
    
    for col_idx, day in enumerate(days, start=2):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = day
        cell.alignment = center_alignment
        cell.border = thin_border
    
    # 寫入時間槽和初始化課程表
    timetable = {}  # {day: {hour: course_info}}
    
    row_idx = 2
    for hour in hours:
        start_time = f"{hour:02d}:00"
        end_time = f"{hour+1:02d}:00"
        time_slot = f"{start_time}~{end_time}"
        
        ws.cell(row=row_idx, column=1).value = time_slot
        ws.cell(row=row_idx, column=1).alignment = center_alignment
        ws.cell(row=row_idx, column=1).border = thin_border
        
        for col_idx, day in enumerate(days, start=2):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            cell.alignment = center_alignment
            if day not in timetable:
                timetable[day] = {}
            timetable[day][hour] = None
        
        row_idx += 1
    
    # 將課程放入課表
    course_positions = {}  # 追蹤課程的位置以便合併
    
    for course_idx, course in enumerate(courses):
        day = course["day"]
        start_hour = int(course["start"].split(':')[0])
        end_hour = int(course["end"].split(':')[0])
        
        # 課程跨越的所有小時
        for hour in range(start_hour, end_hour):
            timetable[day][hour] = {
                "name": course["name"],
                "teacher": course["teacher"],
                "course_idx": course_idx
            }
        
        # 記錄課程位置（用於檢查衝突並填充顏色）
        course_positions[course_idx] = {
            "day": day,
            "start_hour": start_hour,
            "end_hour": end_hour
        }
    
    # 紫寫課程到工作表
    day_col_map = {day: col_idx for col_idx, day in enumerate(days, start=2)}
    
    for day in days:
        day_col = day_col_map[day]
        hour = 8
        row = 2
        
        while hour < 17:
            cell_info = timetable[day].get(hour)
            
            if cell_info is not None:
                course = courses[cell_info["course_idx"]]
                start_hour = int(course["start"].split(':')[0])
                end_hour = int(course["end"].split(':')[0])
                span = end_hour - start_hour
                
                # 只在課程開始時寫入
                if hour == start_hour:
                    cell_value = f"{course['name']}\n{course['teacher']}教授"
                    
                    # 檢查是否有衝突
                    is_conflict = False
                    for conflict_key in conflicts:
                        if day in conflict_key[0]:
                            c1_idx = conflict_key[1]
                            c2_idx = conflict_key[2]
                            if cell_info["course_idx"] in [c1_idx, c2_idx]:
                                is_conflict = True
                                break
                    
                    # 寫入單元格
                    cell = ws.cell(row=row, column=day_col)
                    cell.value = cell_value
                    cell.alignment = center_alignment
                    cell.border = thin_border
                    
                    # 若有衝突，填充紅色
                    if is_conflict:
                        red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                        cell.fill = red_fill
                    
                    # 合併單元格
                    if span > 1:
                        ws.merge_cells(
                            start_row=row,
                            start_column=day_col,
                            end_row=row + span - 1,
                            end_column=day_col
                        )
                        # 對合併的所有單元格應用邊框和填充
                        for merge_row in range(row, row + span):
                            merge_cell = ws.cell(row=merge_row, column=day_col)
                            merge_cell.border = thin_border
                            if is_conflict:
                                merge_cell.fill = red_fill
                    
                    hour = end_hour
                    row += span
                else:
                    hour += 1
                    row += 1
            else:
                hour += 1
                row += 1
    
    # 保存文件
    wb.save("timetable.xlsx")
    print("✓ 課表已成功生成：timetable.xlsx")

if __name__ == "__main__":
    generate_timetable()
