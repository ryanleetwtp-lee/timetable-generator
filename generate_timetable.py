import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta

# 課程資料
courses = [
    {
        "name": "雲端化無線存取網路實務",
        "teacher": "劉恩成",
        "day": "週二",
        "start_time": "13:00",
        "end_time": "16:00"
    },
    {
        "name": "工程數學",
        "teacher": "郭慶祥",
        "day": "週二",
        "start_time": "09:00",
        "end_time": "12:00"
    },
    {
        "name": "電子學",
        "teacher": "吳長洲",
        "day": "週三",
        "start_time": "09:00",
        "end_time": "12:00"
    },
    {
        "name": "資料結構",
        "teacher": "邱機平",
        "day": "週四",
        "start_time": "13:00",
        "end_time": "16:00"
    }
]

# 時間區間設定
time_slots = [
    "09:00~10:00",
    "10:00~11:00",
    "11:00~12:00",
    "12:00~13:00",
    "13:00~14:00",
    "14:00~15:00",
    "15:00~16:00",
    "16:00~17:00"
]

# 週次對應
day_mapping = {
    "週一": 0,
    "週二": 1,
    "週三": 2,
    "週四": 3,
    "週五": 4
}

day_headers = ["週一", "週二", "週三", "週四", "週五"]

def time_to_minutes(time_str):
    """將時間字串轉換為分鐘"""
    h, m = map(int, time_str.split(":"))
    return h * 60 + m

def get_time_slot_index(time_str):
    """取得時間對應的槽位索引"""
    minutes = time_to_minutes(time_str)
    start_minutes = time_to_minutes("09:00")
    slot_index = (minutes - start_minutes) // 60
    return slot_index

def check_conflicts():
    """檢查課程衝突"""
    conflicts = []
    
    for i, course1 in enumerate(courses):
        for j, course2 in enumerate(courses[i+1:], start=i+1):
            # 檢查是否在同一天
            if course1["day"] == course2["day"]:
                start1 = time_to_minutes(course1["start_time"])
                end1 = time_to_minutes(course1["end_time"])
                start2 = time_to_minutes(course2["start_time"])
                end2 = time_to_minutes(course2["end_time"])
                
                # 檢查時間是否重疊
                if start1 < end2 and start2 < end1:
                    conflicts.append({
                        "course1": course1["name"],
                        "course2": course2["name"],
                        "day": course1["day"]
                    })
    
    return conflicts

def build_timetable():
    """建立課表資料結構"""
    # 初始化課表：5 天 × 8 時間槽
    timetable = [[None for _ in range(5)] for _ in range(8)]
    conflict_cells = set()  # 記錄衝突的儲存格位置
    
    for course in courses:
        day_index = day_mapping[course["day"]]
        start_slot = get_time_slot_index(course["start_time"])
        end_slot = get_time_slot_index(course["end_time"])
        
        # 填入課程資料
        for slot in range(start_slot, end_slot):
            if timetable[slot][day_index] is not None:
                # 有衝突
                conflict_cells.add((slot, day_index))
                conflict_cells.add((timetable[slot][day_index]["row"], day_index))
            
            timetable[slot][day_index] = {
                "name": course["name"],
                "teacher": course["teacher"],
                "row": slot,
                "start_slot": start_slot,
                "end_slot": end_slot
            }
    
    return timetable, conflict_cells

def create_excel():
    """建立 Excel 檔案"""
    # 檢查衝突
    conflicts = check_conflicts()
    if conflicts:
        print("⚠️  發現課程衝突：")
        for conflict in conflicts:
            print(f"  - {conflict['course1']} vs {conflict['course2']} ({conflict['day']})")
    else:
        print("✓ 沒有發現課程衝突。")
    
    # 建立課表
    timetable, conflict_cells = build_timetable()
    
    # 建立 Excel 工作簿
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "課表"
    
    # 設定欄寬
    ws.column_dimensions["A"].width = 16
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 20
    
    # 設定標題行
    ws["A1"] = "時間"
    for col_idx, day in enumerate(day_headers, start=2):
        ws[get_column_letter(col_idx) + "1"] = day
    
    # 定義邊框和格式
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
    
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    
    # 標題行格式
    for col in range(1, 7):
        cell = ws.cell(row=1, column=col)
        cell.alignment = center_alignment
        cell.border = thin_border
        cell.font = openpyxl.styles.Font(bold=True)
    
    # 填入時間槽和課程
    processed = set()  # 記錄已處理的儲存格
    
    for row_idx, time_slot in enumerate(time_slots, start=2):
        # 時間欄
        time_cell = ws.cell(row=row_idx, column=1)
        time_cell.value = time_slot
        time_cell.alignment = center_alignment
        time_cell.border = thin_border
        
        # 各天的課程
        for day_idx in range(5):
            cell_coord = (row_idx - 2, day_idx)  # 課表內部座標
            
            # 如果已處理過（合併的一部分），跳過
            if cell_coord in processed:
                continue
            
            col_letter = get_column_letter(day_idx + 2)
            cell = ws[col_letter + str(row_idx)]
            
            course_info = timetable[row_idx - 2][day_idx]
            
            if course_info is not None:
                # 檢查是否是新課程的起始
                if course_info["row"] == row_idx - 2:
                    course_name = course_info["name"]
                    teacher = course_info["teacher"] + "教授"
                    cell.value = f"{course_name}\n{teacher}"
                    
                    # 計算合併範圍
                    merge_rows = course_info["end_slot"] - course_info["start_slot"]
                    if merge_rows > 1:
                        merge_start = row_idx
                        merge_end = row_idx + merge_rows - 1
                        ws.merge_cells(f"{col_letter}{merge_start}:{col_letter}{merge_end}")
                        
                        # 標記已處理
                        for i in range(merge_rows):
                            processed.add((row_idx - 2 + i, day_idx))
                    else:
                        processed.add(cell_coord)
                    
                    # 檢查是否為衝突
                    if any((row_idx - 2 + i, day_idx) in conflict_cells for i in range(merge_rows)):
                        cell.fill = red_fill
                    
                    cell.alignment = center_alignment
                    cell.border = thin_border
                    cell.font = openpyxl.styles.Font(size=11)
                    ws.row_dimensions[row_idx].height = 45
                    if merge_rows > 1:
                        for i in range(1, merge_rows):
                            ws.row_dimensions[row_idx + i].height = 45
            else:
                # 空心格
                cell.alignment = center_alignment
                cell.border = thin_border
                ws.row_dimensions[row_idx].height = 30
    
    # 儲存檔案
    wb.save("timetable.xlsx")
    print("✓ 課表已生成：timetable.xlsx")

if __name__ == "__main__":
    create_excel()
