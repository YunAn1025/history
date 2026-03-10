from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 創建工作簿和工作表
wb = Workbook()
sheet = wb.active
sheet.title = "時間表"

# 設定標題
sheet['A1'] = '時間'
sheet['B1'] = '內容'
sheet['C1'] = '講者'

# 資料列表
data = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:40", "content": "開場致詞", "speaker": "王教授"},
    {"time": "09:40~10:05", "content": "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "speaker": "劉教授"},
    {"time": "10:05~10:30", "content": "下世代B5G/6G專網應用與未來趨勢", "speaker": "陳教授"},
    {"time": "10:30~10:50", "content": "Break", "speaker": "無"},
    {"time": "10:50~11:20", "content": "從O-RAN到AI-RAN 智慧通訊的節能應用", "speaker": "教學團隊"},
    {"time": "11:20~12:00", "content": "O-RAN環境和各模組化功能介紹", "speaker": "教學團隊"},
    {"time": "12:00~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "O-RAN 的市場應用案例", "speaker": "教學團隊"},
    {"time": "14:00~14:30", "content": "O-RAN OSC環境建置教學", "speaker": "教學團隊"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:50", "content": "O-RAN OSC第三方應用程式 xApps建置教學", "speaker": "教學團隊"},
    {"time": "15:50~16:30", "content": "現場討論時間", "speaker": "教學團隊"}
]

# 填充資料
for i, item in enumerate(data, start=2):
    sheet[f'A{i}'] = item['time']
    if item['speaker'] == '無':
        sheet[f'B{i}'] = item['content']
        sheet.merge_cells(f'B{i}:C{i}')
    else:
        sheet[f'B{i}'] = item['content']
        sheet[f'C{i}'] = item['speaker']

# 設定樣式：置中、自動換行、加框線
alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

for row in sheet.iter_rows():
    for cell in row:
        cell.alignment = alignment
        cell.border = border

# 設定欄寬適中
for col in range(1, 4):
    sheet.column_dimensions[get_column_letter(col)].width = 25

# 儲存檔案
wb.save('history.xlsx')
print("時間表已生成並儲存為 history.xlsx")