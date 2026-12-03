from openpyxl import load_workbook

# Specify file to open
file_name = "MT5 - 12 Nov 2026 - Copy.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

wb = load_workbook(file_path)

# Specify worksheet names
ws_deals = ['y deals', 'z deals']
ws_pos = ['y pos', 'z pos']
ws_now = ['y now', 'z now']

# Specify cell ranges for raw data
data_deals = ['A2:N5000']
data_pos = ['A2:O5000']
data_now = ['A2:M5000', 'AO1:AO5000']

def excel_clear_range(ws_name, cell_range):
  ws = wb[ws_name]
  # ws = wb.active
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

def clear_deals():
  for ws_name in ws_deals:
    for cell_range in data_deals:
      excel_clear_range(ws_name, cell_range)

def clear_pos():
  for ws_name in ws_pos:
    for cell_range in data_pos:
      excel_clear_range(ws_name, cell_range)

def clear_now():
  for ws_name in ws_now:
    for cell_range in data_now:
      excel_clear_range(ws_name, cell_range)

clear_deals()
clear_pos()
clear_now()

wb.save(file_path)
wb.close ()
