from openpyxl import load_workbook

# Specify file to open
file_name = "MT5 - Test.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

wb = load_workbook(file_path)

# Specify worksheet names
ws_deals = ['y deals', 'z deals']
ws_pos = ['y pos', 'z pos']
ws_now = ['y now', 'z now']

def excel_clear_range(cell_range):
  # ws = wb[ws_name]
  ws = wb.active
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

def clear_deals(ws_name):
  ws = wb[ws_name]
  data = ws['A1'].value
  print(data)

def clear_pos(ws_name):
  ws = wb[ws_name]
  data = ws['A1'].value

def clear_now(ws_name):
  cell_range = 'A2:M5000'
  ws = wb[ws_name]
  excel_clear_range(cell_range)

clear_now('y now')

wb.save(file_path)
wb.close ()
