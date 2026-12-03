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

# Specify cell ranges for raw data input (working tabs)
data_deals = ['A2:N5000']
data_pos = ['A2:O5000']
data_now = ['A2:M5000', 'AO1:AO5000']

# Specify row numbers for source tab
ws_source = ['y', 'z']
r1_deals = [8, 8]
rn_deals = [8, 8]
r1_pos = [8, 8]
rn_pos = [8, 8]
r1_now = [8, 8]
r1_now_bal = [8, 8]
rn_now_bal = []
for r in r1_now_bal:
    rn_now_bal.append(r + 4)

def excel_clear_range(ws_name, cell_range):
  ws = wb[ws_name]
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

def excel_clear_mult_ws(ws_list, range_list):
  for ws_name in ws_list:
    for cell_range in range_list:
      excel_clear_range(ws_name, cell_range)

def mt5_init():
  for ws_list in [ws_deals, ws_pos, ws_now]:    
    if ws_list == ws_deals:
        range_list = data_deals
    elif ws_list == ws_pos:
        range_list = data_pos
    else:
      range_list = data_now
    excel_clear_mult_ws(ws_list, range_list)

# mt5_init()

# wb.save(file_path)
# wb.close()

print(rn_now)
