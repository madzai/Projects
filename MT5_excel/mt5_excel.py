from openpyxl import load_workbook

# Specify file to open
file_name = "MT5 - 12 Nov 2026 - Copy.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

# Parms to specify Excel cell locations
y_source_pos_rn = 201
y_source_deals_r1 = 634
y_source_deals_rn = 1120
y_source_now_r1 = 1124
y_source_now_rn = 1124
y_source_bal_r1 = 1126

z_source_pos_rn = 254
z_source_deals_r1 = 795
z_source_deals_rn = 1392
z_source_now_r1 = 0
z_source_now_rn = 0
z_source_bal_r1 = 1394

wb = load_workbook(file_path)

# Clear cells e.g. A1:C9 in worksheet
def excel_clear_cells(ws_name, cell_range):
  ws = wb[ws_name]
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

# Copy cells from a worksheet to a cell position in any worksheet
def excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1):
   from_ws = wb[from_ws_name]
   to_ws = wb[to_ws_name]

   for r in range(0, nr):
      for c in range(0, nc):
         copied_cell = from_ws.cell(from_r1 + r, from_c1 + c)
         to_ws.cell(to_r1 + r, to_c1 + c).value = copied_cell.value

class Account():
   def __init__(self, name, source_pos_rn, source_deals_r1, source_deals_rn, source_now_r1, source_now_rn, source_bal_r1):
      self.name = name
      self.ws_source = name
      self.ws_deals = name + ' deals'
      self.ws_pos = name + ' pos'
      self.ws_now = name + ' now'
      self.input_deals = 'A2:N5000'
      self.input_pos = 'A2:O5000'
      self.input_now = 'A2:M5000'
      self.input_bal = 'AO1:AO5000'
      self.source_pos = 'A8:M' + str(source_pos_rn)
      self.source_deals = 'A' + str(source_deals_r1) + ':N' + str(source_deals_rn)
      self.source_now = 'A' + str(source_now_r1) + ':L' + str(source_now_rn)
      self.source_bal = 'D' + str(source_bal_r1) + ':D' + str(source_bal_r1 + 3)
      self.n_pos = source_pos_rn - 8 + 1
      self.n_deals = source_deals_rn - source_deals_r1 + 1
      self.n_now = source_now_rn - source_now_rn + 1
      # self.output_deals = 'A2:N' + self.n_deals

   def clear_pos(self):
      ws_name, cell_range = self.ws_pos, self.input_pos
      excel_clear_cells(ws_name, cell_range)

   def clear_deals(self):
      ws_name, cell_range = self.ws_deals, self.input_deals
      excel_clear_cells(ws_name, cell_range)

   def clear_now(self):
      ws_name, cell_range = self.ws_now, self.input_now
      excel_clear_cells(ws_name, cell_range)
      cell_range = self.input_bal
      excel_clear_cells(ws_name, cell_range)

   def init_input(self):
      self.clear_pos()
      self.clear_deals()
      self.clear_now()

   def copy_data(self):
      print(wb[self.ws_deals].cell(1,1).value)

acct_y = Account('y', y_source_pos_rn, y_source_deals_r1, y_source_deals_rn, y_source_now_r1, y_source_now_rn, y_source_bal_r1)
acct_z = Account('z', z_source_pos_rn, z_source_deals_r1, z_source_deals_rn, z_source_now_r1, z_source_now_rn, z_source_bal_r1)

# acct_y.init_input()
# acct_z.init_input()
acct_z.copy_data()

wb.save(file_path)
wb.close()


