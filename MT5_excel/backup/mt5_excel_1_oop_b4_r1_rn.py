from openpyxl import load_workbook

# Specify file to open
file_name = "MT5 - 12 Nov 2026 - Copy.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

# Parms to specify Excel cell locations
y_source_pos = "A8:M201" 
y_source_deals = "A634:N1120"
y_source_now = "A1124:L1124"
y_source_bal_r1 = 1126

z_source_pos = "A8:M254" 
z_source_deals = "A795:N1392"
z_source_now = ""
z_source_bal_r1 = 1394

# Alt
y_source_pos_rn = 201
y_source_deals_r1 = 634
y_source_deals_rn = 1120
y_source_now_r1 = 1124
y_source_now_rn = 1124
y_source_bal_r1 = 1126

y_source_pos = 'A8:M' + str(y_source_pos_rn)
y_source_deals = 'A' + str(y_source_deals_r1) + ':N' + str(y_source_deals_rn)
y_source_now = 'A' + str(y_source_now_r1) + ':L' + str(y_source_now_rn)


# z_source_pos_r1 = 8 
z_source_pos_rn = 254
z_source_deals_r1 = 795
z_source_deals_rn = 1392
z_source_now_r1 = 0
z_source_now_rn = 0
z_source_bal_r1 = 1394

wb = load_workbook(file_path)

def excel_clear_range(ws_name, cell_range):
  ws = wb[ws_name]
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

class Account():
   def __init__(self, name, source_deals, source_pos, source_now, source_bal_r1):
      self.name = name
      self.ws_source = name
      self.ws_deals = name + ' deals'
      self.ws_pos = name + ' pos'
      self.ws_now = name + ' now'
      self.input_deals = 'A2:N5000'
      self.input_pos = 'A2:O5000'
      self.input_now = 'A2:M5000'
      self.input_bal = 'AO1:AO5000'
      self.source_deals = source_deals
      self.source_pos = source_pos
      self.source_now = source_now
      self.source_bal_r1 = source_bal_r1
      self.source_bal = 'D' + str(source_bal_r1) + ':D' + str(source_bal_r1 + 3)

   def clear_pos(self):
      ws_name, cell_range = self.ws_pos, self.input_pos
      excel_clear_range(ws_name, cell_range)

   def clear_deals(self):
      ws_name, cell_range = self.ws_deals, self.input_deals
      excel_clear_range(ws_name, cell_range)

   def clear_now(self):
      ws_name, cell_range = self.ws_now, self.input_now
      excel_clear_range(ws_name, cell_range)
      cell_range = self.input_bal
      excel_clear_range(ws_name, cell_range)

   def init_input(self):
      self.clear_pos()
      self.clear_deals()
      self.clear_now()

   def copy_data(self):
      pass

acct_y = Account('y', y_source_deals, y_source_pos, y_source_now, y_source_bal_r1)
acct_z = Account('z', z_source_deals, z_source_pos, z_source_now, z_source_bal_r1)

# acct_y.init_input()
# acct_z.init_input()

wb.save(file_path)
wb.close()


