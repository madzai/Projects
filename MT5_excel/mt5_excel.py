from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
# https://www.tutorialspoint.com/python_data_persistence/data_persistence_openpyxl_module.htm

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

# Copy cells from a worksheet (with starting row & col, and no. of rows & no. of cols) to a cell in another worksheet (with row & col no. of cell location)
def excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1):
   from_ws = wb[from_ws_name]
   to_ws = wb[to_ws_name]

   for r in range(0, nr):
      for c in range(0, nc):
         copied_cell = from_ws.cell(from_r1 + r, from_c1 + c)
         to_ws.cell(to_r1 + r, to_c1 + c).value = copied_cell.value

def alph_order(letter):
   # not string or character
   if not isinstance(letter, str):
      return 0
   # not single character or not A-Z
   if len(letter) != 1 or ord(letter) < ord('A') or ord(letter) > ord('Z'):
      return 0
   return ord(letter) - ord('A') + 1

# Col letter e.g. A -> 1, AA -> 27
def letter_to_num(letters):
   if len(letters) == 1:
      return alph_order(letters)
   elif len(letters) == 2:
      order1 = alph_order(letters[0])
      order2 = alph_order(letters[1])
      return order1 * alph_order('Z') + order2

# AI
# Get row number of the last row with data in a column (e.g. A) of a worksheet
def excel_bottom_row(ws_name, col_alph):
   ws = wb[ws_name]
   if not isinstance(col_alph, str):
      return 0

   col_alph = col_alph.strip().upper()
   if not col_alph or not col_alph.isascii() or not col_alph.isalpha():
      return 0

   for row in range(ws.max_row, 0, -1):
      if ws[f"{col_alph}{row}"].value is not None:
         return row
   return 0
   
# extend formula from next row (up to nr of rows) , c1 & cn are letters e.g. A, AB
def excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr):
   ws = wb[ws_name]
   nc = letter_to_num(cn_alph) - letter_to_num(c1_alph) + 1
   for r in range(1, nr + 1):
      for c in range(0, nc):
         from_col = get_column_letter(letter_to_num(c1_alph) + c) # e.g. N
         from_row = str(from_r)
         from_loc = from_col + from_row
         to_col = from_col
         to_row = str(from_r + r)
         to_loc = to_col + to_row
         ws[to_loc] = Translator(ws[from_loc].value, origin=from_loc).translate_formula(to_loc)

class Account():
   def __init__(self, name, source_pos_rn, source_deals_r1, source_deals_rn, source_now_r1, source_now_rn, source_bal_r1):
      self.name = name
      self.source_pos_rn = source_pos_rn
      self.source_deals_r1 = source_deals_r1
      self.source_deals_rn = source_deals_rn
      self.source_now_r1 = source_now_r1
      self.source_now_rn = source_now_rn
      self.source_bal_r1 = source_bal_r1
      self.ws_source = name
      self.ws_deals = name + ' deals'
      self.ws_pos = name + ' pos'
      self.ws_now = name + ' now'
      self.input_deals = 'A2:N5000'
      self.input_pos = 'A2:O5000'
      self.input_now = 'A2:M5000'
      self.input_bal = 'AO1:AO5000'
      self.nr_pos = source_pos_rn - 8 + 1
      self.nr_deals = source_deals_rn - source_deals_r1 + 1
      self.nr_now = source_now_rn - source_now_rn + 1
      self.nc_pos = 13
      self.nc_deals = 13
      self.nc_now = 12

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

   def copy_pos(self):
      from_ws_name = self.ws_source
      from_r1 = 8
      from_c1 = 1
      nr = self.nr_pos
      nc = self.nc_pos
      to_ws_name = self.ws_pos
      to_r1 = 2
      to_c1 = 1
      # no. of rows of data before adding input data, i.e. last row with formula
      # len(ws['A'])
      # print(f"{to_ws_name} - col A b4 copying data: {len(to_ws_name['A'])}") # error

      from_r = wb[to_ws_name].max_row
      print(f"{to_ws_name}: copy row {from_r}, {nr} rows to add") # error: gives large no.
      excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)
      # Extend formula
      ws_name = to_ws_name      
      c1_alph = 'N'
      cn_alph = 'AL'
      from_r = len(wb[to_ws_name][c1_alph])
      print(f"col {c1_alph} row {from_r}")
      excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)
      # print(f"{to_ws_name} - col A after data: {len(to_ws_name['A'])}")

   def copy_deals(self):
      from_ws_name = self.ws_source
      from_r1 = self.source_deals_r1
      from_c1 = 1
      nr = self.nr_deals
      nc = self.nc_deals
      to_ws_name = self.ws_deals
      to_r1 = 2
      to_c1 = 1
      # no. of rows of data before adding input data, i.e. last row with formula
      # print(f"{to_ws_name} - col A b4 copying data: {len(to_ws_name['A'])}") # error

      from_r = wb[to_ws_name].max_row
      print(f"{to_ws_name}: copy row {from_r}, {nr} rows to add")
      excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)
      # Extend formula
      ws_name = to_ws_name      
      c1_alph = 'O'
      cn_alph = 'X'
      from_r = len(wb[to_ws_name][c1_alph])
      print(f"col {c1_alph} row {from_r}")
      excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)
      # print(f"{to_ws_name} - col A after copying data: {len(to_ws_name['A'])}")

   def copy_now(self):      
      from_ws_name = self.ws_source
      from_r1 = self.source_now_r1
      from_c1 = 1
      nr = self.nr_now
      nc = self.nc_now
      to_ws_name = self.ws_now
      to_r1 = 2
      to_c1 = 1
      # print(f"{to_ws_name} - col A b4 copying data: {len(to_ws_name['A'])}") # error

      # Copy now position (check if there is any position first)
      if from_r1 > 0:
         # no. of rows of data before adding input data, i.e. last row with formula
         from_r = wb[to_ws_name].max_row
         print(f"{to_ws_name}: copy row {from_r}, {nr} rows to add")
         excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)
         # Extend formula
         ws_name = to_ws_name      
         c1_alph = 'N'
         cn_alph = 'AL'
         from_r = len(wb[to_ws_name][c1_alph])
         print(f"col {c1_alph} row {from_r}")
         excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)
         # print(f"{to_ws_name} - col A after copying data: {len(to_ws_name['A'])}")

   def copy_bal(self):
      # Copy balance details
      from_ws_name = self.ws_source
      from_r1 = self.source_bal_r1
      from_c1 = 4
      nr = 4
      nc = 1
      to_ws_name = self.ws_now
      to_r1 = 1
      to_c1 = 41
      excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

   def copy_data(self):
      self.copy_pos()
      self.copy_deals()
      self.copy_now()
      self.copy_bal()

acct_y = Account('y', y_source_pos_rn, y_source_deals_r1, y_source_deals_rn, y_source_now_r1, y_source_now_rn, y_source_bal_r1)
acct_z = Account('z', z_source_pos_rn, z_source_deals_r1, z_source_deals_rn, z_source_now_r1, z_source_now_rn, z_source_bal_r1)

# acct_y.init_input()
# acct_z.init_input()
# acct_y.copy_data()
# acct_z.copy_data()

# acct_z.test()

# wb.save(file_path)
# wb.close()

# print(letter_to_num('AA'))
# print(get_column_letter(28))

ws_name, col_alph = 'z pos', 'A'
print(f"{ws_name} col {col_alph}: {excel_bottom_row(ws_name, col_alph)}")

ws_name, col_alph = 'z pos', 'P'
print(f"{ws_name} col {col_alph}: {excel_bottom_row(ws_name, col_alph)}")


