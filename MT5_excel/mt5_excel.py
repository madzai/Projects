from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

# Specify file to open
file_name = "MT5 - 14 Dec 2026.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

# Parms to specify Excel cell locations
# y_source_pos_rn = 203
# y_source_deals_r1, y_source_deals_rn = 642, 1133
# y_source_now_r1, y_source_now_rn = 1137, 1138
# y_source_bal_r1 = 1140

# z_source_pos_rn = 255
# z_source_deals_r1, z_source_deals_rn = 802, 1407
# z_source_now_r1, z_source_now_rn = 1411, 1414
# z_source_bal_r1 = 1416

# Row number for copying formula
y_pos_f_row, y_deals_f_row, y_now_f_row = 187, 476, 2
z_pos_f_row, z_deals_f_row, z_now_f_row = 244, 599, 2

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
   # self
   # if len(letters) == 1:
   #    return alph_order(letters)
   # elif len(letters) == 2:
   #    order1 = alph_order(letters[0])
   #    order2 = alph_order(letters[1])
   #    return order1 * alph_order('Z') + order2
   # AI
   col_num = 0
   for letter in letters:
      col_num = col_num * 26 + (ord(letter) - ord('A') + 1)
   return col_num
   
# extend formula from next row (up to nr of rows) , c1 & cn are letters e.g. A, AB
def excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr):
   ws = wb[ws_name]
   nc = letter_to_num(cn_alph) - letter_to_num(c1_alph) + 1
   # print(f"{ws_name}: {nr} rows from row {from_r}, {nc} columns")
   if nr > 0:
      for r in range(1, nr + 1):
         for c in range(0, nc):
            from_col = get_column_letter(letter_to_num(c1_alph) + c) # e.g. N
            from_row = str(from_r)
            from_loc = from_col + from_row
            to_col = from_col
            to_row = str(from_r + r)
            to_loc = to_col + to_row
            # Check if the destination cell has a forumla first before copying formula
            source_value = ws[from_loc].value
            if source_value is not None and isinstance(source_value, str) and source_value.startswith("="):
               ws[to_loc] = Translator(source_value, origin=from_loc).translate_formula(to_loc)

def excel_1st_match_in_col(ws_name, col_alph, keyword):
   if not isinstance(col_alph, str):
      return 0

   col_alph = col_alph.upper()
   if not col_alph or any(not ('A' <= letter <= 'Z') for letter in col_alph):
      return 0

   ws = wb[ws_name]
   col_num = letter_to_num(col_alph)

   for row_num in range(1, ws.max_row + 1):
      if ws.cell(row=row_num, column=col_num).value == keyword:
         return row_num

   return 0

class Account():
   # def __init__(self, name, source_pos_rn, source_deals_r1, source_deals_rn, source_now_r1, source_now_rn, source_bal_r1, pos_f_row, deals_f_row, now_f_row):
   def __init__(self, name, pos_f_row, deals_f_row, now_f_row):
      self.name = name
      self.ws_source = name
      self.ws_deals, self.ws_pos, self.ws_now = name + ' deals', name + ' pos', name + ' now'
      self.input_deals = 'A2:N5000'
      self.input_pos = 'A2:O5000'
      self.input_now = 'A2:M5000'
      self.input_bal = 'AO1:AO5000'

      # row numbers of source data
      col_alph = 'A'
      keyword = 'Balance:'
      self.source_bal_r1 = excel_1st_match_in_col(self.name, col_alph, keyword)
      self.source_bal_rn = self.source_bal_r1 + 3
      keyword = 'Open Positions'
      self.source_now_r1 = excel_1st_match_in_col(self.name, col_alph, keyword) + 2
      self.source_now_rn = self.source_bal_r1 - 2
      keyword = 'Deals'
      self.source_deals_r1 = excel_1st_match_in_col(self.name, col_alph, keyword) + 2
      self.source_deals_rn = self.source_now_r1 - 4
      keyword = 'Orders'
      self.source_pos_r1 = 8
      self.source_pos_rn = excel_1st_match_in_col(self.name, col_alph, keyword) - 1
      
      # no. of rows of data to copy from source
      self.nr_pos = self.source_pos_rn - 8 + 1
      self.nr_deals = self.source_deals_rn - self.source_deals_r1 + 1
      self.nr_now = self.source_now_rn - self.source_now_r1 + 1
      # no. of columns in input tabs
      self.nc_pos, self.nc_deals, self.nc_now = 13, 13, 12

      # Formula columns and row no. to copy formula from
      self.pos_f_c1, self.pos_f_cn = 'P', 'AO'
      self.deals_f_c1, self.deals_f_cn = 'O', 'X'
      self.now_f_c1, self.now_f_cn = 'N', 'AL'
      self.pos_f_row, self.deals_f_row, self.now_f_row = pos_f_row, deals_f_row, now_f_row

   def test(self):
      print(self.name)
      print()
      keyword = 'Pos'
      print(keyword)
      print(self.source_pos_r1)
      print(self.source_pos_rn)
      print()
      keyword = 'Deals'
      print(keyword)
      print(self.source_deals_r1)
      print(self.source_deals_rn)
      print()
      keyword = 'Now'
      print(keyword)
      print(self.source_now_r1) 
      print(self.source_now_rn) 
      print()
      keyword = 'Balance'
      print(keyword)
      print(self.source_bal_r1)
      print(self.source_bal_rn)
      print()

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
      excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

   def copy_deals(self):
      from_ws_name = self.ws_source
      from_r1 = self.source_deals_r1
      from_c1 = 1
      nr = self.nr_deals
      nc = self.nc_deals
      to_ws_name = self.ws_deals
      to_r1 = 2
      to_c1 = 1
      excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)


   def copy_now(self):      
      from_ws_name = self.ws_source
      from_r1 = self.source_now_r1
      from_c1 = 1
      nr = self.nr_now
      nc = self.nc_now
      to_ws_name = self.ws_now
      to_r1 = 2
      to_c1 = 1

      # Copy now position (check if there is any position first)
      if from_r1 > 0:
         # no. of rows of data before adding input data, i.e. last row with formula
         excel_copy_cells(from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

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

   def extend_pos(self):
      ws_name = self.ws_pos
      c1_alph, cn_alph = self.pos_f_c1, self.pos_f_cn
      from_r = self.pos_f_row
      nr = self.nr_pos - self.pos_f_row + 1
      excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_deals(self):
      ws_name = self.ws_deals     
      c1_alph, cn_alph = self.deals_f_c1, self.deals_f_cn
      from_r = self.deals_f_row
      nr = self.nr_deals - self.deals_f_row + 1
      excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_now(self):
      ws_name = self.ws_now      
      c1_alph, cn_alph = self.now_f_c1, self.now_f_cn
      from_r = self.now_f_row
      nr = self.nr_now - self.now_f_row + 1
      excel_extend_formula(ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_formula(self):
      self.extend_pos()
      self.extend_deals()
      self.extend_now()

   def renew(self):
      self.init_input()
      self.copy_data()
      self.extend_formula()


# acct_y = Account('y', y_source_pos_rn, y_source_deals_r1, y_source_deals_rn, y_source_now_r1, y_source_now_rn, y_source_bal_r1, y_pos_f_row, y_deals_f_row, y_now_f_row)
# acct_z = Account('z', z_source_pos_rn, z_source_deals_r1, z_source_deals_rn, z_source_now_r1, z_source_now_rn, z_source_bal_r1, z_pos_f_row, z_deals_f_row, z_now_f_row)
acct_y = Account('y', y_pos_f_row, y_deals_f_row, y_now_f_row)
acct_z = Account('z', z_pos_f_row, z_deals_f_row, z_now_f_row)

# acct_y.test()
# acct_z.test()

acct_y.renew()
acct_z.renew()

wb.save(file_path)
wb.close() 







