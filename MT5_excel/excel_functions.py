from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

# Clear cells e.g. A1:C9 in worksheet
def excel_clear_cells(wb, ws_name, cell_range):
  ws = wb[ws_name]
  for row in ws[cell_range]:
    for cell in row:
      cell.value = None

# Copy cells from a worksheet (with starting row & col, and no. of rows & no. of cols) to a cell in another worksheet (with row & col no. of cell location)
def excel_copy_cells(wb, from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1):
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
   col_num = 0
   for letter in letters:
      col_num = col_num * 26 + (ord(letter) - ord('A') + 1)
   return col_num
   
# extend formula from next row (up to nr of rows) , c1 & cn are letters e.g. A, AB
def excel_extend_formula(wb, ws_name, c1_alph, cn_alph, from_r, nr):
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

def excel_1st_match_in_col(wb, ws_name, col_alph, keyword):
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






