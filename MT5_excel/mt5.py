# from excel_functions import *
from excel_functions import excel_clear_cells, excel_copy_cells, excel_extend_formula, excel_1st_match_in_col

class Account():
   def __init__(self, wb, name, pos_f_row, deals_f_row, now_f_row):
      self.wb = wb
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
      self.source_bal_r1 = excel_1st_match_in_col(self.wb, self.name, col_alph, keyword)
      self.source_bal_rn = self.source_bal_r1 + 3
      keyword = 'Open Positions'
      self.source_now_r1 = excel_1st_match_in_col(self.wb, self.name, col_alph, keyword) + 2
      self.source_now_rn = self.source_bal_r1 - 2
      keyword = 'Deals'
      self.source_deals_r1 = excel_1st_match_in_col(self.wb, self.name, col_alph, keyword) + 2
      self.source_deals_rn = self.source_now_r1 - 4
      keyword = 'Orders'
      self.source_pos_r1 = 8
      self.source_pos_rn = excel_1st_match_in_col(self.wb, self.name, col_alph, keyword) - 1
      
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

   def clear_pos(self):
      ws_name, cell_range = self.ws_pos, self.input_pos
      excel_clear_cells(self.wb, ws_name, cell_range)

   def clear_deals(self):
      ws_name, cell_range = self.ws_deals, self.input_deals
      excel_clear_cells(self.wb, ws_name, cell_range)

   def clear_now(self):
      ws_name, cell_range = self.ws_now, self.input_now
      excel_clear_cells(self.wb, ws_name, cell_range)
      cell_range = self.input_bal
      excel_clear_cells(self.wb, ws_name, cell_range)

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
      excel_copy_cells(self.wb, from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

   def copy_deals(self):
      from_ws_name = self.ws_source
      from_r1 = self.source_deals_r1
      from_c1 = 1
      nr = self.nr_deals
      nc = self.nc_deals
      to_ws_name = self.ws_deals
      to_r1 = 2
      to_c1 = 1
      excel_copy_cells(self.wb, from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)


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
         excel_copy_cells(self.wb, from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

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
      excel_copy_cells(self.wb, from_ws_name, from_r1, from_c1, nr, nc, to_ws_name, to_r1, to_c1)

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
      excel_extend_formula(self.wb, ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_deals(self):
      ws_name = self.ws_deals     
      c1_alph, cn_alph = self.deals_f_c1, self.deals_f_cn
      from_r = self.deals_f_row
      nr = self.nr_deals - self.deals_f_row + 1
      excel_extend_formula(self.wb, ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_now(self):
      ws_name = self.ws_now      
      c1_alph, cn_alph = self.now_f_c1, self.now_f_cn
      from_r = self.now_f_row
      nr = self.nr_now - self.now_f_row + 1
      excel_extend_formula(self.wb, ws_name, c1_alph, cn_alph, from_r, nr)

   def extend_formula(self):
      self.extend_pos()
      self.extend_deals()
      self.extend_now()

   def renew(self):
      self.init_input()
      self.copy_data()
      self.extend_formula()


