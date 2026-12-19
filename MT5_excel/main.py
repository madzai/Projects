from openpyxl import load_workbook
from mt5 import Account

# Specify file to open
file_name = "MT5 - 19 Dec 2026.xlsx"
folder_path = "E:/Investment/Stocks/MT5 Reports/"
file_path = folder_path + file_name

wb = load_workbook(file_path)

# Row number for copying formula
y_pos_f_row, y_deals_f_row, y_now_f_row = 187, 476, 2
z_pos_f_row, z_deals_f_row, z_now_f_row = 244, 599, 2

acct_y = Account(wb, 'y', y_pos_f_row, y_deals_f_row, y_now_f_row)
acct_z = Account(wb, 'z', z_pos_f_row, z_deals_f_row, z_now_f_row)

acct_y.renew()
acct_z.renew()

wb.save(file_path)
wb.close() 







