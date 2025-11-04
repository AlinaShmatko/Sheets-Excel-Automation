import pandas as pd
import gspread
from dotenv import load_dotenv
from gspread_dataframe import set_with_dataframe
import datetime
import os
import xlwings as xw
from openpyxl import load_workbook
from selenium_funk import (fix_errors_in_numb, fix_errors_in_adv)


# Upload .env to the environment
load_dotenv()

link = os.getenv("LINK")
login_crm1 = os.getenv("LOGIN_CRM1")
parol_crm1 = os.getenv("PAROL_CRM1")

link_crm2 = os.getenv("LINK_CRM2")
login_crm2 = os.getenv("LOGIN_CRM2")
parol_crm2 = os.getenv("PAROL_CRM2")

link_crm3 = os.getenv("LINK_CRM3")
login_crm3 = os.getenv("LOGIN_CRM3")
parol_crm3 = os.getenv("PAROL_CRM3")


def clear(worksheet):
    # Clear column W
    worksheet.batch_clear([f'A1:A'])
    # Time
    now = datetime.datetime.now()
    month = now.month
    if month < 10:
        month = f"0{month}"
    today = f"{now.day}.{month}"
    minute = now.time().minute
    if minute < 10:
        minute = f"0{minute}"
    time = f"{now.time().hour}:{minute}"
    print(f"Update time: {today}, {time}")
    values_to_insert = [["Update time:"], [f'Day - {today}'], [f'Time - {time}']]
    worksheet.update(values_to_insert, 'A1:A3')


def numbs_sheet(col, error_in_numbs):
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    spreadsheet_numbs = gc.open("Name of Sheets with Numbs")
    ws = spreadsheet_numbs.get_worksheet(1)
    if col == 12:
        ws = spreadsheet_numbs.get_worksheet(1)
    elif col == 23:
        ws = spreadsheet_numbs.get_worksheet(2)
    elif col == 30:
        ws = spreadsheet_numbs.get_worksheet(3)
    else:
        print("The column values were not 12 and not 22, perhaps they shifted.")
    data = ws.get_all_values()
    numbs = []
    partn_list = []
    unknown_partn = []
    # for each numbs
    for part in error_in_numbs:
        # for each row in the sheet
        for x in data:
            partn_list.append(x[1])
            if x[1] == str(part):
                unknown_partn.append("")
                numb = x[0]
                numbs.append(numb)
        if str(part) not in partn_list:
            numb = ""
            print(f"{part} not in Sheets")
            numbs.append(numb)
            unknown_partn.append(str(part))
    print(numbs)
    print(unknown_partn)
    return numbs, unknown_partn


def paste_to_crm1_report(outside_ad, all_adv):
    # Authentication in Google Sheets API
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    # Insert Excel (df) into Google Sheets
    spreadsheet_allcrm = gc.open("ALLCRM_scrap")
    excel_clients_crm1 = r'C:\Users\SuperUser\Documents\Ev_report_crm1.xlsx'
    df_client = pd.read_excel(excel_clients_crm1)
    df_client['adv_lower'] = df_client['adv_name'].apply(lambda x: x.lower())
    outside_ad_df = df_client[df_client['adv_lower'].isin(outside_ad) | df_client['adv_lower'].str.startswith('crm2')]
    na_df = df_client[(~df_client['adv_lower'].isin(all_adv)) & (~df_client['adv_lower'].str.startswith('crm2'))
               & (~df_client['adv_lower'].str.startswith('example_adv'))]
    print(na_df)
    worksheet = spreadsheet_allcrm.get_worksheet(2)
    set_with_dataframe(worksheet, outside_ad_df)

    # NA
    worksheet = spreadsheet_allcrm.get_worksheet(3)
    worksheet.clear()
    set_with_dataframe(worksheet, na_df)
    clear(worksheet)


def paste_to_crm2_report(outside_ad, all_adv):
    # Authentication in Google Sheets API
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    spreadsheet_allcrm = gc.open("ALLCRM_scrap")
    excel_clients_crm2 = r'C:\Users\SuperUser\Documents\Ev_report_crm2.xlsx'
    df_client = pd.read_excel(excel_clients_crm2)
    df_client['adv_lower'] = df_client['adv_name'].apply(lambda x: x.lower())
    outside_ad_df = df_client[df_client['adv_lower'].isin(outside_ad) | df_client['adv_lower'].str.startswith('crm2')]
    na_df = df_client[~df_client['adv_lower'].isin(all_adv) & ~df_client['adv_lower'].str.startswith('crm2')]
    print(na_df)
    worksheet = spreadsheet_allcrm.get_worksheet(7)
    set_with_dataframe(worksheet, outside_ad_df)


def paste_to_crm1_6months(outside_ad_df):
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    spreadsheet_allcrm = gc.open("ALLCRM_scrap")
    worksheet = spreadsheet_allcrm.get_worksheet(5)
    worksheet.clear()
    set_with_dataframe(worksheet, outside_ad_df)


def paste_to_crm2_6months(outside_ad_df):
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    spreadsheet_allcrm = gc.open("ALLCRM_scrap")
    worksheet = spreadsheet_allcrm.get_worksheet(8)
    worksheet.clear()
    set_with_dataframe(worksheet, outside_ad_df)


def copy_6months():
    gc = gspread.service_account(filename=r'C:\Users\SuperUser\Desktop\servise_account.json')
    source_spreadsheet = gc.open("6months Report + crm1")
    paste_spreadsheet = gc.open("6months/Conversion")
    purchase_col = paste_spreadsheet.get_worksheet(0).col_values(12)
    sum_of_column = sum(
        float(value) for value in purchase_col if value)
    print("purchase:", sum_of_column)
    clients_col = paste_spreadsheet.get_worksheet(0).col_values(13)
    sum_of_column = sum(
        float(value) for value in clients_col if value)
    print("clients:", sum_of_column)

    source_worksheet = source_spreadsheet.get_worksheet(0)
    columns = source_worksheet.get_all_values()
    # Filtering values in the Month column
    filtered_columns = [col for col in columns if col[15] in ['(p) Mar', '(o).Feb', '(q).Apr']]
    # Changing the order of columns
    updated_columns = []
    for col in filtered_columns:
        updated_col = [col[0], col[1], col[2], col[3], col[11], col[12], col[15], col[16], col[20], col[21]]
        updated_columns.append(updated_col)
    updated_columns2 = []
    for col in filtered_columns:
        updated_col = [col[6], col[7], col[8]]
        if col[6] != "":
            col[6] = int(col[6])
        if col[7] != "":
            col[7] = int(col[7])
        if col[8] != "":
            col[8] = float(col[8].replace(',', '.'))
        updated_columns2.append(updated_col)

    six_months_worksheet = paste_spreadsheet.get_worksheet(0)
    six_months_worksheet.update('A1', str(updated_columns))
    six_months_worksheet.update('L1', str(updated_columns2), value_input_option='USER_ENTERED')

    six_months_columns = six_months_worksheet.get_all_values()
    common_worksheet = paste_spreadsheet.get_worksheet(1)
    common_worksheet.clear()
    common_worksheet.update('A2', str(six_months_columns), value_input_option='USER_ENTERED')
    headers = ['adv', 'integr', 'Country', 'integr_numb', 'Adv', 'Partn',
               'Month', 'Type', 'crm1', '1 / 2', 'numb', 'purchase', 'clients', 'usd']
    header_range = 'A1:N1'
    common_worksheet.update(header_range, [headers])

    # Copy crm1 and paste it into Common_deal
    crm1_worksheet = paste_spreadsheet.get_worksheet(2)
    crm1_columns = crm1_worksheet.get_all_values()
    common_worksheet.update('A7860', crm1_columns[1:], value_input_option='USER_ENTERED')

    #  Update time
    common_worksheet.batch_clear([f'R1:R3'])
    now = datetime.datetime.now()
    month = now.month
    if month < 10:
        month = f"0{month}"
    today = f"{now.day}.{month}"
    minute = now.time().minute
    if minute < 10:
        minute = f"0{minute}"
    time = f"{now.time().hour}:{minute}"
    print(f"Update time: {today}, {time}")
    values_to_insert = [["Update time:"], [f'Day - {today}'], [f'Time - {time}']]
    common_worksheet.batch_update([{
        'range': 'R1:R3',
        'values': values_to_insert
    }])

    new_purchase_col = paste_spreadsheet.get_worksheet(0).col_values(12)
    sum_of_column = sum(
        float(value) for value in new_purchase_col if value)
    print("purchase:", sum_of_column)
    new_clients_col = paste_spreadsheet.get_worksheet(0).col_values(13)
    sum_of_column = sum(
        float(value) for value in new_clients_col if value)
    print("clients:", sum_of_column)


def check_for_errors(sheet, driver, driver2, driver3):
    file_path = "C:/Users/SuperUser/Documents/Counting/outside_ad report 2025.xlsx"
    app = xw.App(visible=False)
    # wb = xw.Book(file_path)
    sheet_name = ""
    try:
        wb = app.books.open(file_path)
        sheet = wb.sheets[sheet]
        sheet_name = sheet.name
    except Exception as e:
        print(f"Error occurred: {e}")

    if sheet_name == 'clients_crm1' or sheet_name == 'clients_crm2':
        outside_ad_col = 'P'
        ser_name_col = 'G'
        numb = 'M'
        team_name = 'C'
        integration_name = 'F'
        partn = 'O'
    elif sheet_name == 'clients_crm3':
        outside_ad_col = 'P'
        ser_name_col = 'L'
        numb = 'M'
        team_name = 'Y'
        integration_name = 'D'
        partn = 'O'
    elif sheet_name == 'purchase_crm3':
        outside_ad_col = 'S'
        ser_name_col = 'O'
        numb = 'R'
        team_name = 'W'
        integration_name = 'E'
        partn = 'P'
    else:
        outside_ad_col = 'Z'
        ser_name_col = 'F'
        numb = 'Y'
        team_name = 'J'
        integration_name = 'O'
        partn = 'W'
    # P2:P(last row)
    outside_ad_data = sheet.range(f'{outside_ad_col}2:{outside_ad_col}{sheet.cells.last_cell.row}').value
    ser_name_data = sheet.range(f'{ser_name_col}2:{ser_name_col}{sheet.cells.last_cell.row}').value
    team_name_data = sheet.range(f'{team_name}2:{team_name}{sheet.cells.last_cell.row}').value
    numb_data = sheet.range(f'{numb}2:{numb}{sheet.cells.last_cell.row}').value
    partn_data = sheet.range(f'{partn}2:{partn}{sheet.cells.last_cell.row}').value
    integration_name_data = sheet.range(f'{integration_name}2:{integration_name}{sheet.cells.last_cell.row}').value
    error_in_direction = []
    error_in_numbs = []
    error_in_partn = []
    for row in range(len(outside_ad_data)):
        if outside_ad_data[row] == '#ERROR':
            if ser_name_data[row] not in error_in_direction:
                error_in_direction.append(ser_name_data[row])
                print(f"{outside_ad_data[row]} in column [direction]- Row {row + 2} in {sheet_name}- adv: {ser_name_data[row]}")
        if numb_data[row] == '#ERROR':
            if team_name_data[row] not in error_in_numbs:
                error_in_numbs.append(team_name_data[row])
                print(f'{numb_data[row]} in column [numb]')
                print(f"Row {row + 2} in {sheet_name}- Team_Name: {team_name_data[row]}")
        if partn_data[row] == '#ERROR':
            if integration_name_data[row] not in error_in_partn:
                error_in_partn.append(integration_name_data[row])
                print(f'{partn_data[row]} in column [partn]')
                print(f"Row {row + 2} in {sheet_name}- Integration: {integration_name_data[row]}")

    error_in_direction = [x for x in error_in_direction if not x.startswith(("crm2", "crm3"))]
    wb.close()
    app.quit()

    lin, col, log, par = "", "", "", ""
    need_driver = driver
    if sheet_name == 'clients_crm1':
        lin, col, log, par = link, 12, login_crm1, parol_crm1
        need_driver = driver
    if sheet_name == 'clients_crm2':
        lin, col, log, par = link_crm2, 23, login_crm2, parol_crm2
        need_driver = driver2
    if sheet_name == 'clients_crm3':
        lin, col, log, par = link_crm3, 30, login_crm3, parol_crm3
        need_driver = driver3
    workbook = load_workbook(file_path)
    vpr = workbook['vprrr']
    if len(error_in_numbs) > 0:
        print(f"error_in_numbs = {error_in_numbs}")
        numbfs, unknown_partn = numbs_sheet(col, error_in_numbs)
        unknown_numb_list = fix_errors_in_numb(unknown_partn, need_driver)
        print(f"unknown_numb_list {unknown_numb_list}")
        index2 = 0
        numb_list = []
        for x in numbfs:
            if x == "":
                partn = unknown_numb_list[index2]
                numb_list.append(partn)
            else:
                numb_list.append(x)
            index2 += 1
        print(f"numb_list - {numb_list}")

        index = 0
        for numb in numb_list:
            last_row = 0  #Find the last line in numbs
            for row in range(1, vpr.max_row + 1):
                if vpr.cell(row=row, column=col).value is not None:
                    last_row += 1
            vpr.cell(row=last_row + 1, column=col, value=numb)
            vpr.cell(row=last_row + 1, column=col+1, value=error_in_numbs[index])
            index += 1
        workbook.save(file_path)

    outside_ad = workbook['outside_ad_Advs']
    if len(error_in_direction) > 0:
        print(f'Error when drawing the direction in {sheet_name} - {error_in_direction}')
        try:
            directions = fix_errors_in_adv(error_in_direction, need_driver)
            print(directions)
        except:
            try:
                directions = fix_errors_in_adv(error_in_direction, driver2)
                print(directions)
            except:
                directions = fix_errors_in_adv(error_in_direction, driver)
                print(directions)
        index = 0
        try:
            for adv in error_in_direction:
                print(f'for adv in unknown_Advs_list: {adv}')
                last_row = 0  # Find the last line in adv
                for row in range(1, outside_ad.max_row + 1):
                    if outside_ad.cell(row=row, column=1).value is not None:
                        last_row += 1
                outside_ad.cell(row=last_row + 1, column=1, value=error_in_direction[index])
                outside_ad.cell(row=last_row + 1, column=2, value=error_in_direction[index].lower())
                outside_ad.cell(row=last_row + 1, column=13, value=directions)
                index += 1
        except:
            print(f'for adv in unknown_Advs_list: NOT FOUND')
        workbook.save(file_path)
    workbook.close()
