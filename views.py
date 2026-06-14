# Create your views here.
import io
import traceback
from rest_framework.views import APIView
import pandas as pd
import xlsxwriter
import math
import numpy as np
import spacy
import re
from django.http import HttpResponse, JsonResponse
import boto3
import os
from io import BytesIO
import random

s3_client = boto3.client('s3', aws_access_key_id=os.environ['AWS_ACCESS_KEY_ID'],
                         aws_secret_access_key=os.environ['AWS_SECRET_ACCESS_KEY'],
                         region_name=os.environ['AWS_REGION'],
                         endpoint_url=(os.environ.get('AWS_S3_ENDPOINT') or None)
                         )
nlp = spacy.load('en_core_web_sm')

def random_with_N_digits(n):
    range_start = 10**(n-1)
    range_end = (10**n)-1
    return random.randint(range_start, range_end)
randomInt = lambda: random.randint(0, 99)

def write_grouped_sheet(sheet_df, workbook, sheet_name):
    print('sheet name', sheet_name)
    if len(sheet_name) > 31:
        sheet_name = sheet_name[0:24] + sheet_name[-7:]
    sheet_color = str('#FFFFFF')
    try:
        worksheet = workbook.add_worksheet(sheet_name)
    except:
        worksheet = workbook.add_worksheet(sheet_name[0:24] + str(random_with_N_digits(31 - 24)))
    worksheet.set_tab_color(sheet_color)
    # widths = [max([len(str(x)) for x in sheet_df[col].values]) for col in sheet_df.columns]
    widths = []
    for col in sheet_df.columns:
        lens = [15]
        for x in sheet_df[col].values:
            lens.append(len(str(x)))
        widths.append(max(lens))

    for i, width in enumerate(widths):
        worksheet.set_column(i, i, width * 1.1)

    # Add a bold format to use to highlight cells.
    bold = workbook.add_format({'bold': 1})
    bold.set_text_wrap()
    # Add a number format for cells with money.
    money_format = workbook.add_format({'num_format': '$#,##0.00_);($#,##0.00)'})
    money_format.set_text_wrap()
    # normal cell format
    cell_format = workbook.add_format()
    cell_format.set_text_wrap()

    # long text cell format
    long_cell_format = workbook.add_format()

    # sum format
    sum_format = workbook.add_format({
        'bold': True,
        'border': 1,
        'align': 'center',
        'valign': 'vcenter',
        'fg_color': sheet_color,
        'border_color':'#000000',
        'num_format': '$#,##0.00_);($#,##0.00)'
    })

    col = 0
    row = 0
    # write headers
    for col_name in sheet_df.columns:
        worksheet.write_string(row, col, col_name, bold)
        col += 1

    # write data
    col = 0
    row += 1
    for index, items in sheet_df.iterrows():
        # write row
        for item in list(items):
            if (isinstance(item, float) or 
                  (isinstance(item, int) and len(str(item)) < 7) and not math.isnan(item)) :
                worksheet.write_number(row, col, item, money_format)
            else:
                if len(str(item)) > 100:
                    worksheet.write_string(row, col, str(item), long_cell_format)
                else:
                    worksheet.write_string(row, col, str(item), cell_format)
            col += 1
        # new row
        row += 1
        col = 0
    # write sum Amount
    worksheet.write_number(row + 1, list(sheet_df.columns).index("Amount"), sheet_df['Amount'].sum(), sum_format)
    return sheet_color

def money_to_int(money_txt):
    if not isinstance(money_txt, str):
        try:
            return float(money_txt)
        except ValueError:
            return 0.0
    number = re.findall("\d+\.\d+", money_txt)[0]
    if ')' in money_txt:
        return -1 * float(number)
    else:
        return float(number)


def desc_to_txt(desc):
    return str(desc)


def money_str_to_float(value):
    return float(str(value).strip().replace('$', '').replace(',', '').replace(' ', ''))


def reformat_money_columns(row, debit, credit):
    if math.isnan(money_str_to_float(row[debit])):
        return money_str_to_float(row[credit])
    return -1 * abs(money_str_to_float(row[debit]))


def set_details_column(row):
    if math.isnan(row['Amount']):
        return ''
    elif row['Amount'] < 0:
        return 'Debit'
    else:
        return 'Credit'


def set_sheet_to_known_format(unknown_bank_sheet):
    unknown_bank_sheet.columns = unknown_bank_sheet.columns.str.replace(' ', '')
    column_names = unknown_bank_sheet.columns
    print(column_names)
    # if amount does not exist, we need to fix the formatting of the money in the sheet
    if 'Amount' not in column_names:
        # create a try for each bank type
        # Citi Bank
        if 'Debit' in column_names and 'Credit' in column_names:  # city bank money columns
            try:
                unknown_bank_sheet['Amount'] = unknown_bank_sheet.apply(reformat_money_columns, axis=1,
                                                                        args=('Debit', 'Credit'))
            except:
                pass

        # Signal Bank
        elif 'DEBIT' in column_names and 'CREDIT' in column_names:  # signature
            try:
                unknown_bank_sheet = unknown_bank_sheet.rename(
                    columns={'Unnamed:1': 'Description', 'Unnamed:4': 'Details'})
                unknown_bank_sheet['Description'] = unknown_bank_sheet['Description'].apply(desc_to_txt)
                unknown_bank_sheet['Amount'] = unknown_bank_sheet.apply(reformat_money_columns, axis=1,
                                                                        args=('DEBIT', 'CREDIT'))
            except:
                pass

        # Trans Data
        elif 'Debitamount' in column_names and 'Creditamount' in column_names:
            try:
                if 'Description' not in column_names and 'Additionalnarrative' in column_names:
                    unknown_bank_sheet.rename(columns={'Additionalnarrative': 'Description'}, inplace=True)
                unknown_bank_sheet['Amount'] = unknown_bank_sheet.apply(reformat_money_columns, axis=1,
                                                                        args=('Debitamount', 'Creditamount'))
                unknown_bank_sheet['Description'] = unknown_bank_sheet['Description'].apply(desc_to_txt)
            except:
                pass

        # STMT Royal
        else:
            for ix, row in unknown_bank_sheet.iterrows():
                if 'Amount' in row.values or 'AMOUNT' in row.values:
                    unknown_bank_sheet.columns = unknown_bank_sheet.iloc[ix]
                    unknown_bank_sheet = unknown_bank_sheet[ix + 1:]
                    break
    else:
        unknown_bank_sheet['Amount'] = unknown_bank_sheet['Amount'].apply(money_str_to_float)

    if 'Accountnumber' in column_names:
        unknown_bank_sheet['Accountnumber'] = unknown_bank_sheet['Accountnumber'].apply(lambda x: str(x))
    if 'BankRTN' in column_names:
        unknown_bank_sheet['BankRTN'] = unknown_bank_sheet['BankRTN'].apply(lambda x: str(x))
    if 'Date' in column_names or 'date' in column_names:
      # Convert 'Date' column to date format
      if 'Date' in column_names:
          unknown_bank_sheet['Date'] = pd.to_datetime(unknown_bank_sheet['Date']).dt.strftime('%d/%m/%Y')
      # Convert 'date' column to date format
      if 'date' in column_names:
          unknown_bank_sheet['date'] = pd.to_datetime(unknown_bank_sheet['date']).dt.strftime('%d/%m/%Y')  

    unknown_bank_sheet['Details'] = unknown_bank_sheet.apply(set_details_column, axis=1)
    return unknown_bank_sheet


def get_col_widths(dataframe):
    # First we find the maximum length of the index column
    idx_max = max([len(str(s)) for s in dataframe.index.values] + [len(str(dataframe.index.name))])
    # Then, we concatenate this to the max of the lengths of column name and its values for each column, left to right
    return [idx_max] + [max([len(str(s)) for s in dataframe[col].values] + [len(col)]) for col in dataframe.columns]


# def spacy_clustering(df):
def spacy_clustering(df):
    sheets_dict = {}
    for index, row in df.iterrows():
        sheet_name = " ".join(re.findall("[a-zA-Z]+", row['Description'].strip()))
        print(sheet_name)
        sheet_name = sheet_name.replace('ORIG ID DESC', '').strip()
        sheet_name = sheet_name.replace('ORIG CO NAME', '').strip()
        sheet_name = sheet_name.replace('DATE CO ENTRY DESCR', '').strip()
        if sheet_name:
            doc = nlp(sheet_name)
            if len(doc.ents) > 0:
                if doc.ents[0].label_ in ['ORG', 'PERSON']:
                    sheet_name = doc.ents[0].text
            sheet_name = sheet_name.upper()
            print([(X.text, X.label_) for X in doc.ents])
            sheet_name = sheet_name + "#" + row['Details']
            sheets_dict[sheet_name] = sheets_dict.get(sheet_name, [])
            sheets_dict[sheet_name].append(index)
    return sheets_dict

class AccountantTask(APIView):
    def get(self, request):
        return HttpResponse("success")

    def post(self, request):
        try:
            print("hereee")
            s3_client.download_file('bookready-files', request.data['balance_sheet'], request.data['name'])
            with open(request.data['name'], 'rb') as sheet:
                file_format = sheet.name.lower().split('.')[-1]
                if file_format in ['xlsx', 'xls']:
                    xls1 = pd.ExcelFile(sheet)
                    df_sheet1 = xls1.parse(sheet_name=xls1.sheet_names[0])
                    df_sheet1 = set_sheet_to_known_format(df_sheet1)
                elif file_format == 'csv':
                    df_sheet1 = pd.read_csv(sheet, sep=',', index_col=False)
                    df_sheet1 = set_sheet_to_known_format(df_sheet1)
                    df_sheet1['Amount'] = df_sheet1['Amount'].apply(money_to_int)
                else:
                    return 'Unknown filetype: {}'.format(file_format)

                print(df_sheet1.columns)
                df_sheet1.replace(np.nan, '', inplace=True)                
                df_sheet1.dropna(subset=["Description"], inplace=True)
                df_sheet1.sort_values(by='Amount', ascending=False, inplace=True, key=lambda x: abs(x))
                df_sheet1.reset_index(inplace=True, drop=True)

                sheets_dict = spacy_clustering(df_sheet1)

                sheets_dict_d_c = {}
                for name, rows_list in sheets_dict.items():
                    sheet_df = df_sheet1.iloc[rows_list]
                    for index, row in sheet_df.iterrows():
                        # sheet_name = name + " " + str(row['Details'])
                        sheets_dict_d_c[name] = sheets_dict_d_c.get(name, [])
                        sheets_dict_d_c[name].append(index)
                miscellaneous_amount = 200
                miscellaneous_list_exp = []
                miscellaneous_list_rev = []
                revenues = []
                expenses = []

                grouped_output = BytesIO()
                workbook = xlsxwriter.Workbook(grouped_output)
                list_sheets = []
                for name, rows_list in sheets_dict_d_c.items():
                    sheet_df = df_sheet1.iloc[rows_list].reset_index(drop=True)
                    list_sheets.append((sheet_df, name, sheet_df['Amount'].sum()))
                list_sheets.sort(key=lambda x: x[-1], reverse=True)

                sheets_dict_colors = {}
                for sheet in list_sheets:
                    print(sheet[-1])
                    if abs(sheet[-1]) > miscellaneous_amount:  # not miss
                        # write sheet here
                        sheet_color = write_grouped_sheet(sheet[0], workbook, sheet[1])
                        sheets_dict_colors[sheet[1]] = {
                            'color': sheet_color,
                            'df': sheet[0],
                            'amount': sheet[-1]
                        }
                        # classify sheet
                        if sheet[-1] > 0:
                            revenues.append((sheet[1], sheet[-1]))
                        else:
                            expenses.append((sheet[1], sheet[-1]))
                    else:  # miss sheet
                        # classify missilenious sheet
                        if sheet[-1] > 0:
                            miscellaneous_list_rev.append(sheet)
                        else:
                            miscellaneous_list_exp.append(sheet)

                # consturct misssheet
                mis_sheet_exp = pd.DataFrame(columns=['Sheet Name', 'Amount'])
                mis_sheet_rev = pd.DataFrame(columns=['Sheet Name', 'Amount'])

                mis_rev = 0
                mis_exp = 0
                for m_sheet in miscellaneous_list_exp:
                    mis_sheet_exp = mis_sheet_exp.append({'Sheet Name': m_sheet[1], 'Amount': m_sheet[-1]},
                                                         ignore_index=True)
                    mis_exp += m_sheet[-1]
                for m_sheet in miscellaneous_list_rev:
                    mis_sheet_rev = mis_sheet_rev.append({'Sheet Name': m_sheet[1], 'Amount': m_sheet[-1]},
                                                         ignore_index=True)
                    mis_rev += m_sheet[-1]
                sheet_color = write_grouped_sheet(mis_sheet_exp, workbook, 'MISCELLANEOUS EXPENSES')
                sheets_dict_colors['MISCELLANEOUS EXPENSES'] = {
                    'color': sheet_color,
                    'df': mis_sheet_exp,
                    'amount': mis_exp
                }
                sheet_color = write_grouped_sheet(mis_sheet_rev, workbook, 'MISCELLANEOUS REVENUES')
                sheets_dict_colors['MISCELLANEOUS REVENUES'] = {
                    'color': sheet_color,
                    'df': mis_sheet_rev,
                    'amount': mis_rev
                }
                workbook.close()
                grouped_output.seek(0)
                grouped_sheet = grouped_output.read()

                transactions_output = BytesIO()
                workbook = xlsxwriter.Workbook(transactions_output)
                worksheet = workbook.add_worksheet('Transaction Analysis')
                worksheet.set_column(0, 0, 20)
                worksheet.set_column(1, 1, 25)
                worksheet.set_column(2, 2, 35)
                bold = workbook.add_format({'bold': 1})
                bold.set_text_wrap()
                # Add a number format for cells with money.
                money_format = workbook.add_format({'num_format': '$#,##0.00_);($#,##0.00)'})
                money_format.set_text_wrap()
                # normal cell format
                cell_format = workbook.add_format()
                cell_format.set_text_wrap()

                # long text cell format
                long_cell_format = workbook.add_format()

                # sum format

                row = 0

                # write headers
                worksheet.write_string(row, 0, "Transaction Analysis Sheet", bold)
                worksheet.write_string(row+1, 0, request.data['name'][5:], bold)
                worksheet.set_column(row,0, 25)
                row += 2

                worksheet.write_string(row, 0, "Cash Inflow", bold)
                row += 1
                rev_sum = 0
                for sheet in revenues:
                    name = sheet[0]
                    amount = sheet[-1]
                    rev_sum += amount
                    worksheet.write_string(row, 0, name, cell_format)
                    sum_format = workbook.add_format({
                        'bold': True,
                        'align': 'center',
                        'valign': 'vcenter',
                        'num_format': '$#,##0.00_);($#,##0.00)'
                    })
                    worksheet.write_number(row, 1, amount, sum_format)
                    row += 1

                worksheet.write_string(row, 0, 'MISCELLANEOUS CASH INFLOW', cell_format)
                sum_format = workbook.add_format({
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '$#,##0.00_);($#,##0.00)'
                })
                worksheet.write_number(row, 1, mis_rev, sum_format)
                row += 1
                worksheet.write_string(row, 1, '                Total Inflow' , bold )
                sum_format = workbook.add_format({
                    'top': 1,
                    'bottom': 6,
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '$#,##0.00_);($#,##0.00)'
                })
                worksheet.write_number(row, 2, rev_sum + mis_rev, sum_format)
                row += 2

                worksheet.write_string(row, 0, "Cash Outflow", bold) #396
                row += 1

                exp_sum = 0

                #getting the expenses in a descended view.
                expenses.sort(key=lambda x: x[-1], reverse=False)
              
                for sheet in expenses:
                    name = sheet[0]
                    amount = sheet[-1]
                    exp_sum += amount
                    worksheet.write_string(row, 0, name, cell_format)
                    sum_format = workbook.add_format({
                        'bold': True,
                        'align': 'center',
                        'valign': 'vcenter',
                        'num_format': '$#,##0.00_);($#,##0.00)'
                    })
                    worksheet.write_number(row, 1, amount, sum_format)
                    row += 1

                worksheet.write_string(row, 0, 'MISCELLANEOUS CASH OUTFLOW', cell_format)
                sum_format = workbook.add_format({
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '$#,##0.00_);($#,##0.00)'
                })
                worksheet.write_number(row, 1, mis_exp, sum_format)
                row += 1
                worksheet.write_string(row, 1, '               Total Outflow' , bold )
                sum_format = workbook.add_format({
                    'top': 1,
                    'bottom': 6,
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '$#,##0.00_);($#,##0.00)'
                })
                worksheet.write_number(row, 2, exp_sum + mis_exp, sum_format)
                row += 2
                worksheet.write_string(row, 1, "Total Inflow / (Outflow)", cell_format)
                sum_format = workbook.add_format({
                    'top': 1,
                    'bottom': 6,
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'num_format': '$#,##0.00_);($#,##0.00)'
                })
                worksheet.write_number(row, 2, exp_sum + mis_exp + rev_sum + mis_rev, sum_format)

                workbook.close()
                transactions_output.seek(0)
                transctions_sheet = transactions_output.read()
                transactions_output_url = str(request.data['userId']) + '/' + str(
                    request.data['fileId']) + '/' + 'transactions_analysis.xlsx'
                grouped_sheet_url = str(request.data['userId']) + '/' + str(
                    request.data['fileId']) + '/' + 'grouped.xlsx'
                s3_client.upload_fileobj(io.BytesIO(transctions_sheet), 'bookready-files', transactions_output_url)
                s3_client.upload_fileobj(io.BytesIO(grouped_sheet), 'bookready-files', grouped_sheet_url)

                data = {
                    'transaction_analysis': transactions_output_url,
                    'grouped_sheet': grouped_sheet_url,
                }
            os.remove(request.data['name'])
            return JsonResponse(data)
        except Exception as e:
            os.remove(request.data['name'])
            traceback.print_exc()
            return JsonResponse({'message': "error"}, status=500)
