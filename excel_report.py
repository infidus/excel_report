import openpyxl as xl
import os

# В имени файла для записи на первом месте должен находиться "+"
# Файлы с данными должны иметь расширение .xlsx

# Параметры файлов с данными
data_start_row = 2
data_serial_col = 'E'
date_value_col = 'C'

# Параметры выходного файла
output_start_row = 2
output_serial_col = 'D'
output_value_col = 'C'


def get_all_files():
    ''' Возвращает список имен файлов с данными и имя файла для записи данных '''

    o_file = ''
    new_list = []
    
    f_list = os.listdir()

    for file in f_list:

        if file[0] == '+':
            o_file = file

        if file.endswith('.xlsx') and not file[0] == '+':
            new_list.append(file)

    return new_list, o_file


def get_serials_values(file, start_row, serial, value):
    ''' Возвращает список каждым элементом которого является ["серийник", "показание"] '''

    new_list = []
    
    wb = xl.load_workbook(filename=file)
    sheet = wb.active

    for val in range(start_row, len(tuple(sheet.columns)[0])+1):
        new_list.append([sheet[serial+str(val)].value, sheet[value+str(val)].value])

    return new_list


def fill_output_file(file, sv_list, start_row, serial, value):
    ''' Заполняет файл для записи данными '''

    wb = xl.load_workbook(filename=file)
    sheet = wb.active
    
    for val_o in range(start_row, len(tuple(sheet.columns)[0])+1):
        for val in sv_list:
            cell_val = sheet[serial+str(val_o)].value
            if cell_val and val[0] and val[1] and int(cell_val) == int(val[0]):
                sheet[value+str(val_o)] = int(val[1])

    wb.save(file)


# Основная часть

serials_values_list = []

files_list, output_file = get_all_files()

for file in files_list:
    serials_values_list += get_serials_values(file=file,
                                              start_row=data_start_row,
                                              serial=data_serial_col,
                                              value=date_value_col)

fill_output_file(file=output_file,
                 sv_list=serials_values_list,
                 start_row=output_start_row,
                 serial=output_serial_col,
                 value=output_value_col)

    

input('Well Done!')

