import xlrd
import xlwt
from xlutils.copy import copy
from openpyxl import load_workbook,Workbook

def set_out_cell(out_sheet, row, col, value):
    """
    核心函数, 保留样式地修改单元格的值
    :param out_sheet: 工作表
    :param col: 列索引
    :param row: 行索引
    :param value: 修改的值
    :return:
    """

    def _get_out_cell(_out_sheet, col_index, row_index):
        _row = _out_sheet._Worksheet__rows.get(row_index)
        if not _row:
            return None

        cell = _row._Row__cells.get(col_index)
        return cell

    previous_cell = _get_out_cell(out_sheet, col, row)
    out_sheet.write(row, col, value)
    if previous_cell:
        new_cell = _get_out_cell(out_sheet, col, row)
        if new_cell:
            new_cell.xf_idx = previous_cell.xf_idx


def getXlsObj():
    file = r'template\同花顺模板.xls'
    workbook = xlrd.open_workbook(file, formatting_info=True)
    workbook_copy = copy(workbook)
    worksheet = workbook_copy.get_sheet(0)  # 获取第一个工作表
    # worksheet = workbook_copy.sheet_by_index(0)  # 获取第一个工作表
    return workbook_copy, worksheet

def getNewWrokbook():
    return xlwt.Workbook()

def getWorkbook():
    file = r'template\同花顺模板.xls'
    workbook = xlrd.open_workbook(file, formatting_info=True)
    workbook_copy = copy(workbook)
    return workbook_copy

def saveXls(workbook_copy, filename):

    workbook_copy.save(f'export/{filename}.xls')



def openpyxlWorkbook():
    workbook = load_workbook(filename=r"template\同花顺模板.xlsx")
    sheet_temp = workbook['Sheet1']
    newworkbook=Workbook()
    return newworkbook,sheet_temp

def openpyxlSetVal(out_sheet, row, col, value):
    out_sheet.cell(row, col,value)

def openpyxlSave(workbook,filename):
    workbook.save(filename=f'export/{filename}.xls')

if __name__ == '__main__':
    file = r'template\同花顺模板.xls'
    workbook = xlrd.open_workbook(file, formatting_info=True)
    workbook_copy = copy(workbook)
    worksheet = workbook_copy.get_sheet(0)  # 获取第一个工作表

    set_out_cell(worksheet, 1, 2, '????')  # 修改数据
    workbook_copy.save(r'template\output1.xls')
