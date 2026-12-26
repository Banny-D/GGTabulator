from contextlib import closing
from decimal import DecimalException
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from xlsxwriter.exceptions import FileCreateError

from ggt_functions import calculate, read_paid, read_symbols
from ggt_output import COPYRIGHT, EMAIL, write_output


def convert(source, output):
    if Path(source).resolve() == Path(output).resolve():
        raise ValueError('输入文件与输出文件相同，请先将输入文件改名')
    with closing(load_workbook(source, read_only=True, data_only=True)) as book:
        if not book.worksheets or book.worksheets[0].title in ('paid', 'symbol'):
            raise ValueError('请将排表放在第一个工作表')
        groups, orders = calculate(book.worksheets[0], read_symbols(book))
        paid = read_paid(book)
    write_output(output, groups, orders, paid)


def main():
    print('拖动输入文件到窗口内，直接按回车则使用默认文件 input.xlsx')
    source = input('也可以手动输入文件名（含 .xlsx 后缀）：').strip().strip('"') or 'input.xlsx'
    try:
        convert(source, 'output.xlsx')
    except FileNotFoundError:
        print(f'错误：未找到文件“{source}”')
    except FileCreateError:
        print('错误：无法写入 output.xlsx，请关闭已打开的输出文件并检查目录写入权限。')
    except (InvalidFileException, BadZipFile, KeyError, ParseError):
        print('错误：无法读取工作簿，请检查文件是否为有效的 .xlsx 文件。')
    except DecimalException:
        print('错误：金额超出可计算范围，请检查均价、调价和已交金额。')
    except (ValueError, OSError) as error:
        print(f'错误：{error}')
    else:
        print('成功输出结果到 output.xlsx')
        print(COPYRIGHT)
        print('E-mail:', EMAIL)
        return 1
    return 0


if __name__ == '__main__':
    while True:
        main()
        if input('按回车重启程序，输入 q 退出：') == 'q':
            break
