import re
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def format_table(sheet_data, type_rpt=1):
    """
    Функция форматирования листа (аналог VBA процедуры FormatTbl).
    
    Args:
        sheet_data: словарь с данными листа (содержит 'data', 'name', 'tab_color', и т.д.)
        type_rpt: тип форматирования (1 - для ошибок/предупреждений, 4 - для ShReportZx_)
    """
    if 'data' not in sheet_data or not sheet_data['data']:
        return
    
    row_count = len(sheet_data['data'])
    if row_count == 0:
        return
    
    col_count = max(len(row) for row in sheet_data['data']) if sheet_data['data'] else 0
    
    if 'formatting_info' not in sheet_data:
        sheet_data['formatting_info'] = {}
    
    fmt_info = sheet_data['formatting_info']
    
    if type_rpt == 1:
        fmt_info['header_background'] = (224, 224, 224)
        fmt_info['border_style'] = 'double'
        fmt_info['border_weight'] = 'thick'
        fmt_info['inside_horizontal_weight'] = 'hairline'
        fmt_info['inside_vertical_weight'] = 'hairline'
        fmt_info['horizontal_alignment'] = 'center'
        fmt_info['vertical_alignment'] = 'center'
        fmt_info['column_width'] = 12.2
        fmt_info['wrap_text'] = True
        fmt_info['header_bold'] = False
        fmt_info['zoom'] = 80
        fmt_info['display_gridlines'] = False
        fmt_info['auto_fit_row_1'] = True
        
    elif type_rpt == 2:
        fmt_info['insert_column_1'] = True
        fmt_info['insert_row_1'] = True
        fmt_info['column_1_width'] = 0.5
        fmt_info['row_1_height'] = 5
        fmt_info['zoom'] = 80
        fmt_info['display_gridlines'] = False
        fmt_info['select_cell'] = (2, 2)
        fmt_info['column_width'] = 12.2
        fmt_info['wrap_text'] = True
        fmt_info['horizontal_alignment'] = 'center'
        fmt_info['vertical_alignment'] = 'center'
        fmt_info['border_style'] = 'thin'
        fmt_info['header_background'] = (224, 224, 224)
        
    elif type_rpt == 3:
        fmt_info['auto_filter'] = True
        fmt_info['insert_column_1'] = True
        fmt_info['insert_row_1'] = True
        fmt_info['column_1_width'] = 0.5
        fmt_info['row_1_height'] = 5
        fmt_info['select_cell'] = (2, 2)
        
    elif type_rpt == 4:
        fmt_info['header_background'] = (226, 239, 218)
        fmt_info['border_style'] = 'double'
        fmt_info['border_weight'] = 'thick'
        fmt_info['inside_horizontal_weight'] = 'hairline'
        fmt_info['inside_vertical_weight'] = None
        fmt_info['horizontal_alignment'] = 'center'
        fmt_info['vertical_alignment'] = 'center'
        fmt_info['header_bold'] = True
        fmt_info['row_1_height'] = 80
        fmt_info['column_widths'] = [16, 16, 13, 35, 18, 14, 14, 14, 14]
        fmt_info['wrap_text'] = True
        fmt_info['zoom'] = 85
        fmt_info['display_gridlines'] = False
        
        sheet_data['name'] = "ZX_"
        sheet_data['tab_color'] = (169, 208, 142)
        
        fmt_info['row_backgrounds'] = {}
        if 'row_colors' in sheet_data:
            row_colors_list = sheet_data.get('row_colors', [])
            for row_idx in range(1, row_count):
                if row_idx < len(row_colors_list):
                    row_color = row_colors_list[row_idx]
                    if row_color:
                        fmt_info['row_backgrounds'][row_idx] = {
                            'col_start': 0,
                            'col_end': col_count - 1,
                            'color': row_color
                        }
        
        fmt_info['no_match_rows'] = []
        fmt_info['no_match_formatting'] = {}
        for row_idx in range(1, row_count):
            if row_idx < len(sheet_data['data']):
                row_data = sheet_data['data'][row_idx]
                if len(row_data) > 3:
                    if str(row_data[3]).strip() == "-":
                        fmt_info['no_match_rows'].append(row_idx)
                        fmt_info['no_match_formatting'][row_idx] = {
                            'font_color': (255, 0, 0),
                            'font_bold': True,
                            'border_style': 'double',
                            'border_color': (-16776961,),
                            'border_weight': 'thick'
                        }
                        if 'cell_comments' not in fmt_info:
                            fmt_info['cell_comments'] = {}
                        last_col_idx = len(row_data) - 1
                        fmt_info['cell_comments'][(row_idx, last_col_idx)] = "Не найдено соответствие в файле с проверкой!"
    
    print(f"  Применено форматирование TypeRpt={type_rpt} к листу '{sheet_data.get('name', 'unknown')}'")


def apply_formatting_to_worksheet(ws, sheet_data):
    """
    Применяет форматирование к Excel листу на основе информации из sheet_data['formatting_info'].
    
    Args:
        ws: openpyxl Worksheet объект
        sheet_data: словарь с данными листа (содержит 'formatting_info', 'data', и т.д.)
    """
    try:
        sheet_name = sheet_data.get('name', 'unknown')
        if 'formatting_info' not in sheet_data:
            return
        
        fmt_info = sheet_data['formatting_info']
    except Exception as e:
        print(f"  ОШИБКА в начале apply_formatting_to_worksheet: {type(e).__name__}: {e}")
        import traceback
        traceback.print_exc()
        raise
    data_rows = sheet_data.get('data', [])
    
    type_rpt = None
    if 'header_background' in fmt_info and 'column_widths' in fmt_info:
        type_rpt = 4
    elif 'insert_column_1' in fmt_info and 'insert_row_1' in fmt_info and 'auto_filter' not in fmt_info:
        type_rpt = 2
    elif 'header_background' in fmt_info:
        type_rpt = 1
    elif 'auto_filter' in fmt_info:
        type_rpt = 3
    
    if type_rpt is None:
        print(f"    Предупреждение: не удалось определить type_rpt для листа '{sheet_name}', fmt_info keys: {list(fmt_info.keys())}")
        return
    
    row_count = ws.max_row
    col_count = ws.max_column
    
    if row_count == 0 or col_count == 0:
        return
    
    
    try:
        if type_rpt == 1:
            has_auto_filter = 'auto_filter' in fmt_info and fmt_info.get('auto_filter', False)
            
            print(f"    Применение форматирования TypeRpt=1 для листа '{sheet_name}' (с автофильтром: {has_auto_filter})")
            from openpyxl.styles import Alignment, Border, PatternFill, Side
            
            row_offset = 1 if has_auto_filter else 0
            col_offset = 1 if has_auto_filter else 0
            
            if 'header_background' in fmt_info:
                bg_color = fmt_info['header_background']
                if isinstance(bg_color, (tuple, list)) and len(bg_color) >= 3:
                    try:
                        color_str = f"{int(bg_color[0]):02X}{int(bg_color[1]):02X}{int(bg_color[2]):02X}"
                        fill = PatternFill(start_color=color_str, 
                                         end_color=color_str, 
                                         fill_type='solid')
                        header_row = 1 + row_offset
                        for col_idx in range(1 + col_offset, col_count + 1):
                            ws.cell(row=header_row, column=col_idx).fill = fill
                    except (ValueError, TypeError, IndexError):
                        pass
            
            double_side = Side(border_style='double', color='000000')
            hairline_side = Side(border_style='hair', color='000000')
            
            data_start_row = 1 + row_offset
            data_start_col = 1 + col_offset
            for row_idx in range(data_start_row, row_count + 1):
                for col_idx in range(data_start_col, col_count + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    borders_dict = {}
                    
                    if row_idx == data_start_row:
                        borders_dict['top'] = double_side
                    if row_idx == row_count:
                        borders_dict['bottom'] = double_side
                    if col_idx == data_start_col:
                        borders_dict['left'] = double_side
                    if col_idx == col_count:
                        borders_dict['right'] = double_side
                    
                    if row_idx < row_count and 'bottom' not in borders_dict:
                        borders_dict['bottom'] = hairline_side
                    if col_idx < col_count and 'right' not in borders_dict:
                        borders_dict['right'] = hairline_side
                    
                    if borders_dict:
                        cell.border = Border(**borders_dict)
            
            alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for row_idx in range(data_start_row, row_count + 1):
                for col_idx in range(data_start_col, col_count + 1):
                    ws.cell(row=row_idx, column=col_idx).alignment = alignment
            
            if 'column_width' in fmt_info:
                for col_idx in range(data_start_col, col_count + 1):
                    ws.column_dimensions[get_column_letter(col_idx)].width = fmt_info['column_width']
            
            ws.row_dimensions[data_start_row].height = None
            
            if has_auto_filter:
                if 'column_1_width' in fmt_info:
                    ws.column_dimensions['A'].width = fmt_info['column_1_width']
                
                if 'row_1_height' in fmt_info:
                    ws.row_dimensions[1].height = fmt_info['row_1_height']
                
                if row_count >= 2 and col_count >= 2:
                    ws.auto_filter.ref = f"B2:{get_column_letter(col_count)}{row_count}"
            
            print(f"    Завершено форматирование TypeRpt=1 для листа '{sheet_name}'")
            
        elif type_rpt == 2:
            print(f"    Применение форматирования TypeRpt=2 для листа '{sheet_name}'")
            
            if 'column_1_width' in fmt_info:
                ws.column_dimensions['A'].width = fmt_info['column_1_width']
            
            if 'column_width' in fmt_info:
                for col_idx in range(2, col_count + 1):
                    col_letter = get_column_letter(col_idx)
                    ws.column_dimensions[col_letter].width = fmt_info['column_width']
            
            if 'row_1_height' in fmt_info:
                ws.row_dimensions[1].height = fmt_info['row_1_height']
            
            table_ranges = []
            current_table_start = None
            
            for row_idx in range(2, row_count + 1):
                first_cell_value = ws.cell(row=row_idx, column=2).value
                first_cell_str = str(first_cell_value).strip() if first_cell_value else ""
                
                is_table_header = first_cell_str in ["Вид ошибки", "Вид предупреждения"]
                
                is_empty_row = True
                for col_idx in range(2, col_count + 1):
                    cell_value = ws.cell(row=row_idx, column=col_idx).value
                    if cell_value is not None and str(cell_value).strip():
                        is_empty_row = False
                        break
                
                if is_table_header:
                    if current_table_start is not None:
                        prev_table_col_count = 0
                        for col_idx in range(col_count, 1, -1):
                            cell_value = ws.cell(row=current_table_start, column=col_idx).value
                            if cell_value is not None and str(cell_value).strip():
                                prev_table_col_count = col_idx - 1
                                break
                        table_ranges.append((current_table_start, row_idx - 1, prev_table_col_count))
                    
                    new_table_col_count = 0
                    for col_idx in range(col_count, 1, -1):
                        cell_value = ws.cell(row=row_idx, column=col_idx).value
                        if cell_value is not None and str(cell_value).strip():
                            new_table_col_count = col_idx - 1
                            break
                    current_table_start = row_idx
                elif is_empty_row and current_table_start is not None:
                    table_col_count = 0
                    for col_idx in range(col_count, 1, -1):
                        cell_value = ws.cell(row=current_table_start, column=col_idx).value
                        if cell_value is not None and str(cell_value).strip():
                            table_col_count = col_idx - 1
                            break
                    table_ranges.append((current_table_start, row_idx - 1, table_col_count))
                    current_table_start = None
            
            if current_table_start is not None:
                last_table_col_count = 0
                for col_idx in range(col_count, 1, -1):
                    cell_value = ws.cell(row=current_table_start, column=col_idx).value
                    if cell_value is not None and str(cell_value).strip():
                        last_table_col_count = col_idx - 1
                        break
                table_ranges.append((current_table_start, row_count, last_table_col_count))
            
            print(f"    Найдено таблиц: {len(table_ranges)}")
            for i, (start_row, end_row, table_col_count) in enumerate(table_ranges, 1):
                print(f"      Таблица {i}: строки {start_row}-{end_row}, колонок: {table_col_count}")
            
            from openpyxl.styles import Alignment
            if 'horizontal_alignment' in fmt_info or 'vertical_alignment' in fmt_info or 'wrap_text' in fmt_info:
                alignment = Alignment(
                    horizontal=fmt_info.get('horizontal_alignment', 'general'),
                    vertical=fmt_info.get('vertical_alignment', 'bottom'),
                    wrap_text=fmt_info.get('wrap_text', False)
                )
                for start_row, end_row, table_col_count in table_ranges:
                    for row_idx in range(start_row, end_row + 1):
                        for col_idx in range(2, table_col_count + 2):
                            if col_idx <= col_count:
                                ws.cell(row=row_idx, column=col_idx).alignment = alignment
            
            from openpyxl.styles import Border, PatternFill, Side
            header_bg_color = fmt_info.get('header_background', (224, 224, 224))
            try:
                color_str = f"{int(header_bg_color[0]):02X}{int(header_bg_color[1]):02X}{int(header_bg_color[2]):02X}"
                header_fill = PatternFill(start_color=color_str, 
                                         end_color=color_str, 
                                         fill_type='solid')
                border_style = fmt_info.get('border_style', 'thin')
                thin_side = Side(border_style=border_style, color='000000')
                cell_border = Border(
                    left=thin_side,
                    right=thin_side,
                    top=thin_side,
                    bottom=thin_side
                )
                for start_row, end_row, table_col_count in table_ranges:
                    header_row = start_row
                    for col_idx in range(2, table_col_count + 2):
                        if col_idx <= col_count:
                            cell = ws.cell(row=header_row, column=col_idx)
                            cell.fill = header_fill
                            cell.border = cell_border
                    
                    for row_idx in range(start_row + 1, end_row + 1):
                        for col_idx in range(2, table_col_count + 2):
                            if col_idx <= col_count:
                                ws.cell(row=row_idx, column=col_idx).border = cell_border
            except Exception as e:
                print(f"    ОШИБКА при применении заливки и рамок таблиц: {type(e).__name__}: {e}")
                import traceback
                traceback.print_exc()
            
            if 'row_colors' in sheet_data:
                try:
                    from openpyxl.styles import PatternFill
                    row_colors_list = sheet_data.get('row_colors', [])
                    table_data_rows = {}
                    for start_row, end_row, table_col_count in table_ranges:
                        for row_idx in range(start_row + 1, end_row + 1):
                            table_data_rows[row_idx] = table_col_count
                    
                    for list_idx, row_color in enumerate(row_colors_list):
                        excel_row = list_idx + 2
                        if excel_row in table_data_rows and row_color:
                            if isinstance(row_color, (tuple, list)) and len(row_color) >= 3:
                                try:
                                    color_str = f"{int(row_color[0]):02X}{int(row_color[1]):02X}{int(row_color[2]):02X}"
                                    fill = PatternFill(start_color=color_str, 
                                                     end_color=color_str, 
                                                     fill_type='solid')
                                    table_col_count = table_data_rows[excel_row]
                                    for col_idx in range(2, table_col_count + 2):
                                        if col_idx <= col_count:
                                            ws.cell(row=excel_row, column=col_idx).fill = fill
                                except (ValueError, TypeError, IndexError):
                                    continue
                except Exception as e:
                    print(f"    ОШИБКА при применении row_colors для TypeRpt=2: {type(e).__name__}: {e}")
                    import traceback
                    traceback.print_exc()
            
            print(f"    Завершено форматирование TypeRpt=2 для листа '{sheet_name}'")
        
        elif type_rpt == 3:
            print(f"    Применение форматирования TypeRpt=3 для листа '{sheet_name}'")
            
            if 'auto_filter' in fmt_info and fmt_info['auto_filter']:
                if row_count > 1 and col_count > 1:
                    ws.auto_filter.ref = f"B2:{get_column_letter(col_count)}{row_count}"
            
            if 'column_1_width' in fmt_info:
                ws.column_dimensions['A'].width = fmt_info['column_1_width']
            
            if 'row_1_height' in fmt_info:
                ws.row_dimensions[1].height = fmt_info['row_1_height']
        
        elif type_rpt == 4:
            print(f"    Применение форматирования TypeRpt=4 для листа '{sheet_name}'")
            from openpyxl.styles import (Alignment, Border, Font, PatternFill,
                                         Side)
            
            if 'header_background' in fmt_info:
                bg_color = fmt_info['header_background']
                if isinstance(bg_color, (tuple, list)) and len(bg_color) >= 3:
                    try:
                        color_str = f"{int(bg_color[0]):02X}{int(bg_color[1]):02X}{int(bg_color[2]):02X}"
                        fill = PatternFill(start_color=color_str, 
                                         end_color=color_str, 
                                         fill_type='solid')
                        for col_idx in range(1, col_count + 1):
                            ws.cell(row=1, column=col_idx).fill = fill
                    except (ValueError, TypeError, IndexError):
                        pass
            
            double_side = Side(border_style='double', color='000000')
            hairline_side = Side(border_style='hair', color='000000')
            
            for row_idx in range(1, row_count + 1):
                for col_idx in range(1, col_count + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    borders_dict = {}
                    
                    if row_idx == 1:
                        borders_dict['top'] = double_side
                    if row_idx == row_count:
                        borders_dict['bottom'] = double_side
                    if col_idx == 1:
                        borders_dict['left'] = double_side
                    if col_idx == col_count:
                        borders_dict['right'] = double_side
                    
                    if row_idx < row_count and 'bottom' not in borders_dict:
                        borders_dict['bottom'] = hairline_side
                    
                    if borders_dict:
                        cell.border = Border(**borders_dict)
            
            alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for row_idx in range(1, row_count + 1):
                for col_idx in range(1, col_count + 1):
                    ws.cell(row=row_idx, column=col_idx).alignment = alignment
            
            if fmt_info.get('header_bold', False):
                bold_font = Font(bold=True)
                for col_idx in range(1, col_count + 1):
                    ws.cell(row=1, column=col_idx).font = bold_font
            
            if 'row_1_height' in fmt_info:
                ws.row_dimensions[1].height = fmt_info['row_1_height']
            
            if 'column_widths' in fmt_info:
                widths = fmt_info['column_widths']
                for col_idx, width in enumerate(widths, start=1):
                    if col_idx <= col_count:
                        ws.column_dimensions[get_column_letter(col_idx)].width = width
            
            if 'row_backgrounds' in fmt_info:
                try:
                    for row_idx, bg_info in fmt_info['row_backgrounds'].items():
                        color = bg_info['color']
                        if isinstance(color, (tuple, list)) and len(color) >= 3:
                            try:
                                color_str = f"{int(color[0]):02X}{int(color[1]):02X}{int(color[2]):02X}"
                                fill = PatternFill(start_color=color_str, 
                                                 end_color=color_str, 
                                                 fill_type='solid')
                            except (ValueError, TypeError, IndexError):
                                continue
                        else:
                            continue
                        excel_row = row_idx + 1
                        for col_idx in range(1, col_count + 1):
                            ws.cell(row=excel_row, column=col_idx).fill = fill
                except Exception as e:
                    print(f"    ОШИБКА при применении row_backgrounds: {type(e).__name__}: {e}")
                    import traceback
                    traceback.print_exc()
                    raise
            
            if 'no_match_formatting' in fmt_info:
                red_font = Font(color="FF0000", bold=True)
                double_red_border = Border(
                    left=Side(border_style='double', color='FF0000'),
                    right=Side(border_style='double', color='FF0000'),
                    top=Side(border_style='double', color='FF0000'),
                    bottom=Side(border_style='double', color='FF0000')
                )
                
                for row_idx, fmt_data in fmt_info['no_match_formatting'].items():
                    excel_row = row_idx + 1
                    for col_idx in range(1, col_count + 1):
                        cell = ws.cell(row=excel_row, column=col_idx)
                        cell.font = red_font
                        cell.border = double_red_border
            
            if 'cell_comments' in fmt_info:
                from openpyxl.comments import Comment
                for (row_idx, col_idx), comment_text in fmt_info['cell_comments'].items():
                    excel_row = row_idx + 1
                    excel_col = col_idx + 1
                    cell = ws.cell(row=excel_row, column=excel_col)
                    cell.comment = Comment(comment_text, "System")
                    cell.comment.width = 200
                    cell.comment.height = 100
        
        if 'cell_formatting' in sheet_data:
            try:
                from openpyxl.styles import Font
                row_offset = 1 if type_rpt in [2, 3] else 0
                col_offset = 1 if type_rpt in [2, 3] else 0
                
                for (row_idx, col_idx), formatting_list in sheet_data['cell_formatting'].items():
                    if formatting_list:
                        excel_row = row_idx + 1 + row_offset
                        excel_col = col_idx + 1 + col_offset
                        cell = ws.cell(row=excel_row, column=excel_col)
                        cell.font = Font(color="FF0000", bold=True)
            except Exception as e:
                print(f"    ОШИБКА при применении cell_formatting: {type(e).__name__}: {e}")
                import traceback
                traceback.print_exc()
                raise
        
        if 'hyperlinks' in sheet_data:
            row_offset = 1 if type_rpt in [2, 3] else 0
            col_offset = 1 if type_rpt in [2, 3] else 0
            
            for hyperlink_info in sheet_data['hyperlinks']:
                excel_row = hyperlink_info['row'] + 1 + row_offset
                excel_col = hyperlink_info['col'] + 1 + col_offset
                address = hyperlink_info['address']
                cell = ws.cell(row=excel_row, column=excel_col)
                cell.hyperlink = address
                cell.style = "Hyperlink"
    except Exception as e:
        print(f"    ОШИБКА в блоке форматирования type_rpt={type_rpt} для листа '{sheet_name}': {type(e).__name__}: {e}")
        print(f"    fmt_info keys: {list(fmt_info.keys()) if 'fmt_info' in locals() else 'N/A'}")
        import traceback
        traceback.print_exc()
        raise


def file_generation(gui_data):
    """
    Функция для генерации файла на основе данных из GUI.
    
    Args:
        gui_data: словарь с данными из GUI интерфейса
    """
    html_report_path = gui_data.get("html_report_path")
    
    if isinstance(html_report_path, str):
        html_path = Path(html_report_path)
    else:
        html_path = html_report_path
    
    file_name = html_path.name
    
    NumUplHtml = file_name[:5]
    
    print(gui_data)
    print(f"NumUplHtml: {NumUplHtml}")
    print()

    ArrTitleZX_ = [
        "БЕ", "Период", "Вид отчета", "Название проверки",
        "Номер дублирующей проверки в смежном модуле",
        "Влияет на закрытие периода ZX", "Влияет на закрытие периода AR",
        "Влияет на закрытие периода AP", "Влияет на закрытие GL"
    ]

    check_file_path = gui_data.get("check_file_path")
    
    if isinstance(check_file_path, Path):
        check_file_str = str(check_file_path)
    else:
        check_file_str = check_file_path
    
    WbCrtEx = load_workbook(check_file_str, data_only=False, read_only=True)
    
    if "Проверки" not in WbCrtEx.sheetnames:
        WbCrtEx.close()
        raise ValueError(f'Лист "Проверки" не найден в файле. Укажите корректный файл.')
    
    ShVnCheck = WbCrtEx["Проверки"]
    
    RowEndShVnCheck = ShVnCheck.max_row
    ColEndShVnCheck = ShVnCheck.max_column
    
    column_headers = [
        "Код проверки",
        "Название проверки",
        "Влияет на закрытие периода ZX",
        "Влияет на закрытие периода AR(320)",
        "Влияет на закрытие периода AP(358)",
        "Влияет на закрытие GL",
        "Номер дублирующей проверки в смежном модуле "
    ]
    
    columns_data = {}
    
    for iter in range(7):
        wrd = column_headers[iter]
        
        found_column = None
        for col in range(1, ColEndShVnCheck + 1):
            cell_value = ShVnCheck.cell(row=1, column=col).value
            if cell_value is not None:
                cell_str = str(cell_value).strip()
                wrd_stripped = wrd.strip()
                if cell_str == wrd_stripped:
                    found_column = col
                    break
        
        if iter == 0 and found_column is not None:
            for row in range(RowEndShVnCheck, 0, -1):
                if ShVnCheck.cell(row=row, column=found_column).value is not None:
                    RowEndShVnCheck = row
                    break
        
        if found_column is None:
            WbCrtEx.close()
            raise ValueError(
                f'На листе "Проверки" не найдена обязательная колонка "{wrd}"! '
                f'Скорректируйте лист и запустите макрос.'
            )
        
        column_values = []
        for row in range(1, RowEndShVnCheck + 1):
            cell_value = ShVnCheck.cell(row=row, column=found_column).value
            column_values.append(cell_value)
        
        columns_data[iter] = {
            'header': wrd,
            'column_number': found_column,
            'values': column_values
        }
    
    print(f"Найдено колонок: {len(columns_data)}")
    print(f"Количество строк данных до фильтрации: {RowEndShVnCheck}")
    
    code_column_num = columns_data[0]['column_number']
    
    rows_to_delete = []
    for iRow in range(RowEndShVnCheck, 1, -1):
        cell = ShVnCheck.cell(row=iRow, column=code_column_num)
        try:
            if cell.font is not None and cell.font.strike:
                rows_to_delete.append(iRow - 1)
        except (AttributeError, TypeError):
            pass
    
    rows_to_delete_sorted = sorted(rows_to_delete, reverse=True)
    for row_idx in rows_to_delete_sorted:
        for col_data in columns_data.values():
            if row_idx < len(col_data['values']):
                del col_data['values'][row_idx]
    
    if rows_to_delete:
        print(f"Удалено строк с зачеркнутым текстом: {len(rows_to_delete)}")
        RowEndShVnCheck = len(columns_data[0]['values'])
        print(f"Количество строк данных после удаления зачеркнутых: {RowEndShVnCheck}")
    
    for iRow in range(1, len(columns_data[0]['values'])):
        if columns_data[0]['values'][iRow] is not None:
            columns_data[0]['values'][iRow] = str(columns_data[0]['values'][iRow]).strip()
    
    print(f"Применен Trim к кодам проверки (начиная со строки 2)")
    
    if WbCrtEx is not None:
        WbCrtEx.close()
        WbCrtEx = None
    
    print(f"Файл проверки закрыт")
    print(f"Итоговое количество строк данных: {len(columns_data[0]['values'])}")
    
    code_to_check_name = {}
    if 0 in columns_data and 1 in columns_data:
        code_values = columns_data[0]['values']
        check_name_values = columns_data[1]['values']
        for row_idx in range(1, min(len(code_values), len(check_name_values))):
            code_value = code_values[row_idx]
            check_name_value = check_name_values[row_idx]
            if code_value is not None and str(code_value).strip():
                code_key = str(code_value).strip()
                code_to_check_name[code_key] = str(check_name_value).strip() if check_name_value else ""
    
    print(f"Создан словарь code_to_check_name: {len(code_to_check_name)} записей")
    
    
    if isinstance(html_path, Path):
        html_file_str = str(html_path)
    else:
        html_file_str = html_path
    
    with open(html_file_str, 'r', encoding='windows-1251') as f:
        html_content = f.read()
    
    soup = BeautifulSoup(html_content, 'html.parser')
    
    ShAllHtml_data = []
    
    body = soup.find('body')
    table_idx = 0
    if body:
        for element in body.children:
            if hasattr(element, 'name'):
                if element.name == 'table':
                    table = element
                    table_idx += 1
                    table_class = table.get('class', [])
                    if isinstance(table_class, list) and table_class:
                        table_class_name = table_class[0]
                    elif isinstance(table_class, str):
                        table_class_name = table_class
                    else:
                        table_class_name = None
                    
                    if table_idx <= 5:
                        print(f"  Таблица {table_idx}: class={table_class}, table_class_name={table_class_name}")
                    
                    rows = table.find_all('tr')
                    for row in rows:
                        cells = row.find_all(['td', 'th'])
                        row_data = []
                        row_spans = []
                        for cell in cells:
                            cell_text = cell.get_text(separator='\n', strip=True)
                            
                            if cell_text:
                                cell_text = cell_text.strip()
                            else:
                                cell_text = ""
                            
                            row_data.append(cell_text)
                            rowspan = int(cell.get('rowspan', 1))
                            row_spans.append(rowspan)
                        if row_data:
                            ShAllHtml_data.append({
                                'data': row_data,
                                'table_class': table_class_name,
                                'row_spans': row_spans
                            })
                elif element.name in ['h1', 'h2', 'h3', 'h4']:
                    h_text = element.get_text(strip=True)
                    if h_text:
                        ShAllHtml_data.append({
                            'data': [h_text],
                            'table_class': None,
                            'row_spans': [1]
                        })
    
    print(f"HTML файл прочитан. Найдено строк: {len(ShAllHtml_data)}")
    
    RowEndHtml = len(ShAllHtml_data)
    ColEndHtml = max(len(row['data']) for row in ShAllHtml_data) if ShAllHtml_data else 0
    
    print(f"Размер HTML данных: {RowEndHtml} строк, {ColEndHtml} колонок")
    
    FndPrd = None
    DateInSbl = None
    
    for tag in soup.find_all(['h1', 'h2', 'h3', 'h4', 'title']):
        text = tag.get_text()
        if text and "за период" in text:
            FndPrd = text.strip()
            print(f"Найдена дата в заголовке HTML: {FndPrd}")
            break
    
    if not FndPrd:
        for row_idx, row_info in enumerate(ShAllHtml_data):
            row = row_info['data']
            for col_idx, cell_value in enumerate(row):
                if cell_value and "за период" in str(cell_value):
                    FndPrd = str(cell_value).strip()
                    print(f"Найдена дата в данных таблицы (строка {row_idx}, колонка {col_idx}): {FndPrd}")
                    break
            if FndPrd:
                break
    
    if FndPrd:
        DateRpt = FndPrd[-8:] if len(FndPrd) >= 8 else FndPrd
        DateRpt = DateRpt.strip()
        
        month_names = {
            'ЯНВ': 1, 'ФЕВ': 2, 'МАР': 3, 'АПР': 4, 'МАЙ': 5, 'ИЮН': 6,
            'ИЮЛ': 7, 'АВГ': 8, 'СЕН': 9, 'ОКТ': 10, 'НОЯ': 11, 'ДЕК': 12
        }
        
        try:
            date_pattern = r'\d{2}\.\d{2}\.\d{4}'
            date_match = re.search(date_pattern, FndPrd)
            if date_match:
                date_str = date_match.group()
                date_obj = datetime.strptime(date_str, "%d.%m.%Y")
                month_num = date_obj.month
                year_num = date_obj.year
            else:
                month_num = None
                year_num = None
                
                parts = re.split(r'[-.]', DateRpt)
                if len(parts) >= 2:
                    month_str = parts[0].strip().upper()
                    year_str = parts[-1].strip()
                    
                    try:
                        month_num = int(month_str)
                    except ValueError:
                        if month_str in month_names:
                            month_num = month_names[month_str]
                    
                    try:
                        year_num = int(year_str)
                    except ValueError:
                        pass
                
                if month_num is None or year_num is None:
                    raise ValueError(f"Не удалось распарсить дату из: {DateRpt}")
            
            if month_num < 10:
                NewMonth = f"0{month_num}"
            else:
                NewMonth = str(month_num)
            
            DateInSbl = f"{NewMonth}.{year_num}"
            
        except (ValueError, AttributeError, IndexError) as e:
            print(f"Ошибка парсинга даты: {e}, исходный текст: {FndPrd}, DateRpt: {DateRpt}")
    
    if DateInSbl:
        print(f"Найдена дата в HTML: {DateInSbl}")
    else:
        print("Дата не найдена в HTML файле")
    
    
    ShReportZx_data = []
    ShReportZx_colors = []
    RowEndShReportZx = 0
    ColEndShReportZx = len(ArrTitleZX_)
    
    sheets_by_code = {}
    
    
    operational_units = []
    
    print("Ищем операционные единицы в данных таблиц...")
    iRow = 0
    while iRow < RowEndHtml:
        CheckRng = False
        NbrOE = None
        StartRowRng = None
        LastRowRng = None
        StartDo = None
        
        if iRow < len(ShAllHtml_data):
            row_info = ShAllHtml_data[iRow]
            row_data = row_info['data']
            if len(row_data) > 0:
                cell_value = str(row_data[0])
            else:
                cell_value = ""
        else:
            cell_value = ""
        



        cell_value_lower = cell_value.lower() if cell_value else ""

        if cell_value and (("операционная единица" in cell_value_lower or "операционная" in cell_value_lower) and ":" in cell_value):

                dot_pos = cell_value.find(".")
                if dot_pos >= 6:
                    start_pos = dot_pos - 6
                    NbrOE = cell_value[start_pos:dot_pos].strip()
                else:
                    NbrOE = cell_value[:dot_pos].strip() if dot_pos > 0 else ""

                StartRowRng = iRow

                StartDo = StartRowRng
                found_system = False

                while StartDo < RowEndHtml:
                    if StartDo < len(ShAllHtml_data):
                        row_info_check = ShAllHtml_data[StartDo]
                        row_data_check = row_info_check['data']
                        if len(row_data_check) > 0:
                            check_cell = str(row_data_check[0])
                            if "SYSTEM" in check_cell:
                                found_system = True
                                break
                    StartDo += 1

                if found_system:
                    check_idx = StartDo - 2
                    if check_idx >= 0 and check_idx < len(ShAllHtml_data):
                        row_info_check2 = ShAllHtml_data[check_idx]
                        row_data_check2 = row_info_check2['data']
                        if len(row_data_check2) > 0:
                            check_cell_value = str(row_data_check2[0]).strip()
                            if check_cell_value == "":
                                LastRowRng = StartDo - 3
                            else:
                                check_next_idx = StartDo - 1
                                if check_next_idx >= 0 and check_next_idx < len(ShAllHtml_data):
                                    next_row_info = ShAllHtml_data[check_next_idx]
                                    next_row_data = next_row_info['data']
                                    if len(next_row_data) > 0:
                                        next_cell_value = str(next_row_data[0]).strip()
                                        if next_cell_value and "SYSTEM" not in next_cell_value:
                                            LastRowRng = StartDo - 1
                                        else:
                                            LastRowRng = StartDo - 2
                                    else:
                                        LastRowRng = StartDo - 2
                                else:
                                    LastRowRng = StartDo - 2
                        else:
                            LastRowRng = StartDo - 3
                    else:
                        LastRowRng = StartDo - 2
                    
                    if NbrOE == "01306":
                        debug_check_idx = StartDo - 2
                        debug_check_val = ""
                        if debug_check_idx >= 0 and debug_check_idx < len(ShAllHtml_data):
                            debug_row_info = ShAllHtml_data[debug_check_idx]
                            debug_row_data = debug_row_info['data']
                            if len(debug_row_data) > 0:
                                debug_check_val = str(debug_row_data[0]).strip()[:50]
                        print(f"  DEBUG 01306 LastRowRng: StartDo={StartDo}, check_idx={check_idx}, check_cell_value='{debug_check_val}', LastRowRng={LastRowRng}")
                        if StartDo - 5 >= 0:
                            print(f"  DEBUG 01306: Последние 5 строк перед SYSTEM (ShAllHtml_data, первая ячейка):")
                            for debug_i in range(max(0, StartDo - 5), min(StartDo, len(ShAllHtml_data))):
                                debug_row_d = ShAllHtml_data[debug_i]['data']
                                debug_first = str(debug_row_d[0])[:50] if debug_row_d and len(debug_row_d) > 0 and debug_row_d[0] else ""
                                print(f"    Строка {debug_i}: '{debug_first}'")
                else:
                    LastRowRng = RowEndHtml - 1

                if LastRowRng is not None and LastRowRng >= StartRowRng:
                    CheckRng = True


        if CheckRng:

                CheckNewSh = False


                ShRng_data = []

                for row_idx in range(StartRowRng, LastRowRng + 1):
                    if row_idx < len(ShAllHtml_data):
                        row_data = []
                        source_row_info = ShAllHtml_data[row_idx]
                        source_row = source_row_info['data']
                        source_table_class = source_row_info['table_class']
                        for col_idx in range(min(ColEndHtml, len(source_row))):
                            cell_value = source_row[col_idx] if col_idx < len(source_row) else ""
                            row_data.append(cell_value)
                        source_row_spans = source_row_info.get('row_spans', [1] * len(row_data))
                        ShRng_data.append({
                            'data': row_data,
                            'table_class': source_table_class,
                            'row_spans': source_row_spans[:len(row_data)]
                        })

                RowEndShRng = len(ShRng_data)
                ColEndShRng = max(len(row['data']) for row in ShRng_data) if ShRng_data else 0

                operational_units.append({
                'NbrOE': NbrOE,
                'StartRowRng': StartRowRng,
                'LastRowRng': LastRowRng,
                'CheckNewSh': CheckNewSh,
                'ShRng_data': ShRng_data,
                'RowEndShRng': RowEndShRng,
                'ColEndShRng': ColEndShRng
                })

                print(f"Найдена операционная единица: {NbrOE}, строки {StartRowRng}-{LastRowRng} (включительно)")
                print(f"  Размер диапазона: {RowEndShRng} строк, {ColEndShRng} колонок")
                if NbrOE == "01306":
                    print(f"  DEBUG 01306: StartRowRng={StartRowRng}, LastRowRng={LastRowRng}, RowEndShRng={RowEndShRng}, len(ShRng_data)={len(ShRng_data)}")
                    if len(ShRng_data) > 115:
                        print(f"  DEBUG 01306: Последние 5 строк ShRng_data (первая ячейка):")
                        for debug_i in range(max(0, len(ShRng_data) - 5), len(ShRng_data)):
                            debug_row_d = ShRng_data[debug_i]['data']
                            debug_first = str(debug_row_d[0])[:50] if debug_row_d and len(debug_row_d) > 0 and debug_row_d[0] else ""
                            print(f"    Строка {debug_i}: '{debug_first}'")

                iRng = 0
                while iRng < RowEndShRng:
                    ZXNumErr = iRng
                    ZXErr = False
                    ZXWarn = False
                    ZXOK = False
                    
                    if iRng < len(ShRng_data):
                        row_info_rng = ShRng_data[iRng]
                        row_data_rng = row_info_rng['data']
                        table_class_rng = row_info_rng['table_class']
                        
                        if len(row_data_rng) > 0:
                            cell_value = str(row_data_rng[0])
                            
                            if cell_value.startswith("ZX_"):
                                
                                print(f"  Найдена запись ZX_: {cell_value}, table_class: {table_class_rng}")
                                
                                if table_class_rng == "error":
                                    ZXErr = True
                                elif table_class_rng == "warning":
                                    ZXWarn = True
                                elif table_class_rng == "success":
                                    ZXOK = True
                                else:
                                    print(f"    Предупреждение: неизвестный table_class '{table_class_rng}' для {cell_value}, запись в ShReportZx_ не будет выполнена")
                                    iRng += 1
                                    continue
                                

                                sheet_name = cell_value
                                ShCrt = None

                                tab_color_to_set = None
                                if ZXErr:
                                    tab_color_to_set = (255, 200, 200)
                                elif ZXWarn:
                                    tab_color_to_set = (255, 255, 170)

                                if sheet_name not in sheets_by_code:
                                    ShCrt = {
                                        'name': sheet_name,
                                        'data': [],
                                        'tab_color': tab_color_to_set,
                                        'row_count': 0
                                    }

                                    sheets_by_code[sheet_name] = ShCrt

                                    print(f"  Создан новый лист: {sheet_name}, цвет ярлычка: {ShCrt['tab_color']}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")
                                else:
                                    ShCrt = sheets_by_code[sheet_name]
                                    if ShCrt.get('tab_color') is None and tab_color_to_set is not None:
                                        ShCrt['tab_color'] = tab_color_to_set
                                        print(f"  Обновлен цвет ярлычка существующего листа: {sheet_name}, цвет: {ShCrt['tab_color']}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")
                                    print(f"  Используется существующий лист: {sheet_name}, текущий цвет: {ShCrt.get('tab_color')}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")

                                
                                StartTblErr = None
                                EndTblErr = None
                                ColEndTbl = None
                                CheckFontRedPrt = False
                                CheckFontRedWhl = False
                                CheckShtrCod = False
                                ArrStrTbl = []
                                ArrRedSvet = []
                                ArrShtrCod = []
                                iArrSvt = 0
                                iArrShtrCod = 0
                                
                                if ZXErr or ZXWarn or ZXOK:
                                    new_row = [""] * ColEndShReportZx

                                    new_row[0] = NbrOE
                                    new_row[1] = DateInSbl
                                    new_row[2] = cell_value

                                    ShReportZx_data.append(new_row)

                                    cell_color = None
                                    if ZXErr:
                                        cell_color = (255, 200, 200)
                                    elif ZXWarn:
                                        cell_color = (248, 245, 135)
                                    elif ZXOK:
                                        cell_color = (198, 224, 180)

                                    ShReportZx_colors.append(cell_color)

                                    RowEndShReportZx = len(ShReportZx_data)

                                    if 'rows_info' not in operational_units[-1]:
                                        operational_units[-1]['rows_info'] = []

                                    operational_units[-1]['rows_info'].append({
                                        'row_index': iRng,
                                        'cell_value': cell_value,
                                        'ZXErr': ZXErr,
                                        'ZXWarn': ZXWarn,
                                        'ZXOK': ZXOK,
                                        'ZXNumErr': ZXNumErr,
                                        'report_row_index': RowEndShReportZx - 1,
                                        'StartTblErr': StartTblErr,
                                        'EndTblErr': EndTblErr,
                                        'ColEndTbl': ColEndTbl,
                                        'CheckFontRedPrt': CheckFontRedPrt,
                                        'CheckFontRedWhl': CheckFontRedWhl,
                                        'CheckShtrCod': CheckShtrCod,
                                        'ArrStrTbl': ArrStrTbl,
                                        'ArrRedSvet': ArrRedSvet,
                                        'ArrShtrCod': ArrShtrCod,
                                        'iArrSvt': iArrSvt,
                                        'iArrShtrCod': iArrShtrCod,
                                        'sheet': ShCrt
                                    })


                                if ZXErr or ZXWarn:
                                    StartTblErr = iRng + 1

                                    MvgDo = StartTblErr
                                    found_next_zx = False

                                    while MvgDo < RowEndShRng:
                                        if MvgDo < len(ShRng_data):
                                            row_info_check = ShRng_data[MvgDo]
                                            row_data_check = row_info_check['data']
                                            if len(row_data_check) > 0:
                                                check_cell_value = str(row_data_check[0])
                                                if check_cell_value.startswith("ZX_"):
                                                    found_next_zx = True
                                                    break
                                        MvgDo += 1

                                    if not found_next_zx or MvgDo >= RowEndShRng:
                                        EndTblErr = RowEndShRng - 1
                                    else:
                                        EndTblErr = MvgDo - 3
                                        if EndTblErr < StartTblErr:
                                            EndTblErr = StartTblErr
                                        if EndTblErr < 0:
                                            EndTblErr = StartTblErr

                                        for check_row in range(EndTblErr + 1, MvgDo):
                                            if check_row < len(ShRng_data):
                                                check_row_info = ShRng_data[check_row]
                                                check_row_data = check_row_info['data']
                                                if len(check_row_data) > 0:
                                                    has_data = False
                                                    first_cell = str(check_row_data[0]).strip() if check_row_data[0] else ""
                                                    
                                                    if first_cell and not first_cell.startswith("ZX_"):
                                                        has_data = True
                                                    else:
                                                        for col_idx in range(1, len(check_row_data)):
                                                            cell_val = str(check_row_data[col_idx]).strip() if check_row_data[col_idx] else ""
                                                            if cell_val:
                                                                has_data = True
                                                                break
                                                    
                                                    if has_data and not first_cell.startswith("ZX_"):
                                                        EndTblErr = check_row

                                        if EndTblErr >= MvgDo:
                                            EndTblErr = MvgDo - 1

                                    print(f"    DEBUG: StartTblErr={StartTblErr}, MvgDo={MvgDo}, RowEndShRng={RowEndShRng}, EndTblErr={EndTblErr}, len(ShRng_data)={len(ShRng_data)}")
                                    if EndTblErr + 1 < len(ShRng_data):
                                        debug_next_row = ShRng_data[EndTblErr + 1]
                                        debug_next_data = debug_next_row['data']
                                        if len(debug_next_data) > 0:
                                            debug_next_first = str(debug_next_data[0])[:50] if debug_next_data[0] else ""
                                            print(f"    DEBUG: Строка {EndTblErr + 1} (после EndTblErr): первая ячейка='{debug_next_first}'")
                                    if len(ShRng_data) > 0:
                                        print(f"    DEBUG: Последние 3 строки ShRng_data:")
                                        for debug_idx in range(max(0, len(ShRng_data) - 3), len(ShRng_data)):
                                            debug_row_info = ShRng_data[debug_idx]
                                            debug_row_data = debug_row_info['data']
                                            if len(debug_row_data) > 0:
                                                debug_first = str(debug_row_data[0])[:50] if debug_row_data[0] else ""
                                                print(f"    DEBUG:   Строка {debug_idx}: первая ячейка='{debug_first}'")
                                    if EndTblErr + 1 < len(ShRng_data) and EndTblErr + 1 < MvgDo:
                                        for debug_row in range(EndTblErr + 1, min(EndTblErr + 3, MvgDo, len(ShRng_data))):
                                            debug_row_info = ShRng_data[debug_row]
                                            debug_row_data = debug_row_info['data']
                                            if len(debug_row_data) > 0:
                                                debug_first_cell = str(debug_row_data[0])[:50] if debug_row_data[0] else ""
                                                print(f"    DEBUG: Строка {debug_row} (после EndTblErr): первая ячейка='{debug_first_cell}'")

                                    if StartTblErr < len(ShRng_data):
                                        row_info_tbl = ShRng_data[StartTblErr]
                                        row_data_tbl = row_info_tbl['data']
                                        ColEndTbl = 0
                                        for col_idx in range(len(row_data_tbl) - 1, -1, -1):
                                            if row_data_tbl[col_idx] and str(row_data_tbl[col_idx]).strip():
                                                ColEndTbl = col_idx + 1
                                                break

                                    print(f"  Найдена таблица с ошибкой/предупреждением: строки {StartTblErr}-{EndTblErr}, колонок: {ColEndTbl}")

                                    CheckFontRedPrt = False
                                    CheckFontRedWhl = False
                                    CheckShtrCod = False

                                    if cell_value in ["ZX_0069", "ZX_0017.О", "ZX_0076", "ZX_0073"]:

                                        if cell_value != "ZX_0073":
                                            source_start_row = StartRowRng + iRng
                                            source_end_row = StartRowRng + EndTblErr

                                            for row_idx in range(iRng, min(EndTblErr + 1, len(ShRng_data))):
                                                source_row_idx = StartRowRng + row_idx
                                                if source_row_idx < len(ShAllHtml_data):
                                                    source_row_info = ShAllHtml_data[source_row_idx]
                                                    if row_idx < len(ShRng_data):
                                                        ShRng_data[row_idx] = {
                                                            'data': source_row_info['data'].copy(),
                                                            'table_class': source_row_info['table_class']
                                                        }

                                        if cell_value == "ZX_0073":
                                            source_header_row = StartRowRng + iRng + 1

                                            if source_header_row < len(ShAllHtml_data):
                                                header_row_info = ShAllHtml_data[source_header_row]
                                                header_row_data = header_row_info['data']

                                                for jRd in range(1, ColEndTbl + 1):
                                                    col_idx = jRd - 1

                                                    if col_idx < len(header_row_data):
                                                        header_value = str(header_row_data[col_idx]).strip()

                                                        if header_value in ["Категория", "Контекст", "Тип книги"]:

                                                            target_start_row = iRng + 1
                                                            source_start_row = StartRowRng + iRng + 1

                                                            for row_offset in range(EndTblErr - iRng):
                                                                source_row_idx = source_start_row + row_offset
                                                                target_row_idx = target_start_row + row_offset

                                                                if (source_row_idx < len(ShAllHtml_data) and 
                                                                    target_row_idx < len(ShRng_data) and
                                                                    col_idx < len(ShAllHtml_data[source_row_idx]['data'])):

                                                                    source_value = ShAllHtml_data[source_row_idx]['data'][col_idx]

                                                                    if col_idx < len(ShRng_data[target_row_idx]['data']):
                                                                        ShRng_data[target_row_idx]['data'][col_idx] = source_value

                                        if cell_value in ["ZX_0069", "ZX_0017.О"]:
                                            CheckFontRedPrt = True
                                        if cell_value == "ZX_0073":
                                            CheckFontRedWhl = True
                                        if cell_value == "ZX_0076":
                                            CheckShtrCod = True

                                        print(f"  Обработан специальный код проверки: {cell_value}, флаги: CheckFontRedPrt={CheckFontRedPrt}, CheckFontRedWhl={CheckFontRedWhl}, CheckShtrCod={CheckShtrCod}")

                                    ArrStrTbl = None
                                    ArrRedSvet = None
                                    ArrShtrCod = None
                                    iArrSvt = None
                                    iArrShtrCod = None

                                    if StartTblErr is not None and EndTblErr is not None and ColEndTbl is not None:

                                        EndArrStrTbl = EndTblErr - StartTblErr + 1

                                    ArrStrTbl = []
                                    for row_idx in range(EndArrStrTbl):
                                        ArrStrTbl.append([""] * (ColEndTbl + 4))

                                    if CheckFontRedPrt or CheckFontRedWhl or CheckShtrCod:
                                        if CheckFontRedPrt or CheckFontRedWhl:
                                            RowArrRedSvet = (EndTblErr - StartTblErr + 1) * ColEndTbl
                                            ArrRedSvet = []
                                            for row_idx in range(RowArrRedSvet):
                                                ArrRedSvet.append([""] * 5)
                                            iArrSvt = 0

                                        if CheckShtrCod:
                                            RowArrShtrCod = (EndTblErr - StartTblErr + 1) * ColEndTbl
                                            ArrShtrCod = []
                                            for row_idx in range(RowArrShtrCod):
                                                ArrShtrCod.append([""] * 4)
                                            iArrShtrCod = 0

                                    print(f"  Инициализированы массивы: ArrStrTbl({EndArrStrTbl}x{ColEndTbl + 4})", end="")
                                    print(f" (StartTblErr={StartTblErr}, EndTblErr={EndTblErr})", end="")
                                    if ArrRedSvet:
                                        print(f", ArrRedSvet({RowArrRedSvet}x5)", end="")
                                    if ArrShtrCod:
                                        print(f", ArrShtrCod({RowArrShtrCod}x4)", end="")
                                    print()

                                    iArrStrTbl = 0

                                    for i in range(StartTblErr, EndTblErr + 1):
                                        CheckBrd = False

                                        if iArrStrTbl == 0:
                                            if ZXErr:
                                                ArrStrTbl[iArrStrTbl][0] = "Вид ошибки"
                                                ArrStrTbl[iArrStrTbl][1] = "Название проверки"
                                                ArrStrTbl[iArrStrTbl][2] = "Период выверочного отчета"
                                                ArrStrTbl[iArrStrTbl][3] = "Операционная единица"

                                            if ZXWarn:
                                                ArrStrTbl[iArrStrTbl][0] = "Вид предупреждения"
                                                ArrStrTbl[iArrStrTbl][1] = "Название проверки"
                                                ArrStrTbl[iArrStrTbl][2] = "Период выверочного отчета"
                                                ArrStrTbl[iArrStrTbl][3] = "Операционная единица"

                                        if iArrStrTbl > 0:

                                            if iRng >= 0 and iRng < len(ShRng_data):
                                                iRng_row_info = ShRng_data[iRng]
                                                iRng_row_data = iRng_row_info['data']
                                                if len(iRng_row_data) > 0:
                                                    ArrStrTbl[iArrStrTbl][0] = str(iRng_row_data[0]) if iRng_row_data[0] else ""

                                            check_name = "-"
                                            if iRng >= 0 and iRng < len(ShRng_data):
                                                iRng_row_info = ShRng_data[iRng]
                                                iRng_row_data = iRng_row_info['data']
                                                if len(iRng_row_data) > 1:
                                                    check_name = str(iRng_row_data[1]).strip() if iRng_row_data[1] else "-"
                                                elif len(iRng_row_data) > 0:
                                                    check_name = "-"
                                            ArrStrTbl[iArrStrTbl][1] = check_name

                                            ArrStrTbl[iArrStrTbl][2] = str(DateInSbl) if DateInSbl else ""

                                            ArrStrTbl[iArrStrTbl][3] = str(NbrOE) if NbrOE else ""


                                        CheckBrd = False
                                        CntBrd = 1

                                        if i < len(ShRng_data):
                                            row_info_check = ShRng_data[i]
                                            row_spans_check = row_info_check.get('row_spans', [])

                                            for jBrd in range(1, min(ColEndTbl + 1, len(row_spans_check) + 1)):
                                                col_idx_brd = jBrd - 1
                                                if col_idx_brd < len(row_spans_check):
                                                    if row_spans_check[col_idx_brd] > 1:
                                                        CheckBrd = True
                                                        break

                                        if CheckBrd:
                                            CntBrd = i
                                            while CntBrd <= EndTblErr:
                                                if CntBrd < len(ShRng_data):
                                                    row_info_cnt = ShRng_data[CntBrd]
                                                    row_spans_cnt = row_info_cnt.get('row_spans', [])
                                                    if len(row_spans_cnt) > 0 and row_spans_cnt[0] > 1:
                                                        CntBrd += 1
                                                    else:
                                                        break
                                                else:
                                                    break
                                            if CntBrd > EndTblErr:
                                                CntBrd = EndTblErr

                                        supplier_col_idx_in_table = None
                                        if StartTblErr is not None and StartTblErr < len(ShRng_data):
                                            header_row_info = ShRng_data[StartTblErr]
                                            header_row_data = header_row_info.get('data', [])
                                            for check_col_idx in range(len(header_row_data)):
                                                header_value = str(header_row_data[check_col_idx]).strip() if header_row_data[check_col_idx] else ""
                                                if "Поставщик" in header_value or header_value == "Поставщик":
                                                    supplier_col_idx_in_table = check_col_idx
                                                    break

                                        for j in range(1, ColEndTbl + 1):
                                            col_idx = j - 1
                                            arr_col_idx = 4 + j - 1

                                            if i < len(ShRng_data):
                                                row_info_j = ShRng_data[i]
                                                row_data_j = row_info_j['data']
                                                row_spans_j = row_info_j.get('row_spans', [])

                                                has_medium_border = False

                                                if has_medium_border and col_idx < len(row_data_j):
                                                    ArrStrTbl[iArrStrTbl][arr_col_idx] = str(row_data_j[col_idx]) if row_data_j[col_idx] else ""

                                                has_no_bottom_border = False
                                                if col_idx < len(row_spans_j):
                                                    has_no_bottom_border = row_spans_j[col_idx] > 1

                                                if has_no_bottom_border and CntBrd >= i and CheckBrd:
                                                    
                                                    FullStr = ""
                                                    for SbStr in range(i, min(CntBrd + 1, len(ShRng_data))):
                                                        if SbStr < len(ShRng_data):
                                                            row_info_sb = ShRng_data[SbStr]
                                                            row_data_sb = row_info_sb.get('data', [])
                                                            if col_idx < len(row_data_sb) and row_data_sb[col_idx]:
                                                                cell_value_sb = str(row_data_sb[col_idx]).strip()
                                                                if cell_value_sb:
                                                                    if FullStr == "":
                                                                        FullStr = cell_value_sb
                                                                    else:
                                                                        FullStr = FullStr + "\n" + cell_value_sb
                                                    
                                                    if FullStr:
                                                        ArrStrTbl[iArrStrTbl][arr_col_idx] = FullStr
                                                elif not has_medium_border and col_idx < len(row_data_j):
                                                    cell_value = str(row_data_j[col_idx]) if row_data_j[col_idx] else ""

                                                    if cell_value and col_idx == supplier_col_idx_in_table:
                                                        cell_value_stripped = cell_value.strip()
                                                        try:
                                                            int_value = int(cell_value_stripped)
                                                            if 8 <= len(cell_value_stripped) <= 12:
                                                                cell_value = ""
                                                        except (ValueError, AttributeError):
                                                            pass

                                                    if cell_value:
                                                        ArrStrTbl[iArrStrTbl][arr_col_idx] = cell_value

                                        iArrStrTbl += 1

                                        if CheckBrd:
                                            i = CntBrd
                                        else:
                                            i += 1

                                    print(f"  Заполнен массив ArrStrTbl: {iArrStrTbl} строк")


                                    numeric_columns = set()

                                    if ArrStrTbl and len(ArrStrTbl) > 0:
                                        header_row = ArrStrTbl[0]

                                        def matches_pattern(text, pattern):
                                            """Проверяет, соответствует ли текст паттерну (аналог Like в VBA)"""
                                            text = str(text)
                                            pattern = str(pattern)

                                            if pattern == text:
                                                return True

                                            if pattern.startswith("*") and pattern.endswith("*"):
                                                return pattern[1:-1] in text

                                            if pattern.endswith("*"):
                                                return text.startswith(pattern[:-1])

                                            if pattern.startswith("*"):
                                                return text.endswith(pattern[1:])

                                            return False

                                        for j in range(len(header_row)):
                                            header_value = str(header_row[j]) if header_row[j] else ""

                                            is_numeric = False

                                            if (matches_pattern(header_value, "Сумма*") and 
                                                header_value != "Сумма налога рубли" and 
                                                header_value != "Сумма базы рубли"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "*Итог по ГК, руб.*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "*всего по СФ"):
                                                is_numeric = True
                                            elif header_value == "Расхождение":
                                                is_numeric = True
                                            elif matches_pattern(header_value, "*Налоговая база, рубли*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "*Налог, рубли*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "Всего по СФ*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "(База+НДС)*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "*сальдо*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "Оборот*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "Расхождение Оборота*"):
                                                is_numeric = True
                                            elif (matches_pattern(header_value, "Сальдо*") and 
                                                  header_value != "Сальдо в рублях\nДт\nКт"):
                                                is_numeric = True
                                            elif header_value == "Расхождение (Вал)":
                                                is_numeric = True
                                            elif header_value == "Расхождение (Руб)":
                                                is_numeric = True
                                            elif matches_pattern(header_value, "Всего без НДС*"):
                                                is_numeric = True
                                            elif matches_pattern(header_value, "Всего НДС*"):
                                                is_numeric = True

                                            if is_numeric:
                                                numeric_columns.add(j)

                                    ShCrt['numeric_columns'] = numeric_columns

                                    is_new_sheet = (ShCrt['row_count'] == 0)
                                    RowEndCrt = ShCrt['row_count']

                                    print(f"  Заполнен массив ArrStrTbl: {len(ArrStrTbl)} строк")

                                    if 'row_colors' not in ShCrt:
                                        ShCrt['row_colors'] = []

                                    supplier_column_idx = None
                                    if ArrStrTbl and len(ArrStrTbl) > 0:
                                        header_row = ArrStrTbl[0]
                                        for j in range(len(header_row)):
                                            header_value = str(header_row[j]).strip() if header_row[j] else ""
                                            if "Поставщик" in header_value or header_value == "Поставщик":
                                                supplier_column_idx = j
                                                break

                                    if ArrStrTbl:
                                        for i_arr in range(len(ArrStrTbl)):
                                            row_arr = ArrStrTbl[i_arr]

                                            if i_arr > 0 and supplier_column_idx is not None:
                                                supplier_value = None
                                                if supplier_column_idx < len(row_arr):
                                                    supplier_value = row_arr[supplier_column_idx]

                                                should_skip_row = False
                                                if supplier_value is not None and str(supplier_value).strip():
                                                    supplier_str = str(supplier_value).strip()
                                                    try:
                                                        int_value = int(supplier_str)
                                                        if 8 <= len(supplier_str) <= 12:
                                                            should_skip_row = True
                                                    except (ValueError, AttributeError):
                                                        pass
                                                else:
                                                    should_skip_row = True

                                                if should_skip_row:
                                                    continue

                                            row_color = None
                                            if i_arr > 0:
                                                if ZXErr:
                                                    row_color = (255, 200, 200)
                                                elif ZXWarn:
                                                    row_color = (255, 255, 170)
                                                elif ZXOK:
                                                    row_color = (198, 224, 180)

                                            if i_arr > 0 and row_color:
                                                while len(ShCrt['row_colors']) < i_arr:
                                                    ShCrt['row_colors'].append(None)
                                                ShCrt['row_colors'].append(row_color)

                                            sheet_row = []

                                            has_non_empty_cell = False

                                            for j_arr in range(len(row_arr)):
                                                cell_value_arr = row_arr[j_arr] if j_arr < len(row_arr) else None

                                                if cell_value_arr is None:
                                                    cell_value_arr = ""
                                                elif not str(cell_value_arr).strip():
                                                    cell_value_arr = ""

                                                if j_arr in numeric_columns:
                                                    if i_arr == 0:
                                                        sheet_row.append(cell_value_arr)
                                                    elif cell_value_arr and str(cell_value_arr).strip():
                                                        try:
                                                            num_str = str(cell_value_arr).strip().replace(" ", "").replace(",", ".")
                                                            num_value = float(num_str)
                                                            sheet_row.append(num_value)
                                                            has_non_empty_cell = True
                                                        except (ValueError, AttributeError):
                                                            sheet_row.append(cell_value_arr)
                                                            if cell_value_arr:
                                                                has_non_empty_cell = True
                                                    else:
                                                        sheet_row.append("")
                                                else:
                                                    sheet_row.append(cell_value_arr)
                                                    if cell_value_arr and str(cell_value_arr).strip():
                                                        has_non_empty_cell = True

                                            if is_new_sheet:
                                                if i_arr == 0 or has_non_empty_cell:
                                                    ShCrt['data'].append(sheet_row)
                                            else:
                                                if i_arr > 0:
                                                    if has_non_empty_cell:
                                                        ShCrt['data'].append(sheet_row)

                                        ShCrt['row_count'] = len(ShCrt['data'])

                                        print(f"  Записано данных в лист {sheet_name}: {ShCrt['row_count']} строк (новый лист: {is_new_sheet})")


                                        if 'cell_formatting' not in ShCrt:
                                            ShCrt['cell_formatting'] = {}

                                        if (CheckFontRedPrt or CheckFontRedWhl) and ArrRedSvet and iArrSvt and iArrSvt > 0:

                                            for i_arr_red in range(iArrSvt):
                                                if i_arr_red < len(ArrRedSvet):
                                                    red_row_info = ArrRedSvet[i_arr_red]


                                                    arr_str_tbl_row = red_row_info[0] if len(red_row_info) > 0 else None
                                                    arr_col = red_row_info[1] if len(red_row_info) > 1 else None
                                                    cell_text = red_row_info[2] if len(red_row_info) > 2 else ""
                                                    start_pos = red_row_info[3] if len(red_row_info) > 3 else None
                                                    end_pos = red_row_info[4] if len(red_row_info) > 4 else None

                                                    if arr_str_tbl_row is not None and arr_col is not None and start_pos is not None and end_pos is not None:
                                                        if is_new_sheet:
                                                            sheet_row_num = arr_str_tbl_row
                                                        else:
                                                            sheet_row_num = RowEndCrt + arr_str_tbl_row

                                                        if sheet_row_num < len(ShCrt['data']) and arr_col < len(ShCrt['data'][sheet_row_num]):
                                                            cell_value_from_sheet = ShCrt['data'][sheet_row_num][arr_col]
                                                            cell_value_str = str(cell_value_from_sheet) if cell_value_from_sheet else ""

                                                            txt_red_parts = cell_value_str.split("\n")

                                                            for txt_part in txt_red_parts:
                                                                if txt_part == cell_text:
                                                                    text_pos = cell_value_str.find(cell_text)

                                                                    if text_pos >= 0:

                                                                        if text_pos == 0:
                                                                            format_start = start_pos - 1
                                                                        else:
                                                                            format_start = text_pos + start_pos - 1

                                                                        format_length = end_pos - start_pos + 1

                                                                        cell_key = (sheet_row_num, arr_col)
                                                                        if cell_key not in ShCrt['cell_formatting']:
                                                                            ShCrt['cell_formatting'][cell_key] = []

                                                                        ShCrt['cell_formatting'][cell_key].append({
                                                                            'start': format_start,
                                                                            'length': format_length,
                                                                            'color': (255, 0, 0),
                                                                            'bold': True
                                                                        })

                                                                        print(f"    Добавлено форматирование красного шрифта: строка {sheet_row_num}, колонка {arr_col}, позиции {format_start}-{format_start + format_length - 1}")

                                        print(f"  Обработано форматирование красного шрифта для листа {sheet_name}")


                                        if 'hyperlinks' not in ShCrt:
                                            ShCrt['hyperlinks'] = []

                                        if CheckShtrCod and ArrShtrCod and iArrShtrCod and iArrShtrCod > 0:

                                            for i_arr_hyperlink in range(iArrShtrCod):
                                                if i_arr_hyperlink < len(ArrShtrCod):
                                                    hyperlink_info = ArrShtrCod[i_arr_hyperlink]


                                                    arr_str_tbl_row_hl = hyperlink_info[0] if len(hyperlink_info) > 0 else None
                                                    arr_col_hl = hyperlink_info[1] if len(hyperlink_info) > 1 else None
                                                    hyperlink_text = hyperlink_info[2] if len(hyperlink_info) > 2 else ""
                                                    hyperlink_address = hyperlink_info[3] if len(hyperlink_info) > 3 else ""

                                                    if arr_str_tbl_row_hl is not None and arr_col_hl is not None and hyperlink_address:
                                                        if is_new_sheet:
                                                            sheet_row_num_hl = arr_str_tbl_row_hl
                                                        else:
                                                            sheet_row_num_hl = RowEndCrt + arr_str_tbl_row_hl

                                                        display_text = hyperlink_text
                                                        if sheet_row_num_hl < len(ShCrt['data']) and arr_col_hl < len(ShCrt['data'][sheet_row_num_hl]):
                                                            cell_value_hl = ShCrt['data'][sheet_row_num_hl][arr_col_hl]
                                                            if cell_value_hl:
                                                                display_text = str(cell_value_hl)

                                                        ShCrt['hyperlinks'].append({
                                                            'row': sheet_row_num_hl,
                                                            'col': arr_col_hl,
                                                            'address': hyperlink_address,
                                                            'text': display_text
                                                        })

                                                        print(f"    Добавлена гиперссылка: строка {sheet_row_num_hl}, колонка {arr_col_hl}, адрес: {hyperlink_address}")

                                        print(f"  Обработано гиперссылок для листа {sheet_name}: {len(ShCrt['hyperlinks'])}")


                                        if StartTblErr is not None and EndTblErr is not None:
                                            iRng = EndTblErr
                                            print(f"  Переход на конец таблицы ошибки: iRng = {EndTblErr}")
                                        else:
                                            iRng += 1
                                else:
                                    iRng += 1

                            else:
                                iRng += 1

                else:
                    iRng += 1

                print(f"  Завершена обработка диапазона операционной единицы {NbrOE}, данные скопированы в листы")

                if StartDo is not None:
                    iRow = StartDo
                    print(f"  Продолжаем поиск операционных единиц с позиции iRow = {StartDo}")
                else:
                    iRow += 1
        else:
            iRow += 1

    
    for op_unit_idx, op_unit in enumerate(operational_units):
        if 'ShRng_data' in op_unit:
            print(f"Операционная единица {op_unit['NbrOE']} уже обработана в основном цикле")
            continue
        
        NbrOE = op_unit['NbrOE']
        StartRowRng = op_unit['StartRowRng']
        LastRowRng = op_unit['LastRowRng']
        
        print(f"\nОбработка операционной единицы {NbrOE} (найдена в заголовке HTML)")
        print(f"  Диапазон: строки {StartRowRng} - {LastRowRng}")
        
        ShRng_data = []
        
        for row_idx in range(StartRowRng, LastRowRng + 1):
            if row_idx < len(ShAllHtml_data):
                source_row_info = ShAllHtml_data[row_idx]
                source_row = source_row_info['data']
                source_table_class = source_row_info['table_class']
                row_data = []
                for col_idx in range(min(ColEndHtml, len(source_row))):
                    cell_value = source_row[col_idx] if col_idx < len(source_row) else ""
                    row_data.append(cell_value)
                source_row_spans = source_row_info.get('row_spans', [1] * len(row_data))
                ShRng_data.append({
                    'data': row_data,
                    'table_class': source_table_class,
                    'row_spans': source_row_spans[:len(row_data)]
                })
        
        RowEndShRng = len(ShRng_data)
        ColEndShRng = max(len(row['data']) for row in ShRng_data) if ShRng_data else 0
        
        print(f"  Создан диапазон ShRng_data: {RowEndShRng} строк, {ColEndShRng} колонок")
        
        CheckNewSh = False
        
        iRng = 0
        while iRng < RowEndShRng:
            ZXNumErr = iRng
            ZXErr = False
            ZXWarn = False
            ZXOK = False
            
            if iRng < len(ShRng_data):
                row_info_rng = ShRng_data[iRng]
                row_data_rng = row_info_rng['data']
                table_class_rng = row_info_rng['table_class']
                
                if len(row_data_rng) > 0:
                    cell_value = str(row_data_rng[0])
                    
                    if cell_value.startswith("ZX_"):
                        print(f"  Найдена запись ZX_ (вторичный цикл): {cell_value}, table_class: {table_class_rng}")
                        
                        if table_class_rng == "error":
                            ZXErr = True
                        elif table_class_rng == "warning":
                            ZXWarn = True
                        elif table_class_rng == "success":
                            ZXOK = True
                        else:
                            print(f"    Предупреждение: неизвестный table_class '{table_class_rng}' для {cell_value}, запись в ShReportZx_ не будет выполнена")
                            iRng += 1
                            continue
                        
                        sheet_name = cell_value
                        ShCrt = None
                        
                        tab_color_to_set = None
                        if ZXErr:
                            tab_color_to_set = (255, 200, 200)
                        elif ZXWarn:
                            tab_color_to_set = (255, 255, 170)
                        
                        if sheet_name not in sheets_by_code:
                            ShCrt = {
                                'name': sheet_name,
                                'data': [],
                                'tab_color': tab_color_to_set,
                                'row_count': 0
                            }
                            
                            sheets_by_code[sheet_name] = ShCrt
                            
                            print(f"  Создан новый лист: {sheet_name}, цвет ярлычка: {ShCrt['tab_color']}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")
                        else:
                            ShCrt = sheets_by_code[sheet_name]
                            if ShCrt.get('tab_color') is None and tab_color_to_set is not None:
                                ShCrt['tab_color'] = tab_color_to_set
                                print(f"  Обновлен цвет ярлычка существующего листа: {sheet_name}, цвет: {ShCrt['tab_color']}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")
                            print(f"  Используется существующий лист: {sheet_name}, текущий цвет: {ShCrt.get('tab_color')}, ZXErr: {ZXErr}, ZXWarn: {ZXWarn}, table_class: {table_class_rng}")
                        
                        StartTblErr = None
                        EndTblErr = None
                        ColEndTbl = None
                        
                        if ZXErr or ZXWarn:
                            StartTblErr = iRng + 1
                            
                            MvgDo = StartTblErr
                            found_next_zx = False
                            
                            while MvgDo < RowEndShRng:
                                if MvgDo < len(ShRng_data):
                                    row_info_check = ShRng_data[MvgDo]
                                    row_data_check = row_info_check['data']
                                    if len(row_data_check) > 0:
                                        check_cell_value = str(row_data_check[0])
                                        if check_cell_value.startswith("ZX_"):
                                            found_next_zx = True
                                            break
                                MvgDo += 1
                            
                            if not found_next_zx or MvgDo >= RowEndShRng:
                                EndTblErr = RowEndShRng - 1
                            else:
                                EndTblErr = MvgDo - 3
                                if EndTblErr < StartTblErr:
                                    EndTblErr = StartTblErr
                                
                                for check_row in range(EndTblErr + 1, MvgDo):
                                    if check_row < len(ShRng_data):
                                        check_row_info = ShRng_data[check_row]
                                        check_row_data = check_row_info['data']
                                        if len(check_row_data) > 0:
                                            has_data = False
                                            first_cell = str(check_row_data[0]).strip() if check_row_data[0] else ""
                                            
                                            if first_cell and not first_cell.startswith("ZX_"):
                                                has_data = True
                                            else:
                                                for col_idx in range(1, len(check_row_data)):
                                                    cell_val = str(check_row_data[col_idx]).strip() if check_row_data[col_idx] else ""
                                                    if cell_val:
                                                        has_data = True
                                                        break
                                            
                                            if has_data and not first_cell.startswith("ZX_"):
                                                EndTblErr = check_row
                                
                                if EndTblErr >= MvgDo:
                                    EndTblErr = MvgDo - 1
                            
                            print(f"    DEBUG: StartTblErr={StartTblErr}, MvgDo={MvgDo}, RowEndShRng={RowEndShRng}, EndTblErr={EndTblErr}")
                            if EndTblErr + 1 < len(ShRng_data) and EndTblErr + 1 < MvgDo:
                                for debug_row in range(EndTblErr + 1, min(EndTblErr + 3, MvgDo, len(ShRng_data))):
                                    debug_row_info = ShRng_data[debug_row]
                                    debug_row_data = debug_row_info['data']
                                    if len(debug_row_data) > 0:
                                        debug_first_cell = str(debug_row_data[0])[:50] if debug_row_data[0] else ""
                                        print(f"    DEBUG: Строка {debug_row} (после EndTblErr): первая ячейка='{debug_first_cell}'")
                            
                            if StartTblErr < len(ShRng_data):
                                row_info_tbl = ShRng_data[StartTblErr]
                                row_data_tbl = row_info_tbl['data']
                                ColEndTbl = 0
                                for col_idx in range(len(row_data_tbl) - 1, -1, -1):
                                    if row_data_tbl[col_idx] and str(row_data_tbl[col_idx]).strip():
                                        ColEndTbl = col_idx + 1
                                        break
                            
                            print(f"  Найдена таблица с ошибкой/предупреждением: строки {StartTblErr}-{EndTblErr}, колонок: {ColEndTbl}")
                        
                        CheckFontRedPrt = False
                        CheckFontRedWhl = False
                        CheckShtrCod = False
                        
                        if cell_value in ["ZX_0069", "ZX_0017.О", "ZX_0076", "ZX_0073"]:
                            if cell_value != "ZX_0073":
                                source_start_row = StartRowRng + iRng
                                source_end_row = StartRowRng + EndTblErr
                                
                                for row_idx in range(iRng, min(EndTblErr + 1, len(ShRng_data))):
                                    source_row_idx = StartRowRng + row_idx
                                    if source_row_idx < len(ShAllHtml_data):
                                        source_row_info = ShAllHtml_data[source_row_idx]
                                        if row_idx < len(ShRng_data):
                                            ShRng_data[row_idx] = {
                                                'data': source_row_info['data'].copy(),
                                                'table_class': source_row_info['table_class']
                                            }
                            
                            if cell_value == "ZX_0073":
                                source_header_row = StartRowRng + iRng + 1
                                
                                if source_header_row < len(ShAllHtml_data):
                                    header_row_info = ShAllHtml_data[source_header_row]
                                    header_row_data = header_row_info['data']
                                    
                                    for jRd in range(1, ColEndTbl + 1):
                                        col_idx = jRd - 1
                                        
                                        if col_idx < len(header_row_data):
                                            header_value = str(header_row_data[col_idx]).strip()
                                            
                                            if header_value in ["Категория", "Контекст", "Тип книги"]:
                                                target_start_row = iRng + 1
                                                source_start_row = StartRowRng + iRng + 1
                                                
                                                for row_offset in range(EndTblErr - iRng):
                                                    source_row_idx = source_start_row + row_offset
                                                    target_row_idx = target_start_row + row_offset
                                                    
                                                    if (source_row_idx < len(ShAllHtml_data) and 
                                                        target_row_idx < len(ShRng_data) and
                                                        col_idx < len(ShAllHtml_data[source_row_idx]['data'])):
                                                        
                                                        source_value = ShAllHtml_data[source_row_idx]['data'][col_idx]
                                                        
                                                        if col_idx < len(ShRng_data[target_row_idx]['data']):
                                                            ShRng_data[target_row_idx]['data'][col_idx] = source_value
                            
                            if cell_value in ["ZX_0069", "ZX_0017.О"]:
                                CheckFontRedPrt = True
                            if cell_value == "ZX_0073":
                                CheckFontRedWhl = True
                            if cell_value == "ZX_0076":
                                CheckShtrCod = True
                            
                            print(f"  Обработан специальный код проверки: {cell_value}, флаги: CheckFontRedPrt={CheckFontRedPrt}, CheckFontRedWhl={CheckFontRedWhl}, CheckShtrCod={CheckShtrCod}")
                        
                        ArrStrTbl = None
                        ArrRedSvet = None
                        ArrShtrCod = None
                        iArrSvt = None
                        iArrShtrCod = None
                        
                        if StartTblErr is not None and EndTblErr is not None and ColEndTbl is not None:
                            EndArrStrTbl = EndTblErr - StartTblErr + 1
                            
                            ArrStrTbl = []
                            for row_idx in range(EndArrStrTbl):
                                ArrStrTbl.append([""] * (ColEndTbl + 4))
                            
                            if CheckFontRedPrt or CheckFontRedWhl or CheckShtrCod:
                                if CheckFontRedPrt or CheckFontRedWhl:
                                    RowArrRedSvet = (EndTblErr - StartTblErr + 1) * ColEndTbl
                                    ArrRedSvet = []
                                    for row_idx in range(RowArrRedSvet):
                                        ArrRedSvet.append([""] * 5)
                                    iArrSvt = 0
                                
                                if CheckShtrCod:
                                    RowArrShtrCod = (EndTblErr - StartTblErr + 1) * ColEndTbl
                                    ArrShtrCod = []
                                    for row_idx in range(RowArrShtrCod):
                                        ArrShtrCod.append([""] * 4)
                                    iArrShtrCod = 0
                            
                            print(f"  Инициализированы массивы: ArrStrTbl({EndArrStrTbl}x{ColEndTbl + 4})")
                            
                            iArrStrTbl = 0
                            
                            for i in range(StartTblErr, EndTblErr + 1):
                                CheckBrd = False
                                CntBrd = 1
                                
                                if iArrStrTbl == 0:
                                    if ZXErr:
                                        ArrStrTbl[iArrStrTbl][0] = "Вид ошибки"
                                        ArrStrTbl[iArrStrTbl][1] = "Название проверки"
                                        ArrStrTbl[iArrStrTbl][2] = "Период выверочного отчета"
                                        ArrStrTbl[iArrStrTbl][3] = "Операционная единица"
                                    
                                    if ZXWarn:
                                        ArrStrTbl[iArrStrTbl][0] = "Вид предупреждения"
                                        ArrStrTbl[iArrStrTbl][1] = "Название проверки"
                                        ArrStrTbl[iArrStrTbl][2] = "Период выверочного отчета"
                                        ArrStrTbl[iArrStrTbl][3] = "Операционная единица"
                                
                                if iArrStrTbl > 0:
                                    
                                    if iRng >= 0 and iRng < len(ShRng_data):
                                        iRng_row_info = ShRng_data[iRng]
                                        iRng_row_data = iRng_row_info['data']
                                        if len(iRng_row_data) > 0:
                                            ArrStrTbl[iArrStrTbl][0] = str(iRng_row_data[0]) if iRng_row_data[0] else ""
                                    
                                    check_name = "-"
                                    if iRng >= 0 and iRng < len(ShRng_data):
                                        iRng_row_info = ShRng_data[iRng]
                                        iRng_row_data = iRng_row_info['data']
                                        if len(iRng_row_data) > 1:
                                            check_name = str(iRng_row_data[1]).strip() if iRng_row_data[1] else "-"
                                        elif len(iRng_row_data) > 0:
                                            check_name = "-"
                                    ArrStrTbl[iArrStrTbl][1] = check_name
                                    
                                    ArrStrTbl[iArrStrTbl][2] = str(DateInSbl) if DateInSbl else ""
                                    ArrStrTbl[iArrStrTbl][3] = str(NbrOE) if NbrOE else ""
                                
                                if i < len(ShRng_data):
                                    row_info_check = ShRng_data[i]
                                    row_spans_check = row_info_check.get('row_spans', [])
                                    
                                    for jBrd in range(1, min(ColEndTbl + 1, len(row_spans_check) + 1)):
                                        col_idx_brd = jBrd - 1
                                        if col_idx_brd < len(row_spans_check):
                                            if row_spans_check[col_idx_brd] > 1:
                                                CheckBrd = True
                                                break
                                
                                if CheckBrd:
                                    CntBrd = i
                                    while CntBrd <= EndTblErr:
                                        if CntBrd < len(ShRng_data):
                                            row_info_cnt = ShRng_data[CntBrd]
                                            row_spans_cnt = row_info_cnt.get('row_spans', [])
                                            if len(row_spans_cnt) > 0 and row_spans_cnt[0] > 1:
                                                CntBrd += 1
                                            else:
                                                break
                                        else:
                                            break
                                    if CntBrd > EndTblErr:
                                        CntBrd = EndTblErr
                                
                                supplier_col_idx_in_table = None
                                if StartTblErr is not None and StartTblErr < len(ShRng_data):
                                    header_row_info = ShRng_data[StartTblErr]
                                    header_row_data = header_row_info.get('data', [])
                                    for check_col_idx in range(len(header_row_data)):
                                        header_value = str(header_row_data[check_col_idx]).strip() if header_row_data[check_col_idx] else ""
                                        if "Поставщик" in header_value or header_value == "Поставщик":
                                            supplier_col_idx_in_table = check_col_idx
                                            break
                                
                                for j in range(1, ColEndTbl + 1):
                                    col_idx = j - 1
                                    arr_col_idx = 4 + j - 1
                                    
                                    if i < len(ShRng_data):
                                        row_info_j = ShRng_data[i]
                                        row_data_j = row_info_j['data']
                                        row_spans_j = row_info_j.get('row_spans', [])
                                        
                                        has_medium_border = False
                                        
                                        has_no_bottom_border = False
                                        if col_idx < len(row_spans_j):
                                            has_no_bottom_border = row_spans_j[col_idx] > 1
                                        
                                        if has_no_bottom_border and CntBrd >= i and CheckBrd:
                                            
                                            if col_idx < len(row_data_j) and row_data_j[col_idx]:
                                                FullStr = str(row_data_j[col_idx]).strip()
                                                if FullStr:
                                                    ArrStrTbl[iArrStrTbl][arr_col_idx] = FullStr
                                        elif not has_medium_border and col_idx < len(row_data_j):
                                            cell_value = str(row_data_j[col_idx]) if row_data_j[col_idx] else ""
                                            
                                            if cell_value and col_idx == supplier_col_idx_in_table:
                                                cell_value_stripped = cell_value.strip()
                                                try:
                                                    int_value = int(cell_value_stripped)
                                                    if 8 <= len(cell_value_stripped) <= 12:
                                                        cell_value = ""
                                                except (ValueError, AttributeError):
                                                    pass
                                            
                                            if cell_value:
                                                ArrStrTbl[iArrStrTbl][arr_col_idx] = cell_value
                                
                                iArrStrTbl += 1
                                
                                if CheckBrd:
                                    i = CntBrd
                                else:
                                    i += 1
                            
                            print(f"  Заполнен массив ArrStrTbl: {iArrStrTbl} строк")
                            
                            numeric_columns = set()
                            
                            if ArrStrTbl and len(ArrStrTbl) > 0:
                                header_row = ArrStrTbl[0]
                                
                                def matches_pattern(text, pattern):
                                    text = str(text)
                                    pattern = str(pattern)
                                    if pattern == text:
                                        return True
                                    if pattern.startswith("*") and pattern.endswith("*"):
                                        return pattern[1:-1] in text
                                    if pattern.endswith("*"):
                                        return text.startswith(pattern[:-1])
                                    if pattern.startswith("*"):
                                        return text.endswith(pattern[1:])
                                    return False
                                
                                for j in range(len(header_row)):
                                    header_value = str(header_row[j]) if header_row[j] else ""
                                    is_numeric = False
                                    
                                    if (matches_pattern(header_value, "Сумма*") and 
                                        header_value != "Сумма налога рубли" and 
                                        header_value != "Сумма базы рубли"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "*Итог по ГК, руб.*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "*всего по СФ"):
                                        is_numeric = True
                                    elif header_value == "Расхождение":
                                        is_numeric = True
                                    elif matches_pattern(header_value, "*Налоговая база, рубли*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "*Налог, рубли*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "Всего по СФ*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "(База+НДС)*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "*сальдо*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "Оборот*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "Расхождение Оборота*"):
                                        is_numeric = True
                                    elif (matches_pattern(header_value, "Сальдо*") and 
                                          header_value != "Сальдо в рублях\nДт\nКт"):
                                        is_numeric = True
                                    elif header_value == "Расхождение (Вал)":
                                        is_numeric = True
                                    elif header_value == "Расхождение (Руб)":
                                        is_numeric = True
                                    elif matches_pattern(header_value, "Всего без НДС*"):
                                        is_numeric = True
                                    elif matches_pattern(header_value, "Всего НДС*"):
                                        is_numeric = True
                                    
                                    if is_numeric:
                                        numeric_columns.add(j)
                            
                            ShCrt['numeric_columns'] = numeric_columns
                            
                            supplier_column_idx = None
                            if ArrStrTbl and len(ArrStrTbl) > 0:
                                header_row = ArrStrTbl[0]
                                for j in range(len(header_row)):
                                    header_value = str(header_row[j]).strip() if header_row[j] else ""
                                    if "Поставщик" in header_value or header_value == "Поставщик":
                                        supplier_column_idx = j
                                        break
                            
                            is_new_sheet = (ShCrt['row_count'] == 0)
                            RowEndCrt = ShCrt['row_count']
                            
                            if ArrStrTbl:
                                for i_arr in range(len(ArrStrTbl)):
                                    row_arr = ArrStrTbl[i_arr]
                                    
                                    if i_arr > 0 and supplier_column_idx is not None:
                                        supplier_value = None
                                        if supplier_column_idx < len(row_arr):
                                            supplier_value = row_arr[supplier_column_idx]
                                        
                                        should_skip_row = False
                                        if supplier_value is not None and str(supplier_value).strip():
                                            supplier_str = str(supplier_value).strip()
                                            try:
                                                int_value = int(supplier_str)
                                                if 8 <= len(supplier_str) <= 12:
                                                    should_skip_row = True
                                            except (ValueError, AttributeError):
                                                pass
                                        else:
                                            should_skip_row = True
                                        
                                        if should_skip_row:
                                            continue
                                    
                                    sheet_row = []
                                    
                                    has_non_empty_cell = False
                                    
                                    for j_arr in range(len(row_arr)):
                                        cell_value_arr = row_arr[j_arr] if j_arr < len(row_arr) else None
                                        
                                        if cell_value_arr is None:
                                            cell_value_arr = ""
                                        elif not str(cell_value_arr).strip():
                                            cell_value_arr = ""
                                        
                                        if j_arr in numeric_columns:
                                            if i_arr == 0:
                                                sheet_row.append(cell_value_arr)
                                            elif cell_value_arr and str(cell_value_arr).strip():
                                                try:
                                                    num_str = str(cell_value_arr).strip().replace(" ", "").replace(",", ".")
                                                    num_value = float(num_str)
                                                    sheet_row.append(num_value)
                                                    has_non_empty_cell = True
                                                except (ValueError, AttributeError):
                                                    sheet_row.append(cell_value_arr)
                                                    if cell_value_arr:
                                                        has_non_empty_cell = True
                                            else:
                                                sheet_row.append("")
                                        else:
                                            sheet_row.append(cell_value_arr)
                                            if cell_value_arr and str(cell_value_arr).strip():
                                                has_non_empty_cell = True
                                    
                                    if is_new_sheet:
                                        if i_arr == 0 or has_non_empty_cell:
                                            ShCrt['data'].append(sheet_row)
                                    else:
                                        if i_arr > 0:
                                            if has_non_empty_cell:
                                                ShCrt['data'].append(sheet_row)
                                
                                ShCrt['row_count'] = len(ShCrt['data'])
                                print(f"  Записано данных в лист {sheet_name}: {ShCrt['row_count']} строк (новый лист: {is_new_sheet})")
                            
                            if 'cell_formatting' not in ShCrt:
                                ShCrt['cell_formatting'] = {}
                            if 'hyperlinks' not in ShCrt:
                                ShCrt['hyperlinks'] = []
                        
                        if ZXErr or ZXWarn or ZXOK:
                            new_row = [""] * ColEndShReportZx
                            new_row[0] = NbrOE
                            new_row[1] = DateInSbl
                            new_row[2] = cell_value
                            
                            ShReportZx_data.append(new_row)
                            
                            cell_color = None
                            if ZXErr:
                                cell_color = (255, 200, 200)
                            elif ZXWarn:
                                cell_color = (248, 245, 135)
                            elif ZXOK:
                                cell_color = (198, 224, 180)
                            
                            ShReportZx_colors.append(cell_color)
                            RowEndShReportZx = len(ShReportZx_data)
                        
                        if StartTblErr is not None and EndTblErr is not None:
                            iRng = EndTblErr
                        else:
                            iRng += 1
                    else:
                        iRng += 1
                else:
                    iRng += 1
            else:
                iRng += 1
        
        print(f"  Завершена обработка операционной единицы {NbrOE}")
    
    print(f"\nВсего найдено операционных единиц: {len(operational_units)}")
    print(f"Всего строк в ShReportZx_: {RowEndShReportZx}")
    print(f"Количество колонок в ShReportZx_: {ColEndShReportZx}")
    print(f"Создано листов по типам ошибок/предупреждений: {len(sheets_by_code)}")
    
    
    sorted_sheets_order = []
    yellow_sheets = []
    red_sheets = []
    other_sheets = []
    
    for sheet_name, sheet_data in sheets_by_code.items():
        tab_color = sheet_data.get('tab_color')
        if tab_color == (255, 255, 170):
            yellow_sheets.append(sheet_name)
        elif tab_color == (255, 200, 200):
            red_sheets.append(sheet_name)
        else:
            other_sheets.append(sheet_name)
    
    CheckColorSh = False
    LastNameSh = None
    
    for sheet_name in yellow_sheets:
        if CheckColorSh:
            if LastNameSh and LastNameSh in sorted_sheets_order:
                idx = sorted_sheets_order.index(LastNameSh)
                sorted_sheets_order.insert(idx + 1, sheet_name)
            else:
                sorted_sheets_order.append(sheet_name)
            LastNameSh = sheet_name
        else:
            sorted_sheets_order.append(sheet_name)
            LastNameSh = sheet_name
            CheckColorSh = True
    
    CheckColorSh = False
    LastNameSh = None
    
    for sheet_name in red_sheets:
        if CheckColorSh:
            if LastNameSh and LastNameSh in sorted_sheets_order:
                idx = sorted_sheets_order.index(LastNameSh)
                sorted_sheets_order.insert(idx + 1, sheet_name)
            else:
                sorted_sheets_order.append(sheet_name)
            LastNameSh = sheet_name
        else:
            sorted_sheets_order.append(sheet_name)
            LastNameSh = sheet_name
            CheckColorSh = True
    
    
    for sheet_name in other_sheets:
        if sheet_name not in sorted_sheets_order:
            sorted_sheets_order.append(sheet_name)
    
    print(f"Сортировка листов завершена. Порядок: {sorted_sheets_order}")
    
    
    RowEndShReportZx = len(ShReportZx_data)
    ColEndShReportZx = len(ArrTitleZX_)
    
    if columns_data and len(columns_data) > 0:
        RowEndShCheckEx = len(columns_data[0]['values'])
        ColEndShCheckEx = len(columns_data)
    else:
        RowEndShCheckEx = 0
        ColEndShCheckEx = 0
    
    print(f"Размеры ShReportZx_: {RowEndShReportZx} строк, {ColEndShReportZx} колонок")
    print(f"Размеры ShCheckEx: {RowEndShCheckEx} строк, {ColEndShCheckEx} колонок")
    
    
    formula_headers = [
        "Название проверки",
        "Номер дублирующей проверки в смежном модуле",
        "Влияет на закрытие периода ZX",
        "Влияет на закрытие периода AR",
        "Влияет на закрытие периода AP",
        "Влияет на закрытие GL"
    ]
    
    check_ex_column_indices = {}
    for col_idx, col_data in columns_data.items():
        header = col_data.get('header', '').strip()
        check_ex_column_indices[header] = col_idx
    
    report_zx_column_indices = {}
    for idx, header in enumerate(ArrTitleZX_):
        report_zx_column_indices[header] = idx
    
    code_to_row_index = {}
    if 0 in columns_data:
        code_column_values = columns_data[0]['values']
        for row_idx, code_value in enumerate(code_column_values):
            if code_value is not None and str(code_value).strip():
                code_key = str(code_value).strip()
                code_to_row_index[code_key] = row_idx
    
    for iter in range(1, 7):
        if iter > len(formula_headers):
            break
        
        wrd = formula_headers[iter - 1]
        
        fn_wrd_check_ex_col = None
        wrd_stripped = wrd.strip()
        for header, col_idx in check_ex_column_indices.items():
            header_stripped = header.strip()
            if wrd_stripped == header_stripped:
                fn_wrd_check_ex_col = col_idx
                break
        
        if fn_wrd_check_ex_col is None:
            for header, col_idx in check_ex_column_indices.items():
                header_stripped = header.strip()
                if wrd_stripped in header_stripped or header_stripped in wrd_stripped:
                    fn_wrd_check_ex_col = col_idx
                    break
        
        fn_wrd_report_zx_col = None
        if wrd in report_zx_column_indices:
            fn_wrd_report_zx_col = report_zx_column_indices[wrd]
        else:
            for header, col_idx in report_zx_column_indices.items():
                if header == wrd:
                    fn_wrd_report_zx_col = col_idx
                    break
        
        if fn_wrd_check_ex_col is None:
            print(f"  Предупреждение: Колонка '{wrd}' не найдена в ShCheckEx (columns_data)")
            continue
        
        if fn_wrd_report_zx_col is None:
            print(f"  Предупреждение: Колонка '{wrd}' не найдена в ShReportZx_ (ArrTitleZX_)")
            continue
        
        print(f"  Обработка колонки '{wrd}': ShCheckEx колонка {fn_wrd_check_ex_col}, ShReportZx_ колонка {fn_wrd_report_zx_col}")
        
        
        
        for row_idx in range(len(ShReportZx_data)):
            if row_idx >= len(ShReportZx_data):
                break
            
            if fn_wrd_report_zx_col >= len(ShReportZx_data[row_idx]):
                while len(ShReportZx_data[row_idx]) <= fn_wrd_report_zx_col:
                    ShReportZx_data[row_idx].append("")
            
            code_column_idx = 2
            if code_column_idx < len(ShReportZx_data[row_idx]):
                code_value = ShReportZx_data[row_idx][code_column_idx]
                code_key = str(code_value).strip() if code_value is not None else ""
                
                found_value = None
                if code_key and code_key in code_to_row_index:
                    check_ex_row_idx = code_to_row_index[code_key]
                    
                    if fn_wrd_check_ex_col in columns_data:
                        check_ex_values = columns_data[fn_wrd_check_ex_col]['values']
                        if check_ex_row_idx < len(check_ex_values):
                            found_value = check_ex_values[check_ex_row_idx]
                
                result_value = ""
                
                if found_value is not None:
                    if found_value == 0 or found_value == "0" or (isinstance(found_value, str) and found_value.strip() == "0"):
                        result_value = ""
                    else:
                        result_value = found_value
                
                ShReportZx_data[row_idx][fn_wrd_report_zx_col] = result_value
        
        print(f"  Заполнена колонка '{wrd}' в ShReportZx_data")
    
    print("Формирование формул завершено (данные заполнены в ShReportZx_data)")
    
    
    red_color = (255, 200, 200)
    yellow_color = (255, 255, 170)
    
    for sheet_name, sheet_data in sheets_by_code.items():
        tab_color = sheet_data.get('tab_color')
        if tab_color == red_color or tab_color == yellow_color:
            format_table(sheet_data, type_rpt=1)
    
    print(f"Форматирование TypeRpt=1 применено к {len([s for s in sheets_by_code.values() if s.get('tab_color') in [red_color, yellow_color]])} листам с ошибками/предупреждениями")
    
    
    for sheet_name, sheet_data in sheets_by_code.items():
        tab_color = sheet_data.get('tab_color')
        if (tab_color == red_color or tab_color == yellow_color) and \
           sheet_name != "Все ошибки" and sheet_name != "Все предупреждения":
            format_table(sheet_data, type_rpt=3)
    
    print(f"Форматирование TypeRpt=3 применено к листам с ошибками/предупреждениями (исключая общие листы)")
    
    
    ShReportZx_sheet = {
        'name': 'ShReportZx_',
        'data': [ArrTitleZX_] + ShReportZx_data,
        'tab_color': None,
        'row_count': len(ShReportZx_data) + 1,
        'row_colors': [None] + ShReportZx_colors
    }
    
    format_table(ShReportZx_sheet, type_rpt=4)
    
    sheets_by_code[ShReportZx_sheet['name']] = ShReportZx_sheet
    
    print(f"Форматирование TypeRpt=4 применено к листу '{ShReportZx_sheet['name']}'")
    
    
    red_color = (255, 200, 200)
    yellow_color = (255, 255, 170)
    
    tab_col_1 = red_color
    name_sh_crt_1 = "Все ошибки"
    
    tab_col_2 = yellow_color
    name_sh_crt_2 = "Все предупреждения"
    
    for iter in range(1, 3):
        if iter == 1:
            tab_col = tab_col_1
            name_sh_crt = name_sh_crt_1
        else:
            tab_col = tab_col_2
            name_sh_crt = name_sh_crt_2
        
        print(f"Обработка общего листа '{name_sh_crt}' (цвет вкладки: {tab_col})")
        
        sh_all_err_warn = None
        if name_sh_crt in sheets_by_code:
            sh_all_err_warn = sheets_by_code[name_sh_crt]
            print(f"  Используется существующий лист '{name_sh_crt}'")
        else:
            sh_all_err_warn = {
                'name': name_sh_crt,
                'data': [],
                'tab_color': tab_col,
                'row_count': 0,
                'column_width': 12.2,
                'row_colors': []
            }
            sheets_by_code[name_sh_crt] = sh_all_err_warn
            print(f"  Создан новый лист '{name_sh_crt}'")
        
        for sheet_name, sheet_data in sheets_by_code.items():
            if sheet_name == name_sh_crt or sheet_name == "ZX_" or sheet_name == "ShReportZx_":
                continue
            
            sheet_tab_color = sheet_data.get('tab_color')
            if sheet_tab_color == tab_col:
                sheet_row_count = len(sheet_data.get('data', []))
                sheet_col_count = max(len(row) for row in sheet_data.get('data', [])) if sheet_data.get('data') else 0
                
                if sheet_row_count > 0:
                    if sh_all_err_warn['row_count'] > 0:
                        for _ in range(3):
                            empty_row = [""] * max(len(sh_all_err_warn['data'][0]) if sh_all_err_warn['data'] else 0, sheet_col_count)
                            sh_all_err_warn['data'].append(empty_row)
                    
                    for row_idx in range(sheet_row_count):
                        source_row = sheet_data['data'][row_idx]
                        copied_row = source_row.copy() if isinstance(source_row, list) else [source_row]
                        
                        if len(sh_all_err_warn['data']) > 0:
                            target_col_count = len(sh_all_err_warn['data'][0])
                            while len(copied_row) < target_col_count:
                                copied_row.append("")
                        elif sheet_col_count > len(copied_row):
                            while len(copied_row) < sheet_col_count:
                                copied_row.append("")
                        
                        sh_all_err_warn['data'].append(copied_row)
                    
                    sh_all_err_warn['row_count'] = len(sh_all_err_warn['data'])
                    print(f"  Скопированы данные из листа '{sheet_name}' ({sheet_row_count} строк, {sheet_col_count} колонок)")
        
        print(f"  Завершена обработка листа '{name_sh_crt}': всего {sh_all_err_warn['row_count']} строк")
    
    print("Копирование таблиц на общие листы завершено")
    
    
    for iter in range(1, 3):
        if iter == 1:
            tab_col = red_color
            name_sh_crt = "Все ошибки"
        else:
            tab_col = yellow_color
            name_sh_crt = "Все предупреждения"
        
        check_name_sh_crt = False
        if name_sh_crt not in sheets_by_code:
            check_name_sh_crt = True
        
        if not check_name_sh_crt:
            sh_crt = sheets_by_code[name_sh_crt]
            
            format_table(sh_crt, type_rpt=2)
            
            sh_crt['tab_color'] = tab_col
            
            print(f"Финальное форматирование применено к листу '{name_sh_crt}'")
        else:
            print(f"Лист '{name_sh_crt}' не существует, форматирование пропущено")
    
    print("Финальное форматирование листов 'Все ошибки' и 'Все предупреждения' завершено")
    
    
    output_dir = gui_data.get("output_directory_path")
    if isinstance(output_dir, str):
        dir_path = Path(output_dir)
    elif isinstance(output_dir, Path):
        dir_path = output_dir
    else:
        dir_path = Path(gui_data.get("output_directory", "."))
    
    dir_path.mkdir(parents=True, exist_ok=True)
    
    if DateInSbl:
        report_name_book = f"Выверочный отчет по модулям {NumUplHtml} за {DateInSbl}"
    else:
        report_name_book = f"Выверочный отчет по модулям {NumUplHtml}"
    
    now = datetime.now()
    date_str = now.strftime("%d'%m'%Y")
    time_str = now.strftime("%H%M%S")
    full_report_name_book = f"{report_name_book}_{date_str}_{time_str}.xlsx"
    
    full_file_path = dir_path / full_report_name_book
    full_file_path_str = str(full_file_path)
    
    print(f"Создание Excel файла: {full_file_path}")
    
    wb_new = Workbook()
    
    default_sheet_names = ["Лист1", "Лист2", "Лист3", "Sheet1", "Sheet2", "Sheet3", "Sheet"]
    if len(wb_new.sheetnames) > 0:
        for sheet_name in wb_new.sheetnames:
            if sheet_name in default_sheet_names:
                wb_new.remove(wb_new[sheet_name])
                print(f"  Удален стандартный лист: {sheet_name}")
                break
    
    
    print(f"\n{'='*60}")
    print(f"Листы в sheets_by_code (всего {len(sheets_by_code)}):")
    for sheet_name, sheet_data in sheets_by_code.items():
        row_count = len(sheet_data.get('data', []))
        print(f"  - {sheet_name}: {row_count} строк данных")
    print(f"{'='*60}\n")
    
    sheets_to_add = []
    
    if "ZX_" in sheets_by_code:
        sheet_data = sheets_by_code["ZX_"]
        data_rows = sheet_data.get('data', [])
        if len(data_rows) > 1:
            sheets_to_add.append(("ZX_", sheet_data))
        else:
            print(f"  Пропущен пустой лист 'ZX_' (только заголовок или нет данных)")
    
    for sheet_name in ["Все ошибки", "Все предупреждения"]:
        if sheet_name in sheets_by_code:
            sheet_data = sheets_by_code[sheet_name]
            data_rows = sheet_data.get('data', [])
            if len(data_rows) > 0:
                sheets_to_add.append((sheet_name, sheet_data))
            else:
                print(f"  Пропущен пустой лист '{sheet_name}' (нет данных)")
    
    for sheet_name, sheet_data in sheets_by_code.items():
        if sheet_name.startswith("ZX_") and sheet_name != "ZX_" and sheet_name not in [s[0] for s in sheets_to_add]:
            data_rows = sheet_data.get('data', [])
            if len(data_rows) > 1:
                sheets_to_add.append((sheet_name, sheet_data))
            else:
                print(f"  Пропущен пустой лист '{sheet_name}' (только заголовок или нет данных: {len(data_rows)} строк)")
    
    for sheet_name, sheet_data in sheets_by_code.items():
        if sheet_name not in [s[0] for s in sheets_to_add]:
            data_rows = sheet_data.get('data', [])
            if len(data_rows) > 0:
                sheets_to_add.append((sheet_name, sheet_data))
            else:
                print(f"  Пропущен пустой лист '{sheet_name}' (нет данных)")
    
    print(f"\nСоздание листов в итоговом файле (всего {len(sheets_to_add)} листов)...")
    for sheet_name, sheet_data in sheets_to_add:
        ws = wb_new.create_sheet(title=sheet_name)
        
        data_rows = sheet_data.get('data', [])
        print(f"  Лист '{sheet_name}': {len(data_rows)} строк данных")
        
        fmt_info = sheet_data.get('formatting_info', {})
        needs_insert = 'insert_column_1' in fmt_info and 'insert_row_1' in fmt_info
        
        if len(data_rows) == 0:
            print(f"  ПРЕДУПРЕЖДЕНИЕ: Лист '{sheet_name}' не содержит данных!")
        
        if needs_insert:
            print(f"  Лист '{sheet_name}' требует вставки пустой строки/колонки (TypeRpt=2 или TypeRpt=3)")
            max_cols = max(len(row) for row in data_rows) if data_rows else 0
            
            for col_idx in range(1, max_cols + 2):
                ws.cell(row=1, column=col_idx, value="")
            
            for row_idx, row_data in enumerate(data_rows, start=2):
                ws.cell(row=row_idx, column=1, value="")
                for col_idx, cell_value in enumerate(row_data, start=2):
                    if cell_value is not None:
                        ws.cell(row=row_idx, column=col_idx, value=cell_value)
            print(f"  Записано данных в лист '{sheet_name}' со смещением (пустая строка/колонка): {len(data_rows)} строк")
        else:
            for row_idx, row_data in enumerate(data_rows, start=1):
                for col_idx, cell_value in enumerate(row_data, start=1):
                    if cell_value is not None:
                        ws.cell(row=row_idx, column=col_idx, value=cell_value)
            print(f"  Записано данных в лист '{sheet_name}' без смещения: {len(data_rows)} строк")
        
        try:
            print(f"  Применение форматирования к листу '{sheet_name}'...")
            apply_formatting_to_worksheet(ws, sheet_data)
            print(f"  Форматирование применено к листу '{sheet_name}'")
        except Exception as e:
            print(f"  ОШИБКА при применении форматирования к листу '{sheet_name}': {type(e).__name__}: {e}")
            print(f"  Полный стек-трейс:")
            import traceback
            traceback.print_exc()
            raise
        
        if 'tab_color' in sheet_data and sheet_data['tab_color'] is not None:
            tab_color = sheet_data['tab_color']
            color_str = None
            
            print(f"  Установка цвета вкладки для листа '{sheet_name}': tab_color={tab_color}, type={type(tab_color)}")
            
            if isinstance(tab_color, (tuple, list)) and len(tab_color) >= 3:
                try:
                    r = int(tab_color[0]) & 0xFF
                    g = int(tab_color[1]) & 0xFF
                    b = int(tab_color[2]) & 0xFF
                    color_str = f"{r:02X}{g:02X}{b:02X}"
                    print(f"    Преобразовано в hex-строку: {color_str}")
                except (ValueError, TypeError, IndexError) as e:
                    print(f"  Предупреждение: не удалось преобразовать цвет вкладки для листа '{sheet_name}': {e}")
                    color_str = None
            elif isinstance(tab_color, str) and len(tab_color) == 6:
                try:
                    int(tab_color, 16)
                    color_str = tab_color.upper()
                    print(f"    Используется hex-строка: {color_str}")
                except ValueError:
                    print(f"  Предупреждение: некорректный формат hex-строки для цвета вкладки листа '{sheet_name}': {tab_color}")
                    color_str = None
            else:
                print(f"  Предупреждение: некорректный тип цвета для листа '{sheet_name}': {type(tab_color)}")
            
            if color_str:
                try:
                    if not isinstance(color_str, str):
                        raise TypeError(f"color_str должен быть строкой, получен {type(color_str)}")
                    ws.sheet_properties.tabColor = color_str
                    print(f"    Цвет вкладки успешно установлен: {color_str}")
                except Exception as e:
                    print(f"  ОШИБКА: не удалось установить цвет вкладки для листа '{sheet_name}': {type(e).__name__}: {e}")
                    import traceback
                    traceback.print_exc()
            else:
                print(f"  Предупреждение: цвет вкладки для листа '{sheet_name}' не установлен (color_str=None)")
    
    try:
        print(f"Сохранение файла: {full_file_path_str}")
        wb_new.save(full_file_path_str)
        print(f"Excel файл успешно сохранен: {full_file_path_str}")
    except Exception as e:
        print(f"ОШИБКА при сохранении файла: {type(e).__name__}: {e}")
        import traceback
        traceback.print_exc()
        raise
    
