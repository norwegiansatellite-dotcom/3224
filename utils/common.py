import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color, RGB
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import re
import uuid


def open_db_file(db_file_path: str, password: str) -> Tuple[openpyxl.Workbook, openpyxl.worksheet.worksheet.Worksheet]:
    """
    Открывает файл базы данных ОП и находит лист с базой данных.
    
    Args:
        db_file_path: Путь к файлу базы данных ОП
        password: Пароль для защищенного листа
        
    Returns:
        Tuple[Workbook, Worksheet]: Рабочая книга и лист с базой данных
    """
    print(f"[common] Открытие файла базы данных: {db_file_path}")
    
    if not Path(db_file_path).exists():
        raise FileNotFoundError(f"Файл базы данных не найден: {db_file_path}")
    
    # ВАЖНО: data_only=False для чтения форматирования (цветов ячеек)
    # Но это может повлиять на чтение формул - они будут читаться как формулы, а не значения
    try:
        wb = openpyxl.load_workbook(db_file_path, read_only=False, data_only=False, keep_links=False)
        print(f"[common] Файл открыт с data_only=False для чтения форматирования. Количество листов: {len(wb.sheetnames)}")
    except Exception as e:
        # Если не получилось, пробуем с data_only=True
        print(f"[common] Предупреждение: не удалось открыть с data_only=False: {e}")
        wb = openpyxl.load_workbook(db_file_path, read_only=False, data_only=True, keep_links=False)
        print(f"[common] Файл открыт с data_only=True. Количество листов: {len(wb.sheetnames)}")
    
    sh_bd_op = None
    for sheet_name in wb.sheetnames:
        if "база данных оп" in sheet_name.lower():
            sh_bd_op = wb[sheet_name]
            print(f"[common] Найден лист с базой данных: {sheet_name}")
            break
    
    if sh_bd_op is None:
        wb.close()
        raise ValueError(f"В файле {Path(db_file_path).name} нет листа с базой данных ОП")
    
    if sh_bd_op.protection.sheet:
        try:
            sh_bd_op.protection.sheet = False
            print(f"[common] Защита с листа снята (пароль: {password})")
        except Exception as e:
            print(f"[common] Предупреждение: не удалось снять защиту: {e}")
    
    return wb, sh_bd_op


def find_column_headers(ws: openpyxl.worksheet.worksheet.Worksheet) -> Dict[str, Tuple[int, int]]:
    """
    Находит колонки с нужными заголовками в листе базы данных.
    
    Args:
        ws: Лист Excel
        
    Returns:
        Dict[str, Tuple[int, int]]: Словарь {название: (номер_колонки, номер_строки)}
        
    Raises:
        ValueError: Если не все колонки найдены
    """
    print("[common] Поиск заголовков колонок...")
    
    max_row = ws.max_row
    max_col = ws.max_column
    print(f"[common] Размеры листа: строк={max_row}, столбцов={max_col}")
    
    required_columns = {
        "код субъекта": None,
        "наименование": None,
        "кпп": None,
        "код налогового органа": None,
        "дата создание оп": None,
        "дата снятия с учета оп": None
    }
    
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell_value = ws.cell(row, col).value
            if cell_value:
                cell_value_lower = str(cell_value).strip().lower()
                for col_name in required_columns.keys():
                    if cell_value_lower == col_name and required_columns[col_name] is None:
                        required_columns[col_name] = (col, row)
                        print(f"[common] Найдена колонка '{col_name}' в столбце {get_column_letter(col)} (строка {row})")
                        break
                if all(v is not None for v in required_columns.values()):
                    break
        if all(v is not None for v in required_columns.values()):
            break
    
    missing_columns = [name for name, value in required_columns.items() if value is None]
    if missing_columns:
        error_msg = f"В файле отсутствуют колонки: {', '.join(missing_columns)}"
        print(f"[common] ОШИБКА: {error_msg}")
        raise ValueError(error_msg)
    
    print(f"[common] Все {len(required_columns)} колонок найдены")
    return required_columns


def extract_data_to_intermediate(ws: openpyxl.worksheet.worksheet.Worksheet, 
                                column_headers: Dict[str, Tuple[int, int]]) -> List[Dict]:
    """
    Извлекает данные из листа базы данных в промежуточную структуру (Intermediate).
    
    Обрабатывает объединенные ячейки (MergeCells) согласно макросу.
    
    Args:
        ws: Лист Excel
        column_headers: Словарь с номерами колонок и строк
        
    Returns:
        List[Dict]: Список словарей с данными (аналог листа Intermediate)
    """
    print("[common] Извлечение данных в промежуточную структуру (Intermediate)...")
    
    # Находим строку с заголовками (максимальная строка из всех найденных)
    header_row = max(row for _, (_, row) in column_headers.items())
    print(f"[common] Строка с заголовками: {header_row}")
    
    # Определяем, есть ли объединенные ячейки
    merged_cells_info = {}
    for col_name, (col_num, row_num) in column_headers.items():
        # Проверяем, объединена ли ячейка с следующей
        cell = ws.cell(row_num, col_num)
        is_merged = False
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                is_merged = True
                break
        merged_cells_info[col_name] = is_merged
        if is_merged:
            print(f"[common] Колонка '{col_name}' имеет объединенные ячейки")
    
    # Определяем начальную строку данных
    # Если есть объединенные ячейки, данные начинаются с row_num + 2, иначе с row_num + 1
    data_start_row = header_row + 1
    if any(merged_cells_info.values()):
        # Если хотя бы одна колонка объединена, пропускаем еще одну строку
        data_start_row = header_row + 2
        print(f"[common] Обнаружены объединенные ячейки, данные начинаются со строки {data_start_row}")
    
    # Извлекаем данные
    intermediate_data = []
    max_row = ws.max_row
    
    for row in range(data_start_row, max_row + 1):
        row_data = {}
        has_data = False
        
        for col_name, (col_num, _) in column_headers.items():
            cell_value = ws.cell(row, col_num).value
            if cell_value is not None:
                has_data = True
            row_data[col_name] = cell_value
        
        if has_data:
            intermediate_data.append(row_data)
    
    print(f"[common] Извлечено строк данных: {len(intermediate_data)}")
    
    return intermediate_data


def process_intermediate_data(data: List[Dict], subject_rf: Optional[int] = None) -> Tuple[List[Dict], Dict[str, int]]:
    print("[common] Обработка промежуточных данных...")
    
    if not data:
        return [], {}
    
    column_indices = {}
    first_row = data[0] if data else {}
    
    # Находим индексы колонок по ключам
    for idx, key in enumerate(first_row.keys(), start=1):
        key_lower = key.lower()
        if "код субъекта" in key_lower or "код объекта" in key_lower:
            column_indices["код_субъекта"] = idx
        elif "наименование" in key_lower:
            column_indices["наименование"] = idx
        elif "кпп" in key_lower:
            column_indices["кпп"] = idx
        elif "код налогового органа" in key_lower:
            column_indices["код_но"] = idx
        elif "дата создание оп" in key_lower:
            column_indices["дата_создания"] = idx
        elif "дата снятия с учета оп" in key_lower:
            column_indices["дата_снятия"] = idx
    
    processed_data = []
    
    # 1. Приводим наименования к верхнему регистру
    for idx, row in enumerate(data, start=1):
        processed_row = row.copy()
        
        if "наименование" in processed_row and processed_row["наименование"]:
            processed_row["наименование"] = str(processed_row["наименование"]).upper()
    
    # 2. Проверка наличия региона (если указан и не равен 0)
    if subject_rf is not None and subject_rf != 0:
        region_found = False
        for row in data:
            kod_subject = row.get("код субъекта")
            if kod_subject:
                kod_subject_str = str(kod_subject).strip()
                subject_rf_str = str(subject_rf).strip()
                if kod_subject_str == subject_rf_str:
                    region_found = True
                    break
        if not region_found:
            raise ValueError(f"В файле нет указанного региона: {subject_rf}")
    
    # 3. Обрабатываем код налогового органа (убираем зачеркивания, оставляем только цифры)
    for idx, row in enumerate(data, start=1):
        if "код налогового органа" in row and row["код налогового органа"]:
            kod_no = str(row["код налогового органа"])
            # Оставляем только цифры
            kod_no_clean = ''.join(c for c in kod_no if c.isdigit())
            
            if len(kod_no_clean) == 4:
                row["код налогового органа"] = kod_no_clean
            elif len(kod_no_clean) == 8:
                row["код налогового органа"] = kod_no_clean[-4:]
            elif kod_no_clean == "":
                raise ValueError(f"В строке {idx} отсутствует значение кода налогового органа")
            else:
                raise ValueError(f"В строке {idx} ошибка в длине кода НО: {kod_no_clean} (должно быть 4 или 8)")
    
    # 4. Конвертируем в строки и добавляем ConvStr колонки
    for row in data:
        if "код субъекта" in row and row["код субъекта"] is not None:
            kod_subject_str = str(row["код субъекта"]).strip()
            if kod_subject_str == "":
                raise ValueError("Отсутствует значение: код объекта")
            row["Код объекта ConvStr"] = kod_subject_str
        
        if "кпп" in row and row["кпп"] is not None:
            kpp_str = str(row["кпп"]).strip()
            if kpp_str == "":
                raise ValueError("Отсутствует значение: КПП")
            if len(kpp_str) != 9:
                raise ValueError(f"Ошибка в длине КПП: {kpp_str} (должно быть 9 знаков)")
            row["КПП ConvStr"] = kpp_str
        
        if "код налогового органа" in row and row["код налогового органа"] is not None:
            kod_no_str = str(row["код налогового органа"]).strip()
            if kod_no_str == "":
                raise ValueError("Отсутствует значение: код НО")
            row["Код налогового органа ConvStr"] = kod_no_str
    
    # 5. Добавляем колонки: Год, Месяц, Квартал создания ОП
    for row in data:
        if "дата создание оп" in row and row["дата создание оп"]:
            date_value = row["дата создание оп"]
            if isinstance(date_value, datetime):
                row["Год создания ОП"] = date_value.year
                row["Месяц создания ОП"] = date_value.month
                row["Квартал создания ОП"] = (date_value.month + 2) // 3
            elif isinstance(date_value, str):
                try:
                    for fmt in ["%Y-%m-%d", "%d.%m.%Y", "%Y/%m/%d"]:
                        try:
                            date_obj = datetime.strptime(date_value, fmt)
                            row["Год создания ОП"] = date_obj.year
                            row["Месяц создания ОП"] = date_obj.month
                            row["Квартал создания ОП"] = (date_obj.month + 2) // 3
                            break
                        except ValueError:
                            continue
                except Exception as e:
                    print(f"[common] Предупреждение: не удалось распарсить дату: {date_value}, ошибка: {e}")
    
    processed_data = data
    print(f"[common] Обработано строк: {len(processed_data)}")
    
    return processed_data, column_indices


def find_responsible_division(ws: openpyxl.worksheet.worksheet.Worksheet,
                             data: List[Dict],
                             column_headers: Dict[str, Tuple[int, int]],
                             subject_rf: int) -> Optional[Dict]:
    """
    Находит ответственное подразделение по цвету ячейки КПП (цвет 5296274) и коду субъекта.
    
    Args:
        ws: Лист Excel (для получения цвета ячеек)
        data: Список словарей с данными
        column_headers: Словарь с номерами колонок
        subject_rf: Код субъекта РФ
        
    Returns:
        Optional[Dict]: Данные ответственного подразделения или None
    """
    print(f"[common] Поиск ответственного подразделения для субъекта РФ: {subject_rf}")
    
    if "кпп" not in column_headers:
        print("[common] Колонка КПП не найдена")
        return None
    
    kpp_col_num, kpp_header_row = column_headers["кпп"]
    kod_subject_col_num, _ = column_headers.get("код субъекта", (None, None))
    
    if kod_subject_col_num is None:
        print("[common] Колонка 'код субъекта' не найдена")
        return None
    
    print(f"[common] Колонка КПП: {kpp_col_num}, строка заголовка: {kpp_header_row}")
    print(f"[common] Колонка 'код субъекта': {kod_subject_col_num}")
    
    # target_color_bgr = 5296274  # Цвет в формате VBA BGR
    
    header_row = max(row for _, (_, row) in column_headers.items())
    data_start_row = header_row + 1
    
    has_merged = False
    for col_name, (col_num, row_num) in column_headers.items():
        cell = ws.cell(row_num, col_num)
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                has_merged = True
                break
        if has_merged:
            break
    
    if has_merged:
        data_start_row = header_row + 2
    
    print(f"[common] Строка начала данных в листе: {data_start_row}")
    print(f"[common] Всего строк данных для проверки: {len(data)}")
    
    responsible_divisions = []
    
    # Проходим по данным и ищем строки с нужным кодом субъекта
    rows_with_subject = 0
    for idx, row_data in enumerate(data):
        # Пробуем найти код субъекта в разных полях
        kod_subject = row_data.get("код субъекта") or row_data.get("Код объекта ConvStr")
        if kod_subject and str(kod_subject) == str(subject_rf):
            rows_with_subject += 1
            row_num = data_start_row + idx
            kpp_cell = ws.cell(row_num, kpp_col_num)
            
            color_matches = False
            cell_has_fill = kpp_cell.fill is not None and kpp_cell.fill.start_color is not None
            
            if cell_has_fill:
                fill_color = kpp_cell.fill.start_color
                
                target_r, target_g, target_b = 146, 208, 80
                alt_target_r, alt_target_g, alt_target_b = 82, 192, 80
                
                if hasattr(fill_color, 'rgb') and fill_color.rgb is not None:
                    try:
                        r, g, b = None, None, None
                        rgb_obj = fill_color.rgb
                        
                        if isinstance(rgb_obj, str):
                            rgb_str = rgb_obj.strip().upper()
                            if rgb_str.startswith('#'):
                                rgb_str = rgb_str[1:]
                            if rgb_str.startswith('FF') and len(rgb_str) == 8:
                                rgb_str = rgb_str[2:]
                            
                            if rgb_str == "000000" or rgb_str == "00000000":
                                # Это отсутствие заливки, пропускаем
                                pass
                            # Конвертируем hex строку в RGB компоненты
                            elif len(rgb_str) == 6:
                                try:
                                    r = int(rgb_str[0:2], 16)
                                    g = int(rgb_str[2:4], 16)
                                    b = int(rgb_str[4:6], 16)
                                except ValueError:
                                    pass
                            elif len(rgb_str) == 8:
                                try:
                                    rgb_str_6 = rgb_str[2:] if rgb_str.startswith('00') else rgb_str[-6:]
                                    r = int(rgb_str_6[0:2], 16)
                                    g = int(rgb_str_6[2:4], 16)
                                    b = int(rgb_str_6[4:6], 16)
                                except ValueError:
                                    pass
                        
                        elif hasattr(rgb_obj, 'r') or hasattr(rgb_obj, 'g') or hasattr(rgb_obj, 'b'):
                            try:
                                r_val = getattr(rgb_obj, 'r', None)
                                g_val = getattr(rgb_obj, 'g', None)
                                b_val = getattr(rgb_obj, 'b', None)
                                
                                # Конвертируем в числа
                                if r_val is not None:
                                    if isinstance(r_val, str):
                                        r_val_clean = r_val.strip().upper()
                                        if r_val_clean.startswith('0X'):
                                            r_val_clean = r_val_clean[2:]
                                        if len(r_val_clean) == 2:
                                            r = int(r_val_clean, 16)
                                        elif len(r_val_clean) > 2:
                                            r = int(r_val_clean[:2], 16)
                                    elif isinstance(r_val, (int, float)):
                                        r = int(r_val)
                                
                                if g_val is not None:
                                    if isinstance(g_val, str):
                                        g_val_clean = g_val.strip().upper()
                                        if g_val_clean.startswith('0X'):
                                            g_val_clean = g_val_clean[2:]
                                        if len(g_val_clean) == 2:
                                            g = int(g_val_clean, 16)
                                        elif len(g_val_clean) > 2:
                                            g = int(g_val_clean[:2], 16)
                                    elif isinstance(g_val, (int, float)):
                                        g = int(g_val)
                                
                                if b_val is not None:
                                    if isinstance(b_val, str):
                                        b_val_clean = b_val.strip().upper()
                                        if b_val_clean.startswith('0X'):
                                            b_val_clean = b_val_clean[2:]
                                        if len(b_val_clean) == 2:
                                            b = int(b_val_clean, 16)
                                        elif len(b_val_clean) > 2:
                                            b = int(b_val_clean[:2], 16)
                                    elif isinstance(b_val, (int, float)):
                                        b = int(b_val)
                            except Exception:
                                pass
                        
                        if r is not None and g is not None and b is not None:
                            if r == target_r and g == target_g and b == target_b:
                                color_matches = True
                                print(f"[common] Найден целевой цвет RGB({r}, {g}, {b}) в строке {row_num}, КПП={row_data.get('кпп', '')}")
                            elif r == alt_target_r and g == alt_target_g and b == alt_target_b:
                                color_matches = True
                                print(f"[common] Найден альтернативный целевой цвет RGB({r}, {g}, {b}) в строке {row_num}, КПП={row_data.get('кпп', '')}")
                        else:
                            if kod_subject and str(kod_subject) == str(subject_rf):
                                try:
                                    target_vba_color = 5296274
                                    
                                    if hasattr(rgb_obj, 'value'):
                                        try:
                                            color_value = rgb_obj.value
                                            if isinstance(color_value, int) and color_value == target_vba_color:
                                                color_matches = True
                                                print(f"[common] Найден цвет через value (VBA): {color_value} в строке {row_num}")
                                        except:
                                            pass
                                except:
                                    pass
                    except Exception:
                        pass
            
            if color_matches:
                # Найдено ответственное подразделение
                responsible_division = {
                    "наименование": row_data.get("наименование", "").strip(),
                    "кпп": str(row_data.get("кпп", "")).strip(),
                    "код налогового органа": str(row_data.get("код налогового органа", "")).strip(),
                    "код субъекта": str(row_data.get("код субъекта", "")).strip()
                }
                responsible_divisions.append(responsible_division)
                print(f"[common] Найдено ответственное подразделение: {responsible_division}")
    
    print(f"[common] Всего строк с кодом субъекта {subject_rf}: {rows_with_subject}")
    
    if len(responsible_divisions) == 0:
        print(f"[common] В указанном регионе {subject_rf} нет ответственных подразделений")
        print(f"[common] ВНИМАНИЕ: Ответственное подразделение определяется по цвету ячейки КПП (цвет 5296274)")
        print(f"[common] Возможные причины:")
        print(f"[common]   1. В файле Excel отсутствует раскраска ячеек КПП нужным цветом")
        print(f"[common]   2. Файл был открыт с data_only=True и форматирование не прочиталось")
        print(f"[common]   3. Цвет задан через indexed colors или theme, которые не обрабатываются")
        print(f"[common] Проверьте файл '{Path(ws.parent.filename).name if hasattr(ws, 'parent') and hasattr(ws.parent, 'filename') else 'Excel'}' и убедитесь, что ячейки КПП ответственных подразделений имеют цвет RGB(82, 192, 80) или VBA цвет 5296274")
        return None
    elif len(responsible_divisions) > 1:
        raise ValueError(f"В указанном регионе {subject_rf} найдено {len(responsible_divisions)} ответственных подразделений (должно быть 1)")
    
    return responsible_divisions[0]


def create_pivot_data(data: List[Dict]) -> List[Dict]:
    print("[common] Создание сводной таблицы (Pivot)...")
    
    # Фильтруем данные: Дата снятия с учета ОП должна быть пустой (blank)
    filtered_data = []
    for row in data:
        date_removal = row.get("дата снятия с учета оп")
        if date_removal is None or date_removal == "" or str(date_removal).strip() == "":
            filtered_data.append(row)
    
    print(f"[common] После фильтрации по 'Дата снятия с учета ОП = blank': {len(filtered_data)} строк")
    
    return filtered_data


def generate_xml_filename(name_report: str, kpp_kontur: str, kod_no: str, 
                          inn: str, date_xml: str, guid: str) -> Tuple[str, str]:
    """
    Генерирует имя XML файла
    
    Args:
        name_report: Название отчета (UT_IZMPORUPLNPORG)
        kpp_kontur: КПП Контур (997750001)
        kod_no: Код налогового органа
        inn: ИНН
        date_xml: Дата в формате yyyymmdd
        guid: GUID
        
    Returns:
        Tuple[str, str]: (NameIdGXml, FullNameXml)
    """
    kpp_prefix = kpp_kontur[:4]
    name_id = f"{name_report}_{kpp_prefix}_{kod_no}_{inn}{kpp_kontur}_{date_xml}_{guid}"
    full_name = f"{name_id}.xml"
    
    print(f"[common] Сгенерировано имя XML: {full_name}")
    return name_id, full_name


def generate_guid() -> str:
    """
    Генерирует GUID для имени XML файла.
    
    Returns:
        str: GUID в формате без фигурных скобок
    """
    guid = str(uuid.uuid4())
    print(f"[common] Сгенерирован GUID: {guid}")
    return guid


def filter_pivot_data_for_102_103(data: List[Dict], subject_rf: int, kpp_old: str) -> List[Dict]:
    """
    Фильтрует данные для PrReason = "102" или "103" (Уведомление 1).
    
    Фильтры:
    1. "Код объекта ConvStr" = subject_rf (оставляем только этот)
    2. "КПП ConvStr" <> kpp_old (исключаем этот КПП)
    3. "Дата снятия с учета ОП" = blank (уже отфильтровано в create_pivot_data)
    
    Args:
        data: Список словарей с данными
        subject_rf: Код субъекта РФ
        kpp_old: КПП старого ответственного (исключаем) - строка для сохранения ведущих нулей
        
    Returns:
        List[Dict]: Отфильтрованные данные
    """
    print(f"[common] Фильтрация данных для PrReason 102/103")
    print(f"[common] Фильтр: Код субъекта = {subject_rf}, КПП <> {kpp_old}")
    
    filtered = []
    for row in data:
        kod_subject = row.get("Код объекта ConvStr") or row.get("код субъекта")
        kpp = row.get("КПП ConvStr") or row.get("кпп")
        
        # Фильтр 1: Код субъекта должен совпадать
        if kod_subject and str(kod_subject) == str(subject_rf):
            # Фильтр 2: КПП не должен совпадать с kpp_old
            if kpp and str(kpp) != str(kpp_old):
                filtered.append(row)
                print(f"[common] Строка прошла фильтр: Код субъекта={kod_subject}, КПП={kpp}")
    
    print(f"[common] После фильтрации: {len(filtered)} строк из {len(data)}")
    
    if len(filtered) == 0:
        raise ValueError("С текущими настройками нет отфильтрованных данных")
    
    return filtered


def filter_pivot_data_for_202_203(data: List[Dict], subject_rf: int, kod_no_op: str, 
                                   tax_date: Optional[datetime] = None,
                                   subject_output: bool = True) -> List[Dict]:
    """
    Фильтрует данные для PrReason = "202" или "203" (Уведомление 2).
    
    Фильтры:
    1. "Код объекта ConvStr" = subject_rf (оставляем только этот) - только если subject_output = True
    2. "Код налогового органа ConvStr" <> kod_no_op (исключаем этот код НО)
    3. "Дата снятия с учета ОП" = blank
    4. Для 202 при включенной дате и выключенном subject_output: фильтр по кварталу даты регистрации
    
    Args:
        data: Список словарей с данными
        subject_rf: Код субъекта РФ
        kod_no_op: Код налогового органа ответственного подразделения (исключаем)
        tax_date: Дата изменения порядка уплаты (для фильтра по кварталу для 202)
        subject_output: Вывод данных в рамках одного субъекта
        
    Returns:
        List[Dict]: Отфильтрованные данные
    """
    print(f"[common] Фильтрация данных для PrReason 202/203")
    print(f"[common] Фильтр: Код субъекта = {subject_rf}, Код НО <> {kod_no_op}, subject_output = {subject_output}")
    if tax_date:
        tax_quarter = (tax_date.month + 2) // 3
        tax_year = tax_date.year
        print(f"[common] Фильтр по кварталу: tax_date = {tax_date}, год = {tax_year}, квартал = {tax_quarter}")
    
    filtered = []
    for row in data:
        kod_subject = row.get("Код объекта ConvStr") or row.get("код субъекта")
        kod_no = row.get("Код налогового органа ConvStr") or row.get("код налогового органа")
        
        # Фильтр 1: Код субъекта должен совпадать (только если subject_output = True)
        if subject_output:
            if not (kod_subject and str(kod_subject) == str(subject_rf)):
                continue
        
        # Фильтр 2: Код НО не должен совпадать с kod_no_op
        if not (kod_no and str(kod_no) != str(kod_no_op)):
            continue
        
        # Фильтр 3: Для 202 при указанной дате - фильтр по кварталу даты создания ОП
        # Фильтрация применяется всегда, когда указана дата, независимо от галочек
        if tax_date:
            # Используем уже вычисленные поля "Год создания ОП" и "Квартал создания ОП"
            # если они есть, иначе вычисляем из "дата создание оп"
            creation_year = row.get("Год создания ОП")
            creation_quarter = row.get("Квартал создания ОП")
            
            if creation_year is None or creation_quarter is None:
                # Если поля не вычислены, вычисляем из даты
                date_creation = row.get("дата создание оп")
                if date_creation:
                    try:
                        if isinstance(date_creation, datetime):
                            date_creation_obj = date_creation
                        elif isinstance(date_creation, str):
                            date_creation_obj = None
                            for fmt in ["%Y-%m-%d", "%d.%m.%Y", "%Y/%m/%d"]:
                                try:
                                    date_creation_obj = datetime.strptime(date_creation, fmt)
                                    break
                                except ValueError:
                                    continue
                            if date_creation_obj is None:
                                continue
                        else:
                            continue
                        
                        creation_year = date_creation_obj.year
                        creation_quarter = (date_creation_obj.month + 2) // 3
                    except Exception as e:
                        print(f"[common] Ошибка обработки даты регистрации: {e}")
                        continue
                else:
                    # Если дата создания ОП отсутствует, пропускаем запись
                    continue
            
            # Проверяем, что дата создания ОП попадает в тот же квартал, что и tax_date
            tax_quarter = (tax_date.month + 2) // 3
            tax_year = tax_date.year
            
            if not (creation_year == tax_year and creation_quarter == tax_quarter):
                print(f"[common] Строка не прошла фильтр по кварталу: дата создания ОП (год={creation_year}, квартал={creation_quarter}) не совпадает с tax_date (год={tax_year}, квартал={tax_quarter})")
                continue
            else:
                print(f"[common] Строка прошла фильтр по кварталу: дата создания ОП (год={creation_year}, квартал={creation_quarter}) совпадает с tax_date (год={tax_year}, квартал={tax_quarter})")
        
        filtered.append(row)
        print(f"[common] Строка прошла фильтр: Код субъекта={kod_subject}, Код НО={kod_no}")
    
    print(f"[common] После фильтрации: {len(filtered)} строк из {len(data)}")
    
    if len(filtered) == 0:
        raise ValueError("С текущими настройками нет отфильтрованных данных")
    
    return filtered


def filter_pivot_data_for_204(data: List[Dict], subject_rf: Optional[int], 
                              tax_date: Optional[datetime]) -> List[Dict]:
    """
    Фильтрует данные для PrReason = "204" (Уведомление 2 с причиной 04).
    
    Фильтры:
    1. Если subject_output = True: "Код объекта ConvStr" = subject_rf
    2. "Год создания ОП" = год из tax_date
    3. "Квартал создания ОП" = квартал из tax_date
    4. "Дата снятия с учета ОП" = blank
    
    Args:
        data: Список словарей с данными
        subject_rf: Код субъекта РФ (если subject_output = True)
        tax_date: Дата изменения порядка уплаты (для фильтра по году и кварталу)
        
    Returns:
        List[Dict]: Отфильтрованные данные
    """
    print(f"[common] Фильтрация данных для PrReason 204")
    
    filtered = data.copy()
    
    # Фильтр 1: По субъекту РФ (если указан)
    if subject_rf is not None:
        filtered = [row for row in filtered 
                   if (row.get("Код объекта ConvStr") or row.get("код субъекта")) 
                   and str(row.get("Код объекта ConvStr") or row.get("код субъекта")) == str(subject_rf)]
        print(f"[common] После фильтра по субъекту РФ {subject_rf}: {len(filtered)} строк")
    
    # Фильтр 2 и 3: По году и кварталу из tax_date
    if tax_date:
        if isinstance(tax_date, str):
            try:
                tax_date = datetime.strptime(tax_date, "%d.%m.%Y")
            except:
                try:
                    tax_date = datetime.strptime(tax_date, "%Y-%m-%d")
                except:
                    print(f"[common] Предупреждение: не удалось распарсить дату: {tax_date}")
                    tax_date = None
        
        if tax_date and isinstance(tax_date, datetime):
            target_year = tax_date.year
            target_quarter = (tax_date.month + 2) // 3
            
            unique_years = set()
            unique_quarters = set()
            for row in filtered:
                year = row.get("Год создания ОП")
                quarter = row.get("Квартал создания ОП")
                if year is not None:
                    unique_years.add(year)
                if quarter is not None:
                    unique_quarters.add(quarter)
            
            if unique_years or unique_quarters:
                print(f"[common] В данных найдены годы создания ОП: {sorted(unique_years)}")
                print(f"[common] В данных найдены кварталы создания ОП: {sorted(unique_quarters)}")
            else:
                print(f"[common] ВНИМАНИЕ: В данных отсутствуют поля 'Год создания ОП' или 'Квартал создания ОП'")
            
            filtered = [row for row in filtered 
                       if row.get("Год создания ОП") == target_year
                       and row.get("Квартал создания ОП") == target_quarter]
            print(f"[common] После фильтра по году {target_year} и кварталу {target_quarter}: {len(filtered)} строк")
    
    if len(filtered) == 0:
        raise ValueError("С текущими настройками нет отфильтрованных данных")
    
    return filtered


def filter_pivot_data_for_402_403(data: List[Dict], subject_rf: int, kpp_old: str) -> List[Dict]:
    """
    Фильтрует данные для PrReason = "402" или "403" (Уведомление 4).
    
    Использует ту же логику фильтрации, что и для 102/103.
    
    Args:
        data: Список словарей с данными
        subject_rf: Код субъекта РФ
        kpp_old: КПП старого ответственного (исключаем) - строка для сохранения ведущих нулей
        
    Returns:
        List[Dict]: Отфильтрованные данные
    """
    print(f"[common] Фильтрация данных для PrReason 402/403")
    return filter_pivot_data_for_102_103(data, subject_rf, kpp_old)
