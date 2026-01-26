from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional, Callable
from . import xml_1, xml_2, xml_4
from .common import (
    open_db_file,
    find_column_headers,
    extract_data_to_intermediate,
    process_intermediate_data,
    find_responsible_division,
    create_pivot_data,
    generate_xml_filename,
    generate_guid
)


def process_data(data_dict: dict, log_callback: Optional[Callable] = None) -> None:
    """
    Основная функция-диспетчер для обработки данных из GUI.

    Args:
        data_dict: Словарь с данными из GUI, содержащий:
            - notification_composition: str - Признак состава уведомления ("1", "2", "4")
            - notification_reason: str - Причина предоставления ("02", "03", "04")
            - date_enabled: bool - Флажок включения даты
            - tax_date: str | None - Дата в формате "ДД.ММ.ГГГГ"
            - subject_output: bool - Флажок вывода в рамках одного субъекта
            - subject_rf: int - Субъект РФ
            - oktmo_new: int - ОКТМО нового ответственного
            - kpp_old: str - КПП старого ответственного (строка для сохранения ведущих нулей)
            - advance_first: int - Первый авансовый платеж
            - advance_second: int - Второй авансовый платеж
            - advance_third: int - Третий авансовый платеж
            - export_folder: str - Папка для выгрузки XML
            - db_file: str - Путь к файлу базы данных ОП
            - db_password: str - Пароль для защищенного листа
            - org_info: dict - Данные организации
        log_callback: Функция для логирования (опционально)
    """
    if log_callback is None:
        log_callback = print
    
    log_callback("=" * 80)
    log_callback("[dispetcher] Начало обработки данных")
    log_callback("=" * 80)
    
    notification_composition = data_dict["notification_composition"]
    notification_reason = data_dict["notification_reason"]
    pr_reason = f"{notification_composition}{notification_reason}"
    
    log_callback(f"[dispetcher] PrReason: {pr_reason}")
    log_callback(f"[dispetcher] Признак состава: {data_dict.get('notification_composition_text', '')}")
    log_callback(f"[dispetcher] Причина: {notification_reason}")
    
    # Получаем данные организации
    org_info = data_dict.get("org_info", {})
    if not org_info:
        log_callback("[dispetcher] ОШИБКА: Данные организации отсутствуют")
        return
    
    # Открываем файл базы данных ОП
    db_file = data_dict.get("db_file")
    db_password = data_dict.get("db_password", "")
    
    if not db_file:
        log_callback("[dispetcher] ОШИБКА: Путь к файлу базы данных не указан")
        return
    
    try:
        wb, sh_bd_op = open_db_file(db_file, db_password)
        log_callback(f"[dispetcher] Файл базы данных открыт: {Path(db_file).name}")
    except Exception as e:
        log_callback(f"[dispetcher] ОШИБКА открытия файла базы данных: {e}")
        return
    
    try:
        # Находим заголовки колонок
        column_headers = find_column_headers(sh_bd_op)
        log_callback(f"[dispetcher] Найдено колонок: {len(column_headers)}")
        
        # Извлекаем данные в промежуточную структуру
        intermediate_data = extract_data_to_intermediate(sh_bd_op, column_headers)
        log_callback(f"[dispetcher] Извлечено строк данных: {len(intermediate_data)}")
        
        # Обрабатываем промежуточные данные
        processed_data, column_indices = process_intermediate_data(
            intermediate_data,
            data_dict.get("subject_rf")
        )
        log_callback(f"[dispetcher] Обработано строк: {len(processed_data)}")
        
        # Создаем сводную таблицу (фильтр по "Дата снятия с учета ОП" = blank)
        pivot_data = create_pivot_data(processed_data)
        log_callback(f"[dispetcher] Данные сводной таблицы: {len(pivot_data)} строк")
        
        # Находим ответственное подразделение
        subject_rf = data_dict.get("subject_rf", 0)
        if subject_rf:
            try:
                responsible_division = find_responsible_division(
                    sh_bd_op,
                    intermediate_data,  # Используем исходные промежуточные данные, а не обработанные
                    column_headers,
                    subject_rf
                )
                if not responsible_division:
                    log_callback("[dispetcher] ОШИБКА: Ответственное подразделение не найдено")
                    return
                log_callback(f"[dispetcher] Найдено ответственное подразделение: {responsible_division.get('наименование', '')[:50]}...")
            except Exception as e:
                log_callback(f"[dispetcher] ОШИБКА поиска ответственного подразделения: {e}")
                return
        else:
            log_callback("[dispetcher] ОШИБКА: Субъект РФ не указан")
            return
        
        # Генерируем имя XML файла (базовое, может быть переопределено в модулях)
        inn = org_info.get("inn", "")
        kpp_kontur = org_info.get("kpp", "")
        kod_no_op = responsible_division.get("код налогового органа", "")
        date_xml = datetime.now().strftime("%Y%m%d")
        guid = generate_guid()
        
        name_id_xml, full_name_xml = generate_xml_filename(
            "UT_IZMPORUPLNPORG",
            kpp_kontur,
            kod_no_op,
            inn,
            date_xml,
            guid
        )
        
        xml_filename_parts = {
            "name_id": name_id_xml,
            "full_name": full_name_xml
        }
        log_callback(f"[dispetcher] Сгенерировано базовое имя XML: {full_name_xml}")
        
        # Распределяем обработку по модулям
        if pr_reason in ["102", "103"]:
            # Уведомление 1
            log_callback("[dispetcher] Направление в модуль xml_1 (Уведомление 1)")
            xml_1.generate_xml_1(
                data_dict=data_dict,
                org_info=org_info,
                responsible_division=responsible_division,
                intermediate_data=pivot_data,
                xml_filename_parts=xml_filename_parts,
                log_callback=log_callback
            )
            
        elif pr_reason in ["202", "203", "204"]:
            # Уведомление 2
            log_callback("[dispetcher] Направление в модуль xml_2 (Уведомление 2)")
            xml_2.generate_xml_2(
                data_dict=data_dict,
                org_info=org_info,
                responsible_division=responsible_division,
                intermediate_data=pivot_data,
                xml_filename_parts=xml_filename_parts,
                log_callback=log_callback
            )
            
        elif pr_reason in ["402", "403"]:
            # Уведомление 4
            log_callback("[dispetcher] Направление в модуль xml_4 (Уведомление 4)")
            xml_4.generate_xml_4(
                data_dict=data_dict,
                org_info=org_info,
                responsible_division=responsible_division,
                intermediate_data=pivot_data,
                xml_filename_parts=xml_filename_parts,
                log_callback=log_callback
            )
            
        else:
            log_callback(f"[dispetcher] ОШИБКА: Неподдерживаемый PrReason: {pr_reason}")
            return
        
    except Exception as e:
        log_callback(f"[dispetcher] КРИТИЧЕСКАЯ ОШИБКА: {e}")
        import traceback
        log_callback(f"[dispetcher] Трассировка: {traceback.format_exc()}")
    finally:
        if wb:
            wb.close()
            log_callback("[dispetcher] Файл базы данных закрыт")
    
    log_callback("=" * 80)
    log_callback("[dispetcher] Обработка данных завершена")
    log_callback("=" * 80)
