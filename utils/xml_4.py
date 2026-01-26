from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional
from .xml_generator import fill_xml_template, generate_xml_file
from .common import generate_guid, generate_xml_filename
from .resource_path import resource_path


def generate_xml_4(data_dict: Dict,
                  org_info: Dict,
                  responsible_division: Dict,
                  intermediate_data: List[Dict],
                  xml_filename_parts: Dict,
                  log_callback) -> None:
    log_callback("[xml_4] Начало генерации XML для Уведомления 4")
    
    pr_reason = f"{data_dict['notification_composition']}{data_dict['notification_reason']}"
    log_callback(f"[xml_4] PrReason: {pr_reason}")
    
    # Путь к шаблону XML (из data_dict или fallback на resource_path)
    # Содержит оба блока: Уведомление1 и Уведомление2
    xml_folder = data_dict.get("xml_folder")
    if xml_folder:
        template_path = Path(xml_folder) / "xml_Уведомление-4.xml"
    else:
        template_path = resource_path("xml/xml_Уведомление-4.xml")
    
    if not template_path.exists():
        log_callback(f"[xml_4] ОШИБКА: Шаблон XML не найден: {template_path}")
        return
    
    from .common import create_pivot_data
    
    # Для Уведомления 1 в составе Уведомления 4 должны быть ВСЕ подразделения в регионе,
    # включая новое ответственное подразделение
    try:
        pivot_data = create_pivot_data(intermediate_data)
        subject_rf = data_dict.get("subject_rf", 0)
        
        # Фильтруем по региону: все подразделения с Код субъекта = subject_rf
        filtered_data_1 = []
        for row in pivot_data:
            kod_subject = row.get("Код объекта ConvStr") or row.get("код субъекта")
            if kod_subject and str(kod_subject) == str(subject_rf):
                filtered_data_1.append(row)
        
        log_callback(f"[xml_4] Отфильтровано {len(filtered_data_1)} записей для Уведомления 1 (все подразделения в регионе {subject_rf})")
    except ValueError as e:
        log_callback(f"[xml_4] ОШИБКА фильтрации данных для Уведомления 1: {e}")
        return
    
    # Перефильтровываем данные для Уведомления 2
    # Для Уведомления 2 в составе Уведомления 4 должны быть только КПП старого ответственного
    # которые находятся в том же налоговом органе, что и новое ответственное подразделение
    try:
        kod_no_op = responsible_division.get("код налогового органа", "")
        kpp_otv_op = responsible_division.get("кпп", "")
        kpp_old = data_dict.get("kpp_old", "")
        
        log_callback(f"[xml_4] Фильтрация для Уведомления 2: Код НО = {kod_no_op}, КПП <> {kpp_otv_op}, КПП = {kpp_old}")
        
        # Фильтруем: Код НО = KodNOOP, КПП <> KPPOtvOP, КПП = kpp_old
        filtered_data_2 = []
        for row in pivot_data:
            kod_no = row.get("Код налогового органа ConvStr") or row.get("код налогового органа", "")
            kpp = row.get("КПП ConvStr") or row.get("кпп", "")
            
            if (kod_no and str(kod_no) == str(kod_no_op) and 
                kpp and str(kpp) != str(kpp_otv_op) and 
                kpp and str(kpp) == str(kpp_old)):
                filtered_data_2.append(row)
                log_callback(f"[xml_4] Строка прошла фильтр для Уведомления 2: Код НО={kod_no}, КПП={kpp}")
        
        log_callback(f"[xml_4] Отфильтровано {len(filtered_data_2)} записей для Уведомления 2 (КПП старого ответственного в НО {kod_no_op})")
    except Exception as e:
        log_callback(f"[xml_4] ОШИБКА фильтрации данных для Уведомления 2: {e}")
        return
    
    # Генерируем имя файла
    name_id_xml = xml_filename_parts.get("name_id")
    full_name_xml = xml_filename_parts.get("full_name")
    
    if not name_id_xml or not full_name_xml:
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
        log_callback(f"[xml_4] Сгенерировано имя файла: {full_name_xml}")
    
    # Путь для сохранения XML
    export_folder = Path(data_dict.get("export_folder", "."))
    output_path = export_folder / full_name_xml
    
    # Заполняем XML шаблон
    # Для Уведомления 4 нужно заполнить оба блока: Уведомление1 и Уведомление2
    try:
        root = fill_xml_template(
            template_path=template_path,
            org_info=org_info,
            data_dict=data_dict,
            filtered_data=filtered_data_1,
            responsible_division=responsible_division,
            pr_reason="403",  # Используем реальный pr_reason для правильной обработки даты
            name_id_xml=name_id_xml,
            kod_no_op=responsible_division.get("код налогового органа", ""),
            kod_no_cur=None,
            date_izm=None,
            reg_kod=None
        )
        log_callback("[xml_4] Блок Уведомление1 заполнен")
        
        # Уведомление2
        from .xml_generator import fill_notification_2
        fill_notification_2(
            root=root,
            data_dict=data_dict,
            filtered_data=filtered_data_2,
            responsible_division=responsible_division,
            pr_reason="403",  # Используем реальный pr_reason для правильной обработки даты
            kod_no_cur=responsible_division.get("код налогового органа", ""),
            date_izm=None,
            reg_kod=None
        )
        log_callback("[xml_4] Блок Уведомление2 заполнен")
        log_callback("[xml_4] XML шаблон заполнен полностью")
    except Exception as e:
        log_callback(f"[xml_4] ОШИБКА заполнения шаблона: {e}")
        import traceback
        log_callback(f"[xml_4] Трассировка: {traceback.format_exc()}")
        return
    
    # Генерируем XML файл с Уведомлением 1 и Уведомлением 2 для НО нового ответственного
    try:
        generate_xml_file(root, output_path)
        log_callback(f"[xml_4] XML файл успешно создан: {output_path}")
    except Exception as e:
        log_callback(f"[xml_4] ОШИБКА генерации XML файла: {e}")
        import traceback
        log_callback(f"[xml_4] Трассировка: {traceback.format_exc()}")
        return
    
    # Теперь формируем отдельные файлы Уведомления 2 для других налоговых органов в регионе
    # (кроме того, где новое ответственное подразделение)
    from .xml_generator import group_data_by_tax_office
    
    try:
        # Фильтруем данные для других НО: Код субъекта = subject_rf, Код НО <> kod_no_op
        kod_no_op = responsible_division.get("код налогового органа", "")
        subject_rf = data_dict.get("subject_rf", 0)
        
        filtered_data_other_no = []
        for row in pivot_data:
            kod_subject = row.get("Код объекта ConvStr") or row.get("код субъекта")
            kod_no = row.get("Код налогового органа ConvStr") or row.get("код налогового органа", "")
            
            if (kod_subject and str(kod_subject) == str(subject_rf) and
                kod_no and str(kod_no) != str(kod_no_op)):
                filtered_data_other_no.append(row)
        
        if filtered_data_other_no:
            log_callback(f"[xml_4] Найдено {len(filtered_data_other_no)} записей для других налоговых органов")
            
            # Группируем по налоговым органам (только по коду НО, без учета даты)
            # Один файл на один налоговый орган
            grouped_data = group_data_by_tax_office(filtered_data_other_no, date_enabled=False)
            log_callback(f"[xml_4] Данные сгруппированы в {len(grouped_data)} групп по налоговым органам")
            
            # Генерируем отдельный файл Уведомления 2 для каждого налогового органа
            files_created = 0
            for group_key, group_data in grouped_data.items():
                kod_no_cur = group_key.split("_")[0] if "_" in group_key else group_key
                log_callback(f"[xml_4] Формирование Уведомления 2 для НО {kod_no_cur} ({len(group_data)} КПП)")
                
                # Генерируем имя файла для этого налогового органа
                inn = org_info.get("inn", "")
                kpp_kontur = org_info.get("kpp", "")
                date_xml = datetime.now().strftime("%Y%m%d")
                guid = generate_guid()
                
                name_id_xml_other, full_name_xml_other = generate_xml_filename(
                    "UT_IZMPORUPLNPORG",
                    kpp_kontur,
                    kod_no_cur,
                    inn,
                    date_xml,
                    guid
                )
                
                output_path_other = export_folder / full_name_xml_other
                
                # Заполняем XML шаблон только для Уведомления 2
                from .xml_generator import fill_xml_template
                template_path_2 = Path(xml_folder) / "xml_Уведомление-2.xml" if xml_folder else resource_path("xml/xml_Уведомление-2.xml")
                
                if not template_path_2.exists():
                    log_callback(f"[xml_4] ОШИБКА: Шаблон XML не найден: {template_path_2}")
                    continue
                
                try:
                    root_other = fill_xml_template(
                        template_path=template_path_2,
                        org_info=org_info,
                        data_dict=data_dict,
                        filtered_data=group_data,
                        responsible_division=responsible_division,
                        pr_reason="203",  # Используем 203 для формирования отдельного Уведомления 2
                        name_id_xml=name_id_xml_other,
                        kod_no_op=responsible_division.get("код налогового органа", ""),
                        kod_no_cur=kod_no_cur,
                        date_izm=None,
                        reg_kod=None
                    )
                    
                    generate_xml_file(root_other, output_path_other)
                    log_callback(f"[xml_4] XML файл Уведомления 2 для НО {kod_no_cur} успешно создан: {output_path_other}")
                    files_created += 1
                except Exception as e:
                    log_callback(f"[xml_4] ОШИБКА генерации XML файла для НО {kod_no_cur}: {e}")
                    import traceback
                    log_callback(f"[xml_4] Трассировка: {traceback.format_exc()}")
                    continue
            
            log_callback(f"[xml_4] Создано {files_created} дополнительных файлов Уведомления 2 для других налоговых органов")
        else:
            log_callback("[xml_4] Нет данных для других налоговых органов")
    
    except Exception as e:
        log_callback(f"[xml_4] ОШИБКА при формировании файлов для других налоговых органов: {e}")
        import traceback
        log_callback(f"[xml_4] Трассировка: {traceback.format_exc()}")
    
    log_callback("[xml_4] Генерация XML для Уведомления 4 завершена успешно")
