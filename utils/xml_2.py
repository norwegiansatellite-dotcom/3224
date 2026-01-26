from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional
from .xml_generator import fill_xml_template, generate_xml_file, group_data_by_tax_office
from .common import generate_guid, generate_xml_filename
from .resource_path import resource_path


def generate_xml_2(data_dict: Dict,
                  org_info: Dict,
                  responsible_division: Dict,
                  intermediate_data: List[Dict],
                  xml_filename_parts: Dict,
                  log_callback) -> None:
    log_callback("[xml_2] Начало генерации XML для Уведомления 2")
    
    pr_reason = f"{data_dict['notification_composition']}{data_dict['notification_reason']}"
    log_callback(f"[xml_2] PrReason: {pr_reason}")
    
    # Путь к шаблону XML (из data_dict или fallback на resource_path)
    xml_folder = data_dict.get("xml_folder")
    if xml_folder:
        template_path = Path(xml_folder) / "xml_Уведомление-2.xml"
    else:
        template_path = resource_path("xml/xml_Уведомление-2.xml")
    
    if not template_path.exists():
        log_callback(f"[xml_2] ОШИБКА: Шаблон XML не найден: {template_path}")
        return
    
    from .common import filter_pivot_data_for_202_203, filter_pivot_data_for_204
    
    try:
        if pr_reason == "204":
            # Проверяем, включена ли фильтрация по дате
            date_enabled = data_dict.get("date_enabled", False)
            
            # Если date_enabled = False, не передаем tax_date в фильтрацию
            # (фильтрация по дате не применяется)
            tax_date_for_filter = None
            if date_enabled:
                tax_date = data_dict.get("tax_date")
                if tax_date and isinstance(tax_date, str):
                    try:
                        tax_date_for_filter = datetime.strptime(tax_date, "%d.%m.%Y")
                    except:
                        pass
                elif tax_date and isinstance(tax_date, datetime):
                    tax_date_for_filter = tax_date
            
            # Всегда передаем subject_rf, если он указан, независимо от subject_output
            # subject_output влияет только на то, какой код региона будет в XML, но фильтрация должна быть по указанному региону
            subject_rf = data_dict.get("subject_rf", 0)
            subject_rf_for_filter = subject_rf if subject_rf and subject_rf != 0 else None
            filtered_data = filter_pivot_data_for_204(
                intermediate_data,
                subject_rf_for_filter,
                tax_date_for_filter
            )
        else:
            # Для 202: если указана дата, передаем tax_date для фильтрации по кварталу
            # Фильтрация по кварталу применяется всегда, когда указана дата, независимо от галочек
            tax_date_for_filter = None
            if pr_reason == "202":
                tax_date = data_dict.get("tax_date")
                if tax_date:
                    if isinstance(tax_date, str):
                        try:
                            tax_date_for_filter = datetime.strptime(tax_date, "%d.%m.%Y")
                            log_callback(f"[xml_2] Для 202 указана дата: {tax_date}, будет применена фильтрация по кварталу")
                        except Exception as e:
                            log_callback(f"[xml_2] Ошибка парсинга даты {tax_date}: {e}")
                    elif isinstance(tax_date, datetime):
                        tax_date_for_filter = tax_date
                        log_callback(f"[xml_2] Для 202 указана дата: {tax_date}, будет применена фильтрация по кварталу")
            
            filtered_data = filter_pivot_data_for_202_203(
                intermediate_data,
                data_dict.get("subject_rf", 0),
                responsible_division.get("код налогового органа", ""),
                tax_date=tax_date_for_filter,
                subject_output=data_dict.get("subject_output", True)
            )
        log_callback(f"[xml_2] Отфильтровано {len(filtered_data)} записей")
    except ValueError as e:
        log_callback(f"[xml_2] ОШИБКА фильтрации данных: {e}")
        return
    
    # Группируем данные по налоговым органам
    # Для 203: группировка только по коду НО (все КПП одного НО в одном файле)
    # Для 204: группировка по коду НО + дате (если date_enabled)
    date_enabled = data_dict.get("date_enabled", False)
    group_by_date = (pr_reason == "204" and date_enabled)
    grouped_data = group_data_by_tax_office(filtered_data, date_enabled=group_by_date)
    
    if not grouped_data:
        log_callback("[xml_2] ОШИБКА: Нет данных для генерации XML")
        return
    
    # Путь для сохранения XML
    export_folder = Path(data_dict.get("export_folder", "."))
    
    # Генерируем XML файл для каждой группы (налогового органа)
    files_created = 0
    for group_key, group_data in grouped_data.items():
        log_callback(f"[xml_2] Обработка группы налогового органа: {group_key} ({len(group_data)} записей)")
        
        # Извлекаем код НО из ключа группы
        kod_no_cur = group_key.split("_")[0] if "_" in group_key else group_key
        
        # Для 204 извлекаем дату изменения из первой записи группы
        date_izm = None
        reg_kod = None
        if pr_reason == "204":
            first_row = group_data[0]
            date_izm = first_row.get("дата создание оп")
            if date_izm and isinstance(date_izm, str):
                try:
                    date_izm = datetime.strptime(date_izm, "%Y-%m-%d")
                except:
                    try:
                        date_izm = datetime.strptime(date_izm, "%d.%m.%Y")
                    except:
                        pass
            
            # Если subject_output = False, определяем код региона
            # НО: если subject_rf указан в GUI, он будет использован в xml_generator.py
            # Здесь мы вычисляем reg_kod только как fallback, если subject_rf не указан
            if not data_dict.get("subject_output", False):
                subject_rf = data_dict.get("subject_rf", 0)
                
                # Если subject_rf не указан в GUI, вычисляем reg_kod из данных
                if not subject_rf or subject_rf == 0:
                    # Сначала пробуем взять из поля "код субъекта"
                    reg_kod = first_row.get("Код объекта ConvStr") or first_row.get("код субъекта", "")
                    
                    # Если не нашли, извлекаем код региона из КПП (первые две цифры)
                    if not reg_kod:
                        kpp = first_row.get("КПП ConvStr") or first_row.get("кпп", "")
                        if kpp:
                            kpp_str = str(kpp).strip()
                            # КПП имеет формат: первые 2 цифры - код региона
                            if len(kpp_str) >= 2 and kpp_str[:2].isdigit():
                                reg_kod = kpp_str[:2]
                                log_callback(f"[xml_2] Код региона извлечен из КПП: {reg_kod} (КПП={kpp_str})")
                else:
                    # Если subject_rf указан, не вычисляем reg_kod - он не будет использован
                    reg_kod = None
                    log_callback(f"[xml_2] subject_rf={subject_rf} указан в GUI, reg_kod не вычисляется")
                
        # Генерируем имя файла для этого налогового органа
        inn = org_info.get("inn", "")
        kpp_kontur = org_info.get("kpp", "")
        date_xml = datetime.now().strftime("%Y%m%d")
        guid = generate_guid()
        
        name_id_xml, full_name_xml = generate_xml_filename(
            "UT_IZMPORUPLNPORG",
            kpp_kontur,
            kod_no_cur,
            inn,
            date_xml,
            guid
        )
        log_callback(f"[xml_2] Сгенерировано имя файла: {full_name_xml}")
        
        output_path = export_folder / full_name_xml
        
        # Заполняем XML шаблон
        try:
            root = fill_xml_template(
                template_path=template_path,
                org_info=org_info,
                data_dict=data_dict,
                filtered_data=group_data,  # Используем данные только этой группы
                responsible_division=responsible_division,
                pr_reason=pr_reason,
                name_id_xml=name_id_xml,
                kod_no_op=responsible_division.get("код налогового органа", ""),
                kod_no_cur=kod_no_cur,
                date_izm=date_izm,
                reg_kod=str(reg_kod) if reg_kod else None
            )
            log_callback(f"[xml_2] XML шаблон заполнен для группы {group_key}")
        except Exception as e:
            log_callback(f"[xml_2] ОШИБКА заполнения шаблона для группы {group_key}: {e}")
            import traceback
            log_callback(f"[xml_2] Трассировка: {traceback.format_exc()}")
            continue
        
        # Генерируем XML файл
        try:
            generate_xml_file(root, output_path)
            log_callback(f"[xml_2] XML файл успешно создан: {output_path}")
            files_created += 1
        except Exception as e:
            log_callback(f"[xml_2] ОШИБКА генерации XML файла для группы {group_key}: {e}")
            import traceback
            log_callback(f"[xml_2] Трассировка: {traceback.format_exc()}")
            continue
    
    log_callback(f"[xml_2] Генерация XML для Уведомления 2 завершена. Создано файлов: {files_created}")
