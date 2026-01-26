from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional
from .xml_generator import fill_xml_template, generate_xml_file
from .common import generate_guid, generate_xml_filename
from .resource_path import resource_path


def generate_xml_1(data_dict: Dict,
                  org_info: Dict,
                  responsible_division: Dict,
                  intermediate_data: List[Dict],
                  xml_filename_parts: Dict,
                  log_callback) -> None:
    log_callback("[xml_1] Начало генерации XML для Уведомления 1")
    
    pr_reason = f"{data_dict['notification_composition']}{data_dict['notification_reason']}"
    log_callback(f"[xml_1] PrReason: {pr_reason}")
    
    # Путь к шаблону XML (из data_dict или fallback на resource_path)
    xml_folder = data_dict.get("xml_folder")
    if xml_folder:
        template_path = Path(xml_folder) / "xml_Уведомление-1.xml"
    else:
        template_path = resource_path("xml/xml_Уведомление-1.xml")
    
    if not template_path.exists():
        log_callback(f"[xml_1] ОШИБКА: Шаблон XML не найден: {template_path}")
        return
    
    from .common import filter_pivot_data_for_102_103
    
    try:
        filtered_data = filter_pivot_data_for_102_103(
            intermediate_data,
            data_dict.get("subject_rf", 0),
            data_dict.get("kpp_old", "")
        )
        log_callback(f"[xml_1] Отфильтровано {len(filtered_data)} записей")
    except ValueError as e:
        log_callback(f"[xml_1] ОШИБКА фильтрации данных: {e}")
        return
    
    # Генерируем имя файла
    name_id_xml = xml_filename_parts.get("name_id")
    full_name_xml = xml_filename_parts.get("full_name")
    
    if not name_id_xml or not full_name_xml:
        # Генерируем имя файла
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
        log_callback(f"[xml_1] Сгенерировано имя файла: {full_name_xml}")
    
    # Путь для сохранения XML
    export_folder = Path(data_dict.get("export_folder", "."))
    output_path = export_folder / full_name_xml
    
    # Заполняем XML шаблон
    try:
        root = fill_xml_template(
            template_path=template_path,
            org_info=org_info,
            data_dict=data_dict,
            filtered_data=filtered_data,
            responsible_division=responsible_division,
            pr_reason=pr_reason,
            name_id_xml=name_id_xml,
            kod_no_op=responsible_division.get("код налогового органа", ""),
            kod_no_cur=None,
            date_izm=None,
            reg_kod=None
        )
        log_callback("[xml_1] XML шаблон заполнен")
    except Exception as e:
        log_callback(f"[xml_1] ОШИБКА заполнения шаблона: {e}")
        import traceback
        log_callback(f"[xml_1] Трассировка: {traceback.format_exc()}")
        return
    
    # Генерируем XML файл
    try:
        generate_xml_file(root, output_path)
        log_callback(f"[xml_1] XML файл успешно создан: {output_path}")
    except Exception as e:
        log_callback(f"[xml_1] ОШИБКА генерации XML файла: {e}")
        import traceback
        log_callback(f"[xml_1] Трассировка: {traceback.format_exc()}")
        return
    
    log_callback("[xml_1] Генерация XML для Уведомления 1 завершена успешно")
