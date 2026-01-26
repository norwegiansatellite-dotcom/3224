import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional


def fill_xml_template(template_path: Path, 
                     org_info: Dict,
                     data_dict: Dict,
                     filtered_data: List[Dict],
                     responsible_division: Optional[Dict],
                     pr_reason: str,
                     name_id_xml: str,
                     kod_no_op: Optional[str] = None,
                     kod_no_cur: Optional[str] = None,
                     date_izm: Optional[datetime] = None,
                     reg_kod: Optional[str] = None) -> ET.Element:
    """
    Args:
        template_path: Путь к XML шаблону
        org_info: Данные организации
        data_dict: Данные из GUI
        filtered_data: Отфильтрованные данные из базы
        responsible_division: Данные ответственного подразделения
        pr_reason: Причина (102, 103, 202, 203, 204, 402, 403)
        name_id_xml: Идентификатор файла XML
        kod_no_op: Код НО ответственного подразделения
        kod_no_cur: Код НО текущего (для уведомления 2)
        date_izm: Дата изменения (для 204)
        reg_kod: Код региона (для 204)
        
    Returns:
        ET.Element: Заполненное XML дерево
    """
    print(f"[xml_generator] Заполнение XML шаблона: {template_path.name}")
    print(f"[xml_generator] PrReason: {pr_reason}")
    
    try:
        with open(template_path, 'r', encoding='utf-8') as f:
            tree = ET.parse(f)
    except (UnicodeDecodeError, ET.ParseError):
        try:
            with open(template_path, 'r', encoding='windows-1251') as f:
                tree = ET.parse(f)
        except (UnicodeDecodeError, ET.ParseError):
            try:
                with open(template_path, 'r', encoding='utf-8', errors='replace') as f:
                    tree = ET.parse(f)
            except ET.ParseError:
                with open(template_path, 'r', encoding='windows-1251', errors='replace') as f:
                    tree = ET.parse(f)
    
    root = tree.getroot()
    
    # Константы из макроса
    NUM_KND = "1150082"
    VERS_FORM = "5.01"
    VERS_PROG = "RT_1.0.0"
    
    # Заполняем блок <Файл>
    file_elem = root.find(".//{*}Файл") or root
    if file_elem is not None:
        file_elem.set("ИдФайл", name_id_xml)
        file_elem.set("ВерсПрог", VERS_PROG)
        file_elem.set("ВерсФорм", VERS_FORM)
        print(f"[xml_generator] Заполнен блок <Файл>: ИдФайл={name_id_xml}, ВерсПрог={VERS_PROG}, ВерсФорм={VERS_FORM}")
    
    # Заполняем блок <Документ>
    doc_elem = root.find(".//{*}Документ")
    if doc_elem is not None:
        doc_elem.set("КНД", NUM_KND)
        doc_elem.set("ДатаДок", datetime.now().strftime("%Y-%m-%d"))
        
        if pr_reason in ["102", "103", "402", "403"]:
            kod_no = kod_no_op or ""
        elif pr_reason in ["202", "203", "204"]:
            kod_no = kod_no_cur or ""
        else:
            kod_no = ""
        doc_elem.set("КодНО", kod_no)
        print(f"[xml_generator] Заполнен блок <Документ>: КНД={NUM_KND}, КодНО={kod_no}")
    
    # Заполняем блок <СвНП>
    svnp_elem = root.find(".//{*}СвНП")
    if svnp_elem is not None:
        phone = org_info.get("phone", "")
        if phone and phone != "-" and phone != "":
            svnp_elem.set("Тлф", phone)
            print(f"[xml_generator] Заполнен блок <СвНП>: Тлф={phone}")
    
    # Заполняем блок <НПЮЛ>
    npul_elem = root.find(".//{*}НПЮЛ")
    if npul_elem is not None:
        npul_elem.set("НаимОрг", org_info.get("name_org", "").strip())
        npul_elem.set("ИННЮЛ", org_info.get("inn", "").strip())
        npul_elem.set("КПП", org_info.get("kpp", "").strip())
        print(f"[xml_generator] Заполнен блок <НПЮЛ>: НаимОрг={org_info.get('name_org', '')[:50]}...")
    
    # Заполняем блок <Подписант>
    podpisant_elem = root.find(".//{*}Подписант")
    if podpisant_elem is not None:
        podpisant_elem.set("ПрПодп", "2")
        print(f"[xml_generator] Заполнен блок <Подписант>: ПрПодп=2")
    
    # Заполняем блок <ФИО>
    fio_elem = root.find(".//{*}ФИО")
    if fio_elem is not None:
        fio_elem.set("Фамилия", org_info.get("surname", "").strip())
        fio_elem.set("Имя", org_info.get("first_name", "").strip())
        patronymic = org_info.get("patronymic", "")
        if patronymic and patronymic != "-" and patronymic != "":
            fio_elem.set("Отчество", patronymic.strip())
        print(f"[xml_generator] Заполнен блок <ФИО>")
    
    # Заполняем блок <СвПред>
    svpred_elem = root.find(".//{*}СвПред")
    if svpred_elem is not None:
        svpred_elem.set("НаимДок", org_info.get("power_of_attorney", "").strip())
        print(f"[xml_generator] Заполнен блок <СвПред>: НаимДок={org_info.get('power_of_attorney', '')[:50]}...")
    
    # Заполняем блок <УвИзмПорУплНПОрг>
    uvelem = root.find(".//{*}УвИзмПорУплНПОрг")
    if uvelem is not None:
        uvelem.set("ДатаУвед", datetime.now().strftime("%Y-%m-%d"))
        
        # ПрУвед зависит от признака состава
        notification_composition = data_dict.get("notification_composition", "1")
        if notification_composition == "1":
            pr_uved = "1"
        elif notification_composition == "2":
            pr_uved = "2"
        elif notification_composition == "4":
            pr_uved = "4"
        else:
            pr_uved = "1"
        uvelem.set("ПрУвед", pr_uved)
        
        # ПрПредУв - причина предоставления
        uvelem.set("ПрПредУв", data_dict.get("notification_reason", ""))
        print(f"[xml_generator] Заполнен блок <УвИзмПорУплНПОрг>: ПрУвед={pr_uved}, ПрПредУв={data_dict.get('notification_reason', '')}")
    
    # Заполняем блок <Уведомление1> (для 102, 103, 402, 403)
    if pr_reason in ["102", "103", "402", "403"]:
        fill_notification_1(root, data_dict, responsible_division, filtered_data, pr_reason)
    
    # Заполняем блок <Уведомление2> (для 202, 203, 204, 402, 403)
    if pr_reason in ["202", "203", "204", "402", "403"]:
        fill_notification_2(root, data_dict, filtered_data, responsible_division, 
                          pr_reason, kod_no_cur, date_izm, reg_kod)
    
    return root


def fill_notification_1(root: ET.Element, 
                       data_dict: Dict,
                       responsible_division: Optional[Dict],
                       filtered_data: List[Dict],
                       pr_reason: str) -> None:
    print("[xml_generator] Заполнение блока <Уведомление1>")
    
    uve1_elem = root.find(".//{*}Уведомление1")
    if uve1_elem is None:
        print("[xml_generator] Предупреждение: блок <Уведомление1> не найден")
        return
    
    # КодРегион
    subject_rf = data_dict.get("subject_rf", 0)
    if subject_rf:
        uve1_elem.set("КодРегион", str(subject_rf))
        print(f"[xml_generator] Уведомление1: КодРегион={subject_rf}")
    
    # ДатаИзмПорУпл
    tax_date = data_dict.get("tax_date")
    print(f"[xml_generator] Уведомление1: tax_date из data_dict = {tax_date}, pr_reason = {pr_reason}")
    if tax_date:
        # Конвертируем из формата "ДД.ММ.ГГГГ" в "ГГГГ-ММ-ДД"
        try:
            if isinstance(tax_date, str):
                date_obj = datetime.strptime(tax_date, "%d.%m.%Y")
                uve1_elem.set("ДатаИзмПорУпл", date_obj.strftime("%Y-%m-%d"))
                print(f"[xml_generator] Уведомление1: ДатаИзмПорУпл установлена = {date_obj.strftime('%Y-%m-%d')}")
            else:
                uve1_elem.set("ДатаИзмПорУпл", tax_date.strftime("%Y-%m-%d") if isinstance(tax_date, datetime) else str(tax_date))
                print(f"[xml_generator] Уведомление1: ДатаИзмПорУпл установлена = {uve1_elem.get('ДатаИзмПорУпл')}")
        except Exception as e:
            print(f"[xml_generator] Ошибка обработки даты: {e}")
    else:
        print(f"[xml_generator] Уведомление1: tax_date не указана или пустая")
    
    # <ИнфОтвОбПодр>
    infotv_elem = uve1_elem.find(".//{*}ИнфОтвОбПодр")
    if infotv_elem is not None and responsible_division:
        infotv_elem.set("КПП", responsible_division.get("кпп", ""))
        infotv_elem.set("ОКТМО", str(data_dict.get("oktmo_new", "")))
        infotv_elem.set("НаимОтвОбПодр", responsible_division.get("наименование", ""))
        print(f"[xml_generator] Уведомление1: <ИнфОтвОбПодр> заполнен")
    
    infosub_elem = uve1_elem.find(".//{*}ИнфОбПодрСубРФ")
    if infosub_elem is not None:
        parent = uve1_elem
        parent.remove(infosub_elem)
        
        # Для 403 (Уведомление 4): ПрОтмПредОтвОбПодр и авансовые платежи только для КПП старого ответственного
        kpp_old = data_dict.get("kpp_old", "")
        is_403 = pr_reason in ["403", "402"]
        
        for idx, row_data in enumerate(filtered_data, start=1):
            new_elem = ET.Element("ИнфОбПодрСубРФ")
            
            kpp = row_data.get("КПП ConvStr") or row_data.get("кпп", "") or str(kpp_old)
            new_elem.set("КПП", str(kpp))
            
            # Для 403: ПрОтмПредОтвОбПодр только для КПП старого ответственного
            # Для остальных: ПрОтмПредОтвОбПодр = 1 для всех
            if is_403:
                if str(kpp) == str(kpp_old):
                    new_elem.set("ПрОтмПредОтвОбПодр", "1")
                else:
                    new_elem.set("ПрОтмПредОтвОбПодр", "0")
            else:
                new_elem.set("ПрОтмПредОтвОбПодр", "1")
            
            # Для 403: авансовые платежи только для КПП старого ответственного
            # Для остальных: авансовые платежи для всех
            if is_403 and str(kpp) == str(kpp_old):
                # Только для КПП старого ответственного добавляем дату и авансовые платежи
                if tax_date:
                    try:
                        if isinstance(tax_date, str):
                            date_obj = datetime.strptime(tax_date, "%d.%m.%Y")
                        else:
                            date_obj = tax_date
                        quarter = (date_obj.month + 2) // 3
                        new_elem.set("КварталАвПлат", f"0{quarter}")
                        new_elem.set("ГодАвПлат", str(date_obj.year))
                    except Exception as e:
                        print(f"[xml_generator] Ошибка обработки даты для квартала: {e}")
                
                new_elem.set("Сум1СрУпл", str(data_dict.get("advance_first", 0)))
                new_elem.set("Сум2СрУпл", str(data_dict.get("advance_second", 0)))
                new_elem.set("Сум3СрУпл", str(data_dict.get("advance_third", 0)))
            elif not is_403:
                # Для 102, 103, 402: авансовые платежи для всех
                if tax_date:
                    try:
                        if isinstance(tax_date, str):
                            date_obj = datetime.strptime(tax_date, "%d.%m.%Y")
                        else:
                            date_obj = tax_date
                        quarter = (date_obj.month + 2) // 3
                        new_elem.set("КварталАвПлат", f"0{quarter}")
                        new_elem.set("ГодАвПлат", str(date_obj.year))
                    except Exception as e:
                        print(f"[xml_generator] Ошибка обработки даты для квартала: {e}")
                
                new_elem.set("Сум1СрУпл", str(data_dict.get("advance_first", 0)))
                new_elem.set("Сум2СрУпл", str(data_dict.get("advance_second", 0)))
                new_elem.set("Сум3СрУпл", str(data_dict.get("advance_third", 0)))
            # Для 403 и КПП не старого ответственного: не добавляем авансовые платежи
            
            parent.append(new_elem)
            print(f"[xml_generator] Уведомление1: создан <ИнфОбПодрСубРФ> #{idx} (КПП={kpp}, ПрОтмПредОтвОбПодр={new_elem.get('ПрОтмПредОтвОбПодр', 'не установлен')})")
    
    print("[xml_generator] Блок <Уведомление1> заполнен")


def fill_notification_2(root: ET.Element,
                       data_dict: Dict,
                       filtered_data: List[Dict],
                       responsible_division: Optional[Dict],
                       pr_reason: str,
                       kod_no_cur: Optional[str] = None,
                       date_izm: Optional[datetime] = None,
                       reg_kod: Optional[str] = None) -> None:
    print("[xml_generator] Заполнение блока <Уведомление2>")
    
    uve2_elem = root.find(".//{*}Уведомление2")
    if uve2_elem is None:
        print("[xml_generator] Предупреждение: блок <Уведомление2> не найден")
        return
    
    if pr_reason != "204":
        subject_rf = data_dict.get("subject_rf", 0)
        if subject_rf:
            uve2_elem.set("КодРегион", str(subject_rf))
            print(f"[xml_generator] Уведомление2: КодРегион={subject_rf}")
    elif pr_reason == "204":
        subject_output = data_dict.get("subject_output", False)
        subject_rf = data_dict.get("subject_rf", 0)
        
        if subject_rf and subject_rf != 0:
            uve2_elem.set("КодРегион", str(subject_rf))
            if subject_output:
                print(f"[xml_generator] Уведомление2 (204): КодРегион={subject_rf} (из subject_rf, subject_output=True)")
            else:
                print(f"[xml_generator] Уведомление2 (204): КодРегион={subject_rf} (из subject_rf, subject_output=False)")
        elif subject_output:
            if reg_kod:
                uve2_elem.set("КодРегион", str(reg_kod))
                print(f"[xml_generator] Уведомление2 (204): КодРегион={reg_kod} (из RegKod, subject_output=True, subject_rf не указан)")
        else:
            if reg_kod:
                uve2_elem.set("КодРегион", str(reg_kod))
                print(f"[xml_generator] Уведомление2 (204): КодРегион={reg_kod} (из RegKod, subject_output=False)")
    
    if pr_reason != "204":
        tax_date = data_dict.get("tax_date")
        print(f"[xml_generator] Уведомление2: tax_date из data_dict = {tax_date}, pr_reason = {pr_reason}")
        if tax_date:
            try:
                if isinstance(tax_date, str):
                    date_obj = datetime.strptime(tax_date, "%d.%m.%Y")
                    uve2_elem.set("ДатаИзмПорУпл", date_obj.strftime("%Y-%m-%d"))
                    print(f"[xml_generator] Уведомление2: ДатаИзмПорУпл установлена = {date_obj.strftime('%Y-%m-%d')}")
                else:
                    uve2_elem.set("ДатаИзмПорУпл", tax_date.strftime("%Y-%m-%d") if isinstance(tax_date, datetime) else str(tax_date))
                    print(f"[xml_generator] Уведомление2: ДатаИзмПорУпл установлена = {uve2_elem.get('ДатаИзмПорУпл')}")
            except Exception as e:
                print(f"[xml_generator] Ошибка обработки даты: {e}")
        else:
            print(f"[xml_generator] Уведомление2: tax_date не указана или пустая")
    elif pr_reason == "204":
        date_enabled = data_dict.get("date_enabled", False)
        
        if not date_enabled:
            if date_izm:
                if isinstance(date_izm, datetime):
                    uve2_elem.set("ДатаИзмПорУпл", date_izm.strftime("%Y-%m-%d"))
                else:
                    uve2_elem.set("ДатаИзмПорУпл", str(date_izm))
                print(f"[xml_generator] Уведомление2 (204): ДатаИзмПорУпл={uve2_elem.get('ДатаИзмПорУпл')} (из DateIzm, date_enabled=False)")
        else:
            tax_date = data_dict.get("tax_date")
            if tax_date:
                try:
                    if isinstance(tax_date, str):
                        date_obj = datetime.strptime(tax_date, "%d.%m.%Y")
                        uve2_elem.set("ДатаИзмПорУпл", date_obj.strftime("%Y-%m-%d"))
                    elif isinstance(tax_date, datetime):
                        uve2_elem.set("ДатаИзмПорУпл", tax_date.strftime("%Y-%m-%d"))
                    else:
                        uve2_elem.set("ДатаИзмПорУпл", str(tax_date))
                    print(f"[xml_generator] Уведомление2 (204): ДатаИзмПорУпл={uve2_elem.get('ДатаИзмПорУпл')} (из tax_date, date_enabled=True)")
                except Exception as e:
                    print(f"[xml_generator] Ошибка обработки даты: {e}")
            else:
                if date_izm:
                    if isinstance(date_izm, datetime):
                        uve2_elem.set("ДатаИзмПорУпл", date_izm.strftime("%Y-%m-%d"))
                    else:
                        uve2_elem.set("ДатаИзмПорУпл", str(date_izm))
                    print(f"[xml_generator] Уведомление2 (204): ДатаИзмПорУпл={uve2_elem.get('ДатаИзмПорУпл')} (из DateIzm, tax_date не указан)")
    
    infoneplat_elem = uve2_elem.find(".//{*}ИнфОбПодрНеПлатНалог")
    if infoneplat_elem is not None:
        parent = uve2_elem
        parent.remove(infoneplat_elem)
        
        for idx, row_data in enumerate(filtered_data, start=1):
            new_elem = ET.Element("ИнфОбПодрНеПлатНалог")
            
            kpp = row_data.get("КПП ConvStr") or row_data.get("кпп", "")
            name = row_data.get("наименование", "")
            
            if not kpp:
                raise ValueError(f"В строке {idx} отсутствует КПП")
            if not name or name in ["(пусто)", "(blank)"]:
                raise ValueError(f"У КПП {kpp} отсутствует наименование")
            
            new_elem.set("КПП", str(kpp))
            new_elem.set("НаимОбПодр", str(name))
            
            parent.append(new_elem)
            print(f"[xml_generator] Уведомление2: создан <ИнфОбПодрНеПлатНалог> #{idx} (КПП={kpp}, Наим={name[:30]}...)")
    
    infotv_elem = uve2_elem.find(".//{*}ИнфОтвОбПодр")
    if infotv_elem is not None and responsible_division:
        infotv_elem.set("КПП", responsible_division.get("кпп", ""))
        infotv_elem.set("НаимОтвОбПодр", responsible_division.get("наименование", ""))
        print(f"[xml_generator] Уведомление2: <ИнфОтвОбПодр> заполнен (КПП={responsible_division.get('кпп', '')})")
    
    print("[xml_generator] Блок <Уведомление2> заполнен")


def group_data_by_tax_office(filtered_data: List[Dict], 
                            date_enabled: bool = False) -> Dict[str, List[Dict]]:
    print("[xml_generator] Группировка данных по налоговым органам...")
    
    grouped = {}
    
    for row in filtered_data:
        kod_no = row.get("Код налогового органа ConvStr") or row.get("код налогового органа", "")
        if not kod_no:
            print(f"[xml_generator] Предупреждение: пропущена запись без кода НО")
            continue
        
        if date_enabled:
            # Если date_enabled=True, группируем по коду НО + дате создания ОП
            date_creation = row.get("дата создание оп")
            if date_creation:
                if isinstance(date_creation, datetime):
                    date_key = date_creation.strftime("%Y-%m-%d")
                elif isinstance(date_creation, str):
                    date_key = date_creation
                else:
                    date_key = str(date_creation)
                key = f"{kod_no}_{date_key}"
            else:
                key = str(kod_no)
        else:
            # Если date_enabled=False, группируем только по коду НО (один файл на один НО)
            key = str(kod_no)
        
        if key not in grouped:
            grouped[key] = []
        grouped[key].append(row)
    
    print(f"[xml_generator] Данные сгруппированы в {len(grouped)} групп по налоговым органам")
    for key, items in grouped.items():
        print(f"[xml_generator]   Группа {key}: {len(items)} записей")
    
    return grouped


def generate_xml_file(root: ET.Element, output_path: Path, encoding: str = "WINDOWS-1251") -> None:
    print(f"[xml_generator] Генерация XML файла: {output_path}")
    
    xml_string = '<?xml version="1.0" encoding="WINDOWS-1251"?>\n'
    
    def element_to_string(elem: ET.Element, indent: int = 0) -> str:
        """Рекурсивно преобразует элемент в XML строку"""
        indent_str = "    " * indent
        tag = elem.tag
        
        attrs = []
        for key, value in elem.attrib.items():
            if value:
                escaped_value = str(value)
                escaped_value = escaped_value.replace("&", "&amp;")
                escaped_value = escaped_value.replace('"', "&quot;")
                escaped_value = escaped_value.replace("'", "&apos;")
                escaped_value = escaped_value.replace("<", "&lt;")
                escaped_value = escaped_value.replace(">", "&gt;")
                attrs.append(f'{key}="{escaped_value}"')
            else:
                attrs.append(f'{key}=""')
        
        attrs_str = " ".join(attrs)
        
        if len(elem) > 0:
            result = f"{indent_str}<{tag}"
            if attrs_str:
                result += f" {attrs_str}"
            result += ">\n"
            
            for child in elem:
                result += element_to_string(child, indent + 1)
            
            result += f"{indent_str}</{tag}>\n"
            return result
        else:
            if attrs_str:
                return f"{indent_str}<{tag} {attrs_str}/>\n"
            else:
                return f"{indent_str}<{tag}/>\n"
    
    xml_string += element_to_string(root, 0)
    
    try:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, 'w', encoding=encoding, errors='replace') as f:
            f.write(xml_string)
        print(f"[xml_generator] XML файл успешно сохранен: {output_path}")
    except Exception as e:
        print(f"[xml_generator] Предупреждение: не удалось сохранить в {encoding}, пробую UTF-8: {e}")
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(xml_string)
        print(f"[xml_generator] XML файл сохранен в UTF-8: {output_path}")

