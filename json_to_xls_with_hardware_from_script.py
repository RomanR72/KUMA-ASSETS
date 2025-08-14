import json
import re
from openpyxl import Workbook

def clean_json(content):
    """Очищает JSON от нестандартных конструкций перед парсингом"""
    # Заменяем NumberLong("123") на 123
    content = re.sub(r'NumberLong\("(\d+)"\)', r'\1', content)
    # Заменяем NumberLong(123) на 123
    content = re.sub(r'NumberLong\((\d+)\)', r'\1', content)
    # Удаляем возможные лишние запятые в конце объектов и массивов
    content = re.sub(r',\s*([}\]])', r'\1', content)
    return content

def parse_number(value):
    """Преобразует строковое представление числа в int или float"""
    if isinstance(value, str):
        if value.isdigit():
            return int(value)
        try:
            return float(value)
        except ValueError:
            return value
    return value

def process_hardware(hardware):
    """Обрабатывает раздел hardware"""
    result = {}
    
    # Сетевые карты
    net_cards = []
    for card in hardware.get("netCards", []):
        net_cards.append(f"{card.get('name', 'N/A')} ({card.get('manufacture', 'N/A')})")
    result["netCards"] = "; ".join(net_cards) if net_cards else "N/A"
    
    # Процессоры
    cpus = []
    for cpu in hardware.get("cpu", []):
        cpus.append(f"{cpu.get('name', 'N/A')} ({cpu.get('coreCount', 'N/A')} cores @ {cpu.get('coreSpeed', 'N/A')} MHz)")
    result["cpu"] = "; ".join(cpus) if cpus else "N/A"
    
    # Память
    ram = hardware.get("ram", {})
    ram_bytes = parse_number(ram.get("totalBytes", 0))
    ram_gb = round(ram_bytes / (1024**3), 2) if ram_bytes else 0
    result["ram"] = f"{ram_gb} GB ({ram.get('frequency', 'N/A')} MHz)"
    
    # Диски
    disks = []
    for disk in hardware.get("disk", []):
        total_bytes = parse_number(disk.get("totalBytes", 0))
        free_bytes = parse_number(disk.get("freeBytes", 0))
        total_gb = round(total_bytes / (1024**3), 2) if total_bytes else 0
        free_gb = round(free_bytes / (1024**3), 2) if free_bytes else 0
        used_percent = round((1 - free_gb / total_gb) * 100, 2) if total_gb > 0 else 0
        disks.append(f"{free_gb}/{total_gb} GB ({used_percent}% used)")
    result["disk"] = "; ".join(disks) if disks else "N/A"
    
    return result

def write_to_excel(data, filename):
    """Записывает данные в Excel файл"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Devices"
    
    headers = ["Display Name", "fqdn", "Network Cards", "CPU", "RAM", "Disk Space"]
    for col_num, header in enumerate(headers, 1):
        ws.cell(row=1, column=col_num, value=header)
    
    for row_num, item in enumerate(data, 2):
        ws.cell(row=row_num, column=1, value=item.get("displayName", "N/A"))
        ws.cell(row=row_num, column=2, value=item.get("fqdn", "N/A"))
        ws.cell(row=row_num, column=3, value=item["hardware"].get("netCards", "N/A"))
        ws.cell(row=row_num, column=4, value=item["hardware"].get("cpu", "N/A"))
        ws.cell(row=row_num, column=5, value=item["hardware"].get("ram", "N/A"))
        ws.cell(row=row_num, column=6, value=item["hardware"].get("disk", "N/A"))
    
    # Автонастройка ширины столбцов
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2) * 1.2
        ws.column_dimensions[column_letter].width = adjusted_width
    
    wb.save(filename)

def main():
    try:
        # Чтение и предварительная обработка файла
        with open('input.json', 'r', encoding='utf-8') as f:
            content = f.read()
        
        # Очистка JSON
        cleaned_content = clean_json(content)
        
        # Парсинг JSON
        try:
            data = json.loads(cleaned_content)
        except json.JSONDecodeError as e:
            print(f"Ошибка парсинга JSON в позиции {e.pos}: {e.msg}")
            print("Контекст ошибки:")
            start = max(0, e.pos - 50)
            end = min(len(cleaned_content), e.pos + 50)
            print(cleaned_content[start:end])
            
            # Попробуем исправить возможные проблемы с кавычками
            cleaned_content = re.sub(r'([{,])\s*([a-zA-Z0-9_]+)\s*:', r'\1"\2":', cleaned_content)
            try:
                data = json.loads(cleaned_content)
                print("Удалось исправить JSON после дополнительной обработки")
            except json.JSONDecodeError as e2:
                print("Не удалось исправить JSON. Пожалуйста, проверьте файл вручную.")
                return
        
        # Обработка данных
        processed_data = []
        for item in data:
            processed_item = {
                "displayName": item.get("displayName", "N/A"),
                "fqdn": ", ".join(item.get("fqdn", [])),
                "hardware": process_hardware(item.get("hardware", {}))
            }
            processed_data.append(processed_item)
        
        # Запись в Excel
        write_to_excel(processed_data, 'devices_report.xlsx')
        print("Файл devices_report.xlsx успешно создан!")
    
    except Exception as e:
        print(f"Критическая ошибка: {str(e)}")
        print("Пожалуйста, проверьте исходный файл на целостность.")

if __name__ == "__main__":
    main()