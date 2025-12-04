import json
import openpyxl
import pandas as pd
import os
import csv, json, math, sys

def read_excel(file_path):
    workbook = openpyxl.load_workbook(file_path)
    sheet = workbook.active
    data = set()
    #structure each file not stable, but I have constant that all column names are in row 4, and I need to get data from cols "Станция операции" and "Расстояние оставшееся (км)"
    #I need to get data from cols "Станция операции" and "Расстояние оставшееся (км)"
    
    # Читаем строку 4 для получения названий колонок
    header_row = sheet[4]
    station_col_idx = None
    distance_col_idx = None
    
    # Ищем индексы нужных колонок
    for idx, cell in enumerate(header_row):
        cell_value = str(cell.value) if cell.value else ""
        if "Станция операции" in cell_value:
            station_col_idx = idx
        if "Расстояние оставшееся (км)" in cell_value:
            distance_col_idx = idx
    
    # Проверяем, что обе колонки найдены
    if station_col_idx is None or distance_col_idx is None:
        print(f'Warning: Required columns not found in file {file_path}')
        print(f'  Station column found: {station_col_idx is not None}, Distance column found: {distance_col_idx is not None}')
        return data
    
    # Читаем данные начиная с строки 5
    for row in sheet.iter_rows(min_row=5, values_only=True):
        try:
            station = row[station_col_idx]
            distance_value = row[distance_col_idx]
            
            # Пропускаем пустые строки
            if station is None or distance_value is None:
                continue
            
            # Преобразуем расстояние в число
            if isinstance(distance_value, (int, float)):
                distance = int(distance_value)
            else:
                # Пытаемся преобразовать строку в число
                distance_str = str(distance_value).strip()
                if distance_str:
                    distance = int(float(distance_str))
                else:
                    continue
            
            data.add((station, distance))
        except Exception as e:
            print(f'Error: {e} in file {file_path} at row with station={row[station_col_idx] if station_col_idx < len(row) else None}, distance={row[distance_col_idx] if distance_col_idx < len(row) else None}')
            continue
    return data


def extract_esr(station):
    # Находим последнюю открывающую скобку
    last_open_bracket = station.rfind('(')
    # Всё до последней скобки - это название станции
    station_name = station[:last_open_bracket].strip()
    # Всё между последней открывающей и закрывающей скобкой - это ESR код
    station_esr = int(station[last_open_bracket+1:].split(')')[0])
    return station_name, station_esr



def km_to_deg_lat(km: float) -> float:
    # 1° широты ≈ 110.574 км
    return km / 110.574

def km_to_deg_lon(km: float, lat_deg: float) -> float:
    # 1° долготы ≈ 111.320 * cos(широты) км
    return km / (111.320 * math.cos(math.radians(lat_deg)) or 1e-12)

def convert(csv_path: str, json_path: str, side_km: float = 50.0, prefix: str = None):
    features = []
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            try:
                station = row["station"]
                esr = int(float(row["esr"]))  # страховка, если вдруг число в виде "640003.0"
                distance = int(float(row["distance"]))
                lat = float(row["lat"])
                lon = float(row["lon"])
            except Exception as e:
                print(f"Пропускаю строку из-за ошибки парсинга: {e}\nСтрока: {row}", file=sys.stderr)
                continue

            ring = square_ring(lon, lat, side_km)

            properties = {
                "name": station,
                "distance": distance
            }
            if prefix:
                properties["prefix"] = prefix

            feature = {
                "type": "Feature",
                "id": esr,
                "properties": properties,
                "geometry": {
                    "type": "Polygon",
                    "coordinates": [ring]  # список колец (внешнее + внутренние, если бы были)
                }
            }
            features.append(feature)

    fc = {"type": "FeatureCollection", "features": features}

    # Красиво с отступами, ASCII выключен, чтобы сохранить кириллицу
    with open(json_path, "w", encoding="utf-8") as out:
        json.dump(fc, out, ensure_ascii=False, indent=2)
    print(f"Готово: {json_path} (features: {len(features)}, сторона: {side_km} км)")


def square_ring(lon: float, lat: float, side_km: float):
    """Возвращает координаты кольца квадрата (замкнутого) [ [lon,lat], ... ]."""
    half = side_km / 2.0
    dlat = km_to_deg_lat(half)
    dlon = km_to_deg_lon(half, lat)

    # Вершины по часовой стрелке (или против — GeoJSON допускает оба; Azure Maps нестрог).
    sw = [lon - dlon, lat - dlat]
    se = [lon + dlon, lat - dlat]
    ne = [lon + dlon, lat + dlat]
    nw = [lon - dlon, lat + dlat]
    ring = [sw, se, ne, nw, sw]  # замыкаем контур повтором первой точки
    return ring


def process_subfolder(subfolder_path: str, prefix: str, result_folder: str, side_km: float = 50.0):
    """Обрабатывает одну подпапку с префиксом"""
    if not os.path.exists(subfolder_path):
        print(f"Предупреждение: папка {subfolder_path} не существует, пропускаю")
        return
    
    files = [f for f in os.listdir(subfolder_path) 
             if os.path.isfile(os.path.join(subfolder_path, f)) and 
             (f.endswith('.xlsx') or f.endswith('.xls'))]
    
    if not files:
        print(f"Предупреждение: в папке {subfolder_path} не найдено Excel файлов")
        return
    
    stations = set()    
    for file in files:
        file_path = os.path.join(subfolder_path, file)
        try:
            data = read_excel(file_path)
            stations.update(data)
            print(f"  Обработан файл {file}: найдено {len(data)} станций")
        except Exception as e:
            print(f"Ошибка при обработке файла {file_path}: {e}")
            continue
    
    if not stations:
        print(f"Предупреждение: в папке {subfolder_path} не найдено станций")
        return
    
    station_list = {}
    for station in stations:
        station_name, station_esr = extract_esr(station[0])
        if station_name not in station_list:
            station_list[station_name] = {
                "esr": station_esr,
                "distance": station[1]
            }
    
    # Сохраняем промежуточный JSON с префиксом
    json_filename = f'{prefix}_station_list.json'
    json_path = os.path.join(result_folder, json_filename)
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(station_list, f, ensure_ascii=False, indent=2)
    
    # Загружаем обратно для дальнейшей обработки
    with open(json_path, 'r', encoding='utf-8') as f:
        station_list = json.load(f)

    # Преобразуем словарь в список словарей для DataFrame
    data = []
    for station_name, station_data in station_list.items():
        data.append({
            'station': station_name,
            'esr': station_data['esr'],
            'distance': station_data['distance']
        })

    df = pd.DataFrame(data)
    
    # Ищем файл с координатами в разных возможных местах
    possible_paths = [
        os.path.join(result_folder, '_osm2esr.csv'),
        os.path.join(os.path.dirname(result_folder), '_osm2esr.csv'),
        os.path.join('data', '_osm2esr.csv'),
        os.path.join(os.path.dirname(subfolder_path), '..', '_osm2esr.csv'),
        os.path.join(os.path.dirname(os.path.dirname(subfolder_path)), '_osm2esr.csv'),
    ]
    
    coord_file = None
    for path in possible_paths:
        abs_path = os.path.abspath(path)
        if os.path.exists(abs_path):
            coord_file = abs_path
            break
    
    if not coord_file:
        print(f"Ошибка: файл с координатами _osm2esr.csv не найден")
        print(f"Искал в следующих местах:")
        for path in possible_paths:
            print(f"  - {os.path.abspath(path)}")
        return
    
    df_coord = pd.read_csv(coord_file, sep=';', encoding='windows-1251', header=0)
    df_coord_cols = ['esr', 'lat', 'lon']
    df_coord = df_coord[df_coord_cols]
    df = df.drop_duplicates(subset=['esr'], keep='first')
    df_coord = df_coord.drop_duplicates(subset=['esr'], keep='first')
    df = pd.merge(df, df_coord, on='esr', how='left')
    df = df[df['lat'].notna()]
    
    # Сохраняем CSV с префиксом
    csv_filename = f'{prefix}_station_list_with_coords.csv'
    csv_path = os.path.join(result_folder, csv_filename)
    df.to_csv(csv_path, index=False)
    
    # Конвертируем в GeoJSON с префиксом
    json_filename = f'{prefix}_station_list_with_coords.json'
    json_path = os.path.join(result_folder, json_filename)
    convert(csv_path, json_path, side_km, prefix)
    print(f"Обработка подпапки '{prefix}' завершена: {len(df)} станций с координатами")


def main(source_folder: str, result_folder: str, prefix_sizes: dict[str, float] = None, default_side_km: float = 50.0):
    """
    Обрабатывает все подпапки в source_folder и создает отдельные файлы для каждой подпапки.
    
    Args:
        source_folder: путь к папке с подпапками (например, 'data/sourceFiles')
        result_folder: путь к папке для результатов
        prefix_sizes: словарь с размерами квадратов для каждого префикса (например, {'coal': 50.0, 'chem': 30.0})
                     Если None или префикс не найден, используется default_side_km
        default_side_km: размер стороны квадрата по умолчанию в километрах (используется если префикс не указан в prefix_sizes)
    """
    if not os.path.exists(source_folder):
        print(f"Ошибка: папка {source_folder} не существует")
        return
    
    # Создаем папку для результатов, если её нет
    os.makedirs(result_folder, exist_ok=True)
    
    # Получаем список подпапок
    subfolders = [f for f in os.listdir(source_folder) 
                  if os.path.isdir(os.path.join(source_folder, f))]
    
    if not subfolders:
        print(f"Предупреждение: в папке {source_folder} не найдено подпапок")
        return
    
    print(f"Найдено подпапок для обработки: {len(subfolders)}")
    print(f"Подпапки: {', '.join(subfolders)}")
    
    if prefix_sizes:
        print(f"\nРазмеры квадратов:")
        for prefix, size in prefix_sizes.items():
            print(f"  {prefix}: {size} км")
        print(f"По умолчанию: {default_side_km} км")
    
    # Обрабатываем каждую подпапку
    for subfolder in subfolders:
        prefix = subfolder  # используем имя подпапки как префикс
        subfolder_path = os.path.join(source_folder, subfolder)
        
        # Определяем размер квадрата для этого префикса
        side_km = prefix_sizes.get(prefix, default_side_km) if prefix_sizes else default_side_km
        
        print(f"\nОбработка подпапки: {subfolder} (префикс: {prefix}, размер квадрата: {side_km} км)")
        process_subfolder(subfolder_path, prefix, result_folder, side_km)
    
    print(f"\nВсе подпапки обработаны. Результаты сохранены в {result_folder}")


if __name__ == "__main__":
    # Пример использования:
    # Обрабатывает все подпапки в data/sourceFiles и сохраняет результаты в result/
    # Для каждой подпапки можно задать свой размер квадрата
    main(
        source_folder="data/sourceFiles",
        result_folder="result",
        prefix_sizes={
            "coal": 30.0, 
            "chem": 10.0, 
            # для других подпапок будет использован размер по умолчанию
        },
        default_side_km=50.0  # размер по умолчанию для подпапок, не указанных в prefix_sizes
    )