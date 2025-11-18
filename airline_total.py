import os
import pandas as pd
import numpy as np
import re
from collections import defaultdict
import warnings

# Ignore warnings
warnings.simplefilter(action='ignore', category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

# --- Configuration ---
# !!! Adjust this path !!!
ROOT_DIR = '/Users/steve/PycharmProjects/HGH/集团机场客运数据（2019、2024、2025.01-05）--2025.06.10/集团五场机场吞吐量分析（分公司）统计表'
OUTPUT_FILENAME = '航线统计汇总.xlsx'
TARGET_SHEETS_CONFIG = {
    '国际': '国际航线航司统计',
    '地区': '地区航线航司统计'
}
KEY_COLS = ["项目", "旅客", "起降架次", "客座率"]
YEARS_TO_INCLUDE = [2019, 2024, 2025]

# Days in period for normalization
# 2025 data is Jan-May: 31+28+31+30+31 = 151 days
DAYS_IN_YEAR = {
    2019: 365,
    2024: 366, # Leap year
    2025: 151
}

# --- Helper Functions ---

def parse_path_and_filename(file_path):
    """Extracts Airport from parent directory and Year from filename."""
    try:
        parent_dir = os.path.basename(os.path.dirname(file_path))
        airport = parent_dir
        filename = os.path.basename(file_path)
        match = re.search(r'(2019|2024|2025)', filename)
        if match:
            year = int(match.group(1))
            return airport, year
        else:
            print(f"    警告: 无法从文件名 '{filename}' 中提取年份。")
            return None, None
    except Exception as e:
        print(f"    错误: 解析路径 '{file_path}' 时出错: {e}")
        return None, None

def find_col_indices(columns, col_names_to_find):
    """Finds indices of specified columns."""
    indices = {}
    cleaned_columns = {str(c).strip(): i for i, c in enumerate(columns)}
    for name in col_names_to_find:
        indices[name] = cleaned_columns.get(name)
    return indices

# --- Main Processing Logic ---

# Structure: raw_data[(airport, type, route, year)] = {'pax': total_pax, 'flights': total_flights, 'lf': load_factor}
# Note: Load factor is taken directly, not averaged here. It will be displayed per year.
raw_data = defaultdict(lambda: {'pax': 0, 'flights': 0, 'lf': np.nan})
# Structure: unique_routes[(airport, type)] = set(route_string, route_string, ...)
unique_routes = defaultdict(set)

files_processed_count = 0
files_skipped_count = 0

print(f"开始在目录中搜索并处理 *_合并后.xlsx 文件: {ROOT_DIR}")
print("-" * 30)

for subdir, dirs, files in os.walk(ROOT_DIR):
    for filename in files:
        if filename.lower().endswith('_合并后.xlsx') and not filename.startswith('~$'):
            file_full_path = os.path.join(subdir, filename)
            print(f"--- 正在处理文件: {filename} ---")

            airport, year = parse_path_and_filename(file_full_path)

            if airport is None or year is None:
                print(f"    跳过文件: 无法解析机场或年份。")
                files_skipped_count += 1
                continue

            try:
                xls = pd.ExcelFile(file_full_path, engine='openpyxl')
                file_processed_flag = False

                for route_type_chinese, sheet_name in TARGET_SHEETS_CONFIG.items():
                    if sheet_name in xls.sheet_names:
                        print(f"    正在读取 Sheet: '{sheet_name}'")
                        try:
                            # Read with header=0 to get columns easily
                            # Keep default na values to handle blanks correctly
                            df = pd.read_excel(xls, sheet_name=sheet_name, header=0)

                            if df.empty:
                                print(f"      Sheet '{sheet_name}' 为空。")
                                continue

                            # Find column indices
                            col_indices = find_col_indices(df.columns, KEY_COLS)
                            if any(v is None for v in col_indices.values()):
                                missing = [k for k, v in col_indices.items() if v is None]
                                print(f"      警告: Sheet '{sheet_name}' 缺少必需列: {missing}。跳过此 Sheet。")
                                continue

                            proj_col_idx = col_indices["项目"]
                            pax_col_idx = col_indices["旅客"]
                            flights_col_idx = col_indices["起降架次"]
                            lf_col_idx = col_indices["客座率"]

                            # Iterate through data rows (skip header row index 0)
                            for index, row in df.iloc[1:].iterrows():
                                project_value = str(row.iloc[proj_col_idx]).strip()

                                # Check if it's a route row (contains '-')
                                if '-' in project_value:
                                    route_string = project_value

                                    # Extract data, coercing errors to NaN
                                    pax = pd.to_numeric(row.iloc[pax_col_idx], errors='coerce')
                                    flights = pd.to_numeric(row.iloc[flights_col_idx], errors='coerce')
                                    load_factor = pd.to_numeric(row.iloc[lf_col_idx], errors='coerce')

                                    # Store raw data if flights and pax are valid numbers
                                    # We sum up pax and flights in case a route appears multiple times (shouldn't happen after merge, but safe)
                                    # We take the load factor directly (assuming it's the final one for the route row)
                                    key = (airport, route_type_chinese, route_string, year)
                                    if pd.notna(pax):
                                        raw_data[key]['pax'] += pax
                                    if pd.notna(flights):
                                        raw_data[key]['flights'] += flights
                                    # Store the load factor if it's valid, potentially overwriting if route repeats (last one wins)
                                    if pd.notna(load_factor):
                                         raw_data[key]['lf'] = load_factor

                                    # Track unique routes for this airport/type
                                    unique_routes[(airport, route_type_chinese)].add(route_string)
                                    file_processed_flag = True # Mark that we processed something

                        except Exception as e:
                            print(f"      错误: 处理 Sheet '{sheet_name}' 时出错: {e}")
                    # else: # No need to print if sheet not found, expected sometimes
                    #     print(f"    未找到 Sheet: '{sheet_name}'")

                if file_processed_flag:
                    files_processed_count += 1
                # Don't increment skipped count here, do it based on final data presence

            except Exception as e:
                print(f"    错误: 读取或处理文件 '{filename}' 时失败: {e}")
                files_skipped_count += 1
            print("-" * 30)

# --- Data Normalization, Filling, and Formatting ---

print("\n开始整理和计算汇总数据...")
output_sheets_data = defaultdict(list) # Structure: {sheet_name: [list of row dicts]}

# Get all unique combinations of (airport, type) that have data
all_airport_types = set((k[0], k[1]) for k in raw_data.keys()) | unique_routes.keys()

for airport, route_type in all_airport_types:
    print(f"  处理: {airport} - {route_type}")
    routes_for_this_group = unique_routes[(airport, route_type)]
    if not routes_for_this_group:
        print(f"    跳过: 没有找到 {airport} - {route_type} 的航线数据。")
        continue

    sheet_name = f"{airport} {route_type} 航线航司统计"

    for route in sorted(list(routes_for_this_group)): # Sort routes alphabetically
        for year in YEARS_TO_INCLUDE:
            key = (airport, route_type, route, year)
            data = raw_data.get(key) # Get data if exists for this specific year

            if data:
                total_pax = data['pax']
                total_flights = data['flights']
                load_factor = data['lf'] # Use the stored load factor
                days = DAYS_IN_YEAR.get(year, 1) # Default to 1 to avoid division by zero if year is unexpected

                daily_pax = total_pax / days if pd.notna(total_pax) and days > 0 else 0
                daily_flights = total_flights / days if pd.notna(total_flights) and days > 0 else 0

            else: # Data for this route/year combination doesn't exist
                daily_pax = 0
                daily_flights = 0
                load_factor = np.nan # No load factor if no data

            output_sheets_data[sheet_name].append({
                '航线': route,
                '年份': year,
                '日均旅客量': daily_pax,
                '日均架次': daily_flights,
                '客座率': load_factor
            })

# --- Write to Excel ---

output_path = os.path.join(os.path.dirname(ROOT_DIR), OUTPUT_FILENAME) # Save next to ROOT_DIR
print(f"\n准备写入 Excel 文件: {output_path}")

if not output_sheets_data:
    print("错误: 没有收集到任何数据用于生成 Excel 文件。")
else:
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for sheet_name, sheet_data_list in output_sheets_data.items():
                if not sheet_data_list:
                    print(f"警告: Sheet '{sheet_name}' 数据为空，将创建空表。")
                    df_out = pd.DataFrame(columns=['航线', '年份', '日均旅客量', '日均架次', '客座率'])
                else:
                    df_out = pd.DataFrame(sheet_data_list)
                    # Ensure correct column order
                    df_out = df_out[['航线', '年份', '日均旅客量', '日均架次', '客座率']]
                    # Optional: Sort within the sheet, e.g., by route then year
                    df_out.sort_values(by=['航线', '年份'], inplace=True)

                print(f"  正在写入 Sheet: '{sheet_name}' ({len(df_out)} 行)")
                df_out.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"\n成功将汇总数据保存到: {output_path}")
    except Exception as e:
        print(f"\n错误: 保存汇总文件 '{output_path}' 时失败: {e}")


# Final Summary Count - based on files that contributed *any* data
# Recalculate processed count based on whether data was actually added
processed_airports_years = set((k[0], k[3]) for k in raw_data.keys())
actual_files_processed = len(processed_airports_years) # Approximation, as one file might have multiple years/types

print("\n======= 处理完成 =======")
# print(f"成功处理并提取数据的文件数（近似）: {actual_files_processed}") # This count might be less intuitive
print(f"处理的文件总数 (尝试读取): {files_processed_count + files_skipped_count}")
print(f"因无法解析路径或读取错误而跳过的文件数: {files_skipped_count}")
print(f"最终生成 Excel 文件: {output_path if output_sheets_data else '未生成'}")
print("========================")
