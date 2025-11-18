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
OUTPUT_FILENAME = '机场年度客座率汇总.xlsx'
TARGET_SHEETS_INFO = {
    '国际': {
        'sheet_name': '国际航司统计',
        'row_identifier': '国际航线'
    },
    '地区': {
        'sheet_name': '地区航司统计',
        'row_identifier': '地区航线'
    }
}
VALUE_COLS = ['客座率', '起降架次']

# --- Helper Functions ---

def parse_path_and_filename(file_path):
    """
    Extracts Airport from parent directory and Year from filename.
    Returns (airport, year) or (None, None) if parsing fails.
    """
    try:
        # Extract Airport from parent directory name
        parent_dir = os.path.basename(os.path.dirname(file_path))
        airport = parent_dir # Assuming parent directory is the airport name

        # Extract Year using regex from the filename
        filename = os.path.basename(file_path)
        match = re.search(r'(2019|2024|2025)', filename)
        if match:
            year = int(match.group(1))
            return airport, year
        else:
            print(f"    警告: 无法从文件名 '{filename}' 中提取年份 (2019/2024/2025)。")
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

def safe_division(numerator, denominator):
    """Performs division, returning NaN if denominator is zero or NaN."""
    num = pd.to_numeric(numerator, errors='coerce')
    den = pd.to_numeric(denominator, errors='coerce')
    if pd.isna(den) or den == 0:
        return np.nan
    if pd.isna(num): # If numerator is NaN but denominator is valid, result is NaN
        return np.nan
    return num / den

# --- Main Processing Logic ---

# Structure: summary[(airport, year)][metric] = value
# Metrics: 'intl_lf_x_flights', 'intl_flights', 'reg_lf_x_flights', 'reg_flights'
summary_data = defaultdict(lambda: defaultdict(float))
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
                file_has_data = False # Flag to track if any data was extracted from this file

                for route_type, info in TARGET_SHEETS_INFO.items():
                    sheet_name = info['sheet_name']
                    row_identifier = info['row_identifier']

                    if sheet_name in xls.sheet_names:
                        print(f"    正在读取 Sheet: '{sheet_name}'")
                        try:
                            # Read sheet with header=0 to easily get column names
                            df = pd.read_excel(xls, sheet_name=sheet_name, header=0)

                            if df.empty:
                                print(f"      Sheet '{sheet_name}' 为空。")
                                continue

                            # Find column indices for '客座率' and '起降架次'
                            col_indices = find_col_indices(df.columns, VALUE_COLS)
                            lf_col_idx = col_indices.get('客座率')
                            flights_col_idx = col_indices.get('起降架次')

                            if lf_col_idx is None or flights_col_idx is None:
                                missing = [c for c in VALUE_COLS if col_indices.get(c) is None]
                                print(f"      警告: Sheet '{sheet_name}' 缺少列: {missing}。")
                                continue

                            # Find the target row based on the identifier in the first column
                            # Need to access the first column reliably, even if its name varies
                            first_col_name = df.columns[0]
                            target_row = df[df[first_col_name].astype(str).str.strip() == row_identifier]

                            if target_row.empty:
                                print(f"      警告: Sheet '{sheet_name}' 未找到行标识符 '{row_identifier}'。")
                                continue

                            if len(target_row) > 1:
                                print(f"      警告: Sheet '{sheet_name}' 找到多个行标识符 '{row_identifier}'。将使用第一个。")

                            # Extract data from the first matching row
                            row_data = target_row.iloc[0]
                            load_factor = pd.to_numeric(row_data.iloc[lf_col_idx], errors='coerce')
                            flights = pd.to_numeric(row_data.iloc[flights_col_idx], errors='coerce')

                            # Aggregate data if valid numbers found
                            if pd.notna(load_factor) and pd.notna(flights) and flights > 0:
                                lf_x_flights = load_factor * flights
                                key = (airport, year)
                                prefix = 'intl' if route_type == '国际' else 'reg'

                                summary_data[key][f'{prefix}_lf_x_flights'] += lf_x_flights
                                summary_data[key][f'{prefix}_flights'] += flights
                                file_has_data = True
                                print(f"      提取到 {route_type} 数据: LF={load_factor:.2%}, Flights={flights}")
                            elif pd.notna(flights) and flights == 0:
                                # If flights are exactly 0, still record the 0 flights
                                key = (airport, year)
                                prefix = 'intl' if route_type == '国际' else 'reg'
                                summary_data[key][f'{prefix}_flights'] += 0 # Ensure 0 flights are counted
                                file_has_data = True
                                print(f"      提取到 {route_type} 数据: Flights=0")
                            else:
                                print(f"      警告: Sheet '{sheet_name}', 行 '{row_identifier}' 的客座率或起降架次数据无效或缺失。 LF='{row_data.iloc[lf_col_idx]}', Flights='{row_data.iloc[flights_col_idx]}'")


                        except Exception as e:
                            print(f"      错误: 处理 Sheet '{sheet_name}' 时出错: {e}")
                    else:
                        print(f"    未找到 Sheet: '{sheet_name}'")

                if file_has_data:
                    files_processed_count += 1
                else:
                    print(f"    未从文件 '{filename}' 提取到有效数据。")
                    files_skipped_count += 1 # Count as skipped if no data extracted

            except Exception as e:
                print(f"    错误: 读取或处理文件 '{filename}' 时失败: {e}")
                files_skipped_count += 1
            print("-" * 30)


# --- Final Calculation and Output ---

output_data = []

print("\n开始计算最终汇总数据...")

for (airport, year), data in summary_data.items():
    intl_flights = data.get('intl_flights', 0)
    reg_flights = data.get('reg_flights', 0)
    intl_lf_x_flights = data.get('intl_lf_x_flights', 0)
    reg_lf_x_flights = data.get('reg_lf_x_flights', 0)

    intl_lf = safe_division(intl_lf_x_flights, intl_flights)
    reg_lf = safe_division(reg_lf_x_flights, reg_flights)

    total_flights = intl_flights + reg_flights
    total_lf_x_flights = intl_lf_x_flights + reg_lf_x_flights
    total_lf = safe_division(total_lf_x_flights, total_flights)

    output_data.append({
        '机场': airport,
        '年份': year,
        '国际航线客座率': intl_lf,
        '国际航线起降架次': intl_flights,
        '地区航线客座率': reg_lf,
        '地区航线起降架次': reg_flights,
        '总计客座率': total_lf,
        '总计起降架次': total_flights
    })
    print(f"  计算完成: 机场={airport}, 年份={year}")

if not output_data:
    print("\n未收集到任何有效数据，无法生成汇总文件。")
else:
    # Create DataFrame and sort
    final_df = pd.DataFrame(output_data)
    final_df.sort_values(by=['机场', '年份'], inplace=True)

    # Define column order
    column_order = [
        '机场', '年份',
        '国际航线起降架次', '国际航线客座率',
        '地区航线起降架次', '地区航线客座率',
        '总计起降架次', '总计客座率'
    ]
    final_df = final_df[column_order]

    # Save to Excel
    output_path = os.path.join(os.path.dirname(ROOT_DIR), OUTPUT_FILENAME) # Save in the parent dir of ROOT_DIR
    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            final_df.to_excel(writer, sheet_name='年度客座率汇总', index=False)
        print(f"\n成功将汇总数据保存到: {output_path}")
    except Exception as e:
        print(f"\n错误: 保存汇总文件 '{output_path}' 时失败: {e}")

print("\n======= 处理完成 =======")
print(f"成功处理并提取数据的文件数: {files_processed_count}")
print(f"跳过或未提取到数据的文件数: {files_skipped_count}")
print("========================")
