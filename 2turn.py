import os
import pandas as pd
import numpy as np
import warnings
from collections import defaultdict

# 忽略 pandas 读取 Excel 文件时可能出现的某些警告
warnings.simplefilter(action='ignore', category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

def reverse_route(route_str):
    """将 'A-B-C' 格式的航线字符串反转为 'C-B-A'"""
    if isinstance(route_str, str) and '-' in route_str:
        parts = route_str.split('-')
        return '-'.join(parts[::-1])
    return None # 如果格式不对或不是字符串，返回 None

def find_col_indices(columns, col_names_to_find):
    """查找多个列名的索引，返回一个字典 {col_name: index}"""
    indices = {}
    cleaned_columns = {str(c).strip(): i for i, c in enumerate(columns)}
    for name in col_names_to_find:
        indices[name] = cleaned_columns.get(name) # get 返回 None 如果没找到
    return indices

def safe_weighted_average(val1, w1, val2, w2):
    """计算加权平均，处理 NaN 和分母为零的情况"""
    # 确保权重和值都是数字，NaN视为0
    v1 = pd.to_numeric(val1, errors='coerce')
    w_1 = pd.to_numeric(w1, errors='coerce')
    v2 = pd.to_numeric(val2, errors='coerce')
    w_2 = pd.to_numeric(w2, errors='coerce')

    numerator = 0
    denominator = 0

    if pd.notna(v1) and pd.notna(w_1) and w_1 != 0:
        numerator += v1 * w_1
        denominator += w_1
    if pd.notna(v2) and pd.notna(w_2) and w_2 != 0:
        numerator += v2 * w_2
        denominator += w_2

    if denominator == 0:
        return np.nan # 或者返回 0，取决于业务逻辑
    return numerator / denominator

def safe_sum(val1, val2):
    """安全地对两个值求和，将 NaN 视为 0"""
    v1 = pd.to_numeric(val1, errors='coerce')
    v2 = pd.to_numeric(val2, errors='coerce')
    return np.nansum([v1, v2]) # nansum 将 NaN 视为 0

def process_bidirectional_routes(file_path):
    """处理 _客运.xlsx 文件，合并双向航线数据"""
    print(f"--- 开始合并双向航线: {os.path.basename(file_path)} ---")
    output_filename = file_path.replace('_客运.xlsx', '_合并后.xlsx')

    # 检查输出文件是否已存在
    if os.path.exists(output_filename):
        print(f"    跳过: 输出文件 '{os.path.basename(output_filename)}' 已存在。")
        return "skipped", output_filename

    try:
        xls = pd.ExcelFile(file_path, engine='openpyxl')
        sheet_names = xls.sheet_names

        if not sheet_names:
            print(f"    警告: 文件 '{os.path.basename(file_path)}' 不包含任何 sheet，跳过。")
            return "failed", None

        processed_sheets = {}
        processed_something = False # 标记是否有sheet被实际处理

        for sheet_name in sheet_names:
            # 只处理特定名称的 sheet
            if not sheet_name.endswith('航线航司统计'):
                print(f"    跳过 Sheet (名称不匹配): '{sheet_name}'")
                # 仍然需要将未处理的 sheet 读取并放入结果，保持文件完整性
                try:
                    df_original = pd.read_excel(xls, sheet_name=sheet_name, header=None, engine='openpyxl')
                    processed_sheets[sheet_name] = df_original
                except Exception as e:
                    print(f"      错误: 无法读取跳过的 Sheet '{sheet_name}'. 错误: {e}")
                    processed_sheets[sheet_name] = pd.DataFrame() # 放一个空的
                continue

            print(f"    正在处理 Sheet: '{sheet_name}'")
            processed_something = True # 标记至少有一个sheet被尝试处理
            try:
                # 读取 sheet，保留原始格式（无 header 解释）
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None, engine='openpyxl')
            except Exception as e:
                print(f"      错误: 无法读取 Sheet '{sheet_name}'. 错误: {e}")
                processed_sheets[sheet_name] = pd.DataFrame() # 放入空的以防万一
                continue

            if df.empty or len(df) < 1:
                print("      Sheet 为空或只有标题行，无需处理。")
                processed_sheets[sheet_name] = df # 保留原样
                continue

            # --- 1. 删除列 ---
            # 假设标题在第一行 (index 0)
            header_row = df.iloc[0].astype(str)
            cols_to_delete_names = ["比重%", "行邮货", "行李", "货物", "邮件", "载运率"]
            cols_to_delete_indices = []

            # 查找所有要删除的列的索引（包括重复的 "比重%"）
            for i, col_name in enumerate(header_row):
                cleaned_col_name = col_name.strip()
                if cleaned_col_name in cols_to_delete_names:
                    cols_to_delete_indices.append(i)

            if cols_to_delete_indices:
                print(f"      将删除列索引: {cols_to_delete_indices}")
                df = df.drop(columns=df.columns[cols_to_delete_indices])
                # 删除列后重置列索引，方便后续操作
                df.columns = range(df.shape[1])
            else:
                print("      未找到需要删除的列。")

            # --- 2. 识别关键列索引 ---
            header_row_after_delete = df.iloc[0].astype(str) # 更新标题行
            required_cols = ["项目", "起降架次", "旅客", "过站旅客", "客座率"]
            col_indices = find_col_indices(header_row_after_delete, required_cols)

            # 检查是否所有必需的列都找到了
            if any(v is None for v in col_indices.values()):
                missing = [k for k, v in col_indices.items() if v is None]
                print(f"      错误: 在 Sheet '{sheet_name}' 删除列后，未找到必需的列: {missing}。跳过此 Sheet 的合并处理。")
                processed_sheets[sheet_name] = df # 保留删除列后的状态
                continue

            project_col_idx = col_indices["项目"]
            flights_col_idx = col_indices["起降架次"]
            pax_col_idx = col_indices["旅客"]
            transit_pax_col_idx = col_indices["过站旅客"]
            load_factor_col_idx = col_indices["客座率"]

            # --- 3. 解析航线和航司，并分组 ---
            route_data = {} # {route_str: {'route_index': idx, 'airline_indices': {airline_code: airline_idx}}}
            current_route_str = None
            current_route_index = None
            # 跳过标题行 (index 0)
            for index, row in df.iloc[1:].iterrows():
                project_value = str(row[project_col_idx]).strip()

                if '-' in project_value: # 这是一个航线行
                    current_route_str = project_value
                    current_route_index = index
                    if current_route_str not in route_data:
                         route_data[current_route_str] = {
                             'route_index': current_route_index,
                             'airline_indices': {} # 使用字典存储航司 {代码: 索引}
                         }
                    else:
                        # 处理重复航线名？目前假设不重复，或只处理第一个出现的
                        print(f"      警告: 发现重复的航线名 '{current_route_str}' 在索引 {index}，将只处理第一次出现的索引 {route_data[current_route_str]['route_index']}。")

                elif current_route_str and current_route_index is not None: # 这是一个航司行，且前面有航线
                    airline_code = project_value
                    if airline_code: # 确保航司代码不是空的
                        # 检查此航司是否已在该航线下记录
                        if airline_code in route_data[current_route_str]['airline_indices']:
                             print(f"      警告: 航线 '{current_route_str}' 下发现重复的航司代码 '{airline_code}' 在索引 {index}。将只处理第一次出现的索引 {route_data[current_route_str]['airline_indices'][airline_code]}。")
                        else:
                             route_data[current_route_str]['airline_indices'][airline_code] = index

            # --- 4. 查找并合并双向航线 ---
            processed_routes = set() # 存储已处理过的航线（作为正向或反向）
            rows_to_delete = set()   # 存储需要删除的行的索引

            route_list = list(route_data.keys()) # 获取所有航线的列表

            for i, route1_str in enumerate(route_list):
                if route1_str in processed_routes:
                    continue # 如果这个航线已经被处理过（作为反向航线），则跳过

                route1_info = route_data[route1_str]
                route1_index = route1_info['route_index']

                # 计算反向航线
                reversed_route1_str = reverse_route(route1_str)

                if reversed_route1_str == route1_str: # 例如 A-B-A 这种自身对称的，不处理
                    processed_routes.add(route1_str)
                    continue

                # 在当前航线 *之后* 的航线中查找反向航线
                found_reverse = False
                for j in range(i + 1, len(route_list)):
                    route2_str = route_list[j]
                    if route2_str == reversed_route1_str:
                        if route2_str in processed_routes: # 如果反向的那个已经被处理了，也跳过
                            continue

                        print(f"      找到双向航线对: '{route1_str}' (索引 {route1_index}) <-> '{route2_str}' (索引 {route_data[route2_str]['route_index']})")
                        found_reverse = True
                        route2_info = route_data[route2_str]
                        route2_index = route2_info['route_index']

                        # --- 合并航线行数据 (route1 和 route2) ---
                        # 将 route2 的数据合并到 route1
                        r1_flights = df.loc[route1_index, flights_col_idx]
                        r2_flights = df.loc[route2_index, flights_col_idx]
                        r1_pax = df.loc[route1_index, pax_col_idx]
                        r2_pax = df.loc[route2_index, pax_col_idx]
                        r1_transit = df.loc[route1_index, transit_pax_col_idx]
                        r2_transit = df.loc[route2_index, transit_pax_col_idx]
                        r1_lf = df.loc[route1_index, load_factor_col_idx]
                        r2_lf = df.loc[route2_index, load_factor_col_idx]

                        # 更新 route1 的数据
                        df.loc[route1_index, flights_col_idx] = safe_sum(r1_flights, r2_flights)
                        df.loc[route1_index, pax_col_idx] = safe_sum(r1_pax, r2_pax)
                        df.loc[route1_index, transit_pax_col_idx] = safe_sum(r1_transit, r2_transit)
                        df.loc[route1_index, load_factor_col_idx] = safe_weighted_average(r1_lf, r1_flights, r2_lf, r2_flights)

                        # 标记 route2 行待删除
                        rows_to_delete.add(route2_index)

                        # --- 合并相同航司的数据 ---
                        route1_airlines = route1_info['airline_indices'] # {code: index}
                        route2_airlines = route2_info['airline_indices'] # {code: index}

                        for airline_code, airline1_index in route1_airlines.items():
                            if airline_code in route2_airlines:
                                airline2_index = route2_airlines[airline_code]

                                # 合并这个航司的数据 (airline1 和 airline2)
                                a1_flights = df.loc[airline1_index, flights_col_idx]
                                a2_flights = df.loc[airline2_index, flights_col_idx]
                                a1_pax = df.loc[airline1_index, pax_col_idx]
                                a2_pax = df.loc[airline2_index, pax_col_idx]
                                a1_transit = df.loc[airline1_index, transit_pax_col_idx]
                                a2_transit = df.loc[airline2_index, transit_pax_col_idx]
                                a1_lf = df.loc[airline1_index, load_factor_col_idx]
                                a2_lf = df.loc[airline2_index, load_factor_col_idx]

                                # 更新 airline1 的数据
                                df.loc[airline1_index, flights_col_idx] = safe_sum(a1_flights, a2_flights)
                                df.loc[airline1_index, pax_col_idx] = safe_sum(a1_pax, a2_pax)
                                df.loc[airline1_index, transit_pax_col_idx] = safe_sum(a1_transit, a2_transit)
                                df.loc[airline1_index, load_factor_col_idx] = safe_weighted_average(a1_lf, a1_flights, a2_lf, a2_flights)

                                # 标记 airline2 行待删除
                                rows_to_delete.add(airline2_index)

                        # --- 标记 route2 下所有未匹配的航司行待删除 ---
                        # （因为整个 route2 块将被移除）
                        for airline_code, airline2_index in route2_airlines.items():
                            rows_to_delete.add(airline2_index) # 确保所有 route2 的航司都被标记

                        # 标记这两个航线都已处理
                        processed_routes.add(route1_str)
                        processed_routes.add(route2_str)
                        break # 找到反向匹配后，停止为 route1 搜索

                if not found_reverse:
                    # 如果没有找到反向航线，也要标记 route1 已处理（检查过）
                     processed_routes.add(route1_str)


            # --- 5. 删除标记的行 ---
            if rows_to_delete:
                print(f"      将删除 {len(rows_to_delete)} 行 (反向航线及其航司)。")
                df_cleaned = df.drop(index=list(rows_to_delete))
                # 可选：重置索引，如果需要的话
                # df_cleaned.reset_index(drop=True, inplace=True)
            else:
                print("      没有找到需要合并的双向航线。")
                df_cleaned = df # 保持不变

            processed_sheets[sheet_name] = df_cleaned

        # --- 6. 保存结果到新文件 ---
        if not processed_something:
             print(f"    文件 '{os.path.basename(file_path)}' 中没有找到符合条件的 Sheet 进行处理，不创建输出文件。")
             return "failed", None
        if not processed_sheets:
             print(f"    没有可写入的 Sheet 数据，不创建输出文件 '{os.path.basename(output_filename)}'。")
             return "failed", None

        try:
            with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
                for sheet_name, df_data in processed_sheets.items():
                    # 写入时不包含 pandas 的 index 和 header
                    df_data.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
            print(f"    成功处理并保存到: {os.path.basename(output_filename)}")
            return "success", output_filename
        except Exception as e:
            print(f"    错误: 写入文件 '{os.path.basename(output_filename)}' 时失败。错误: {e}")
            if os.path.exists(output_filename):
                try:
                    os.remove(output_filename)
                    print(f"    已删除不完整的输出文件: {os.path.basename(output_filename)}")
                except OSError as oe:
                    print(f"    无法删除不完整的输出文件: {os.path.basename(output_filename)}. 错误: {oe}")
            return "failed", None

    except FileNotFoundError:
        print(f"    错误: 文件 '{os.path.basename(file_path)}' 未找到。")
        return "failed", None
    except Exception as e:
        print(f"    处理文件 '{os.path.basename(file_path)}' 时发生未预料的严重错误: {e}")
        import traceback
        print("------ 错误详情 ------")
        traceback.print_exc()
        print("----------------------")
        return "failed", None

# --- 主程序 ---
# !!! 确保这个路径和之前的脚本一致 !!!
root_dir = '/Users/steve/PycharmProjects/HGH/集团机场客运数据（2019、2024、2025.01-05）--2025.06.10/集团五场机场吞吐量分析（分公司）统计表'

processed_files_count = 0
failed_files_count = 0
skipped_files_count = 0

print(f"\n开始在目录中搜索并处理 *_客运.xlsx 文件以合并双向航线: {root_dir}")
print("-" * 30)

# 遍历根目录及其所有子目录
for subdir, dirs, files in os.walk(root_dir):
    for filename in files:
        # 检查文件是否是上一步处理的结果
        if filename.lower().endswith('_客运.xlsx') and not filename.startswith('~$'):
            file_full_path = os.path.join(subdir, filename)

            # 调用处理函数
            status, output_name = process_bidirectional_routes(file_full_path)

            if status == "success":
                processed_files_count += 1
            elif status == "skipped":
                skipped_files_count += 1
            else: # status == "failed"
                failed_files_count += 1
            print("-" * 30) # 添加分隔符

print("\n======= 双向航线合并处理完成 =======")
print(f"成功处理并生成合并文件数: {processed_files_count}")
print(f"处理失败或未生成输出的文件数: {failed_files_count}")
print(f"因输出文件已存在而跳过的文件数: {skipped_files_count}")
print("===================================")
