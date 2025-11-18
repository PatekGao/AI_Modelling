import os
import pandas as pd
import warnings

# 忽略 pandas 读取 Excel 文件时可能出现的某些警告 (例如样式丢失)
warnings.simplefilter(action='ignore', category=UserWarning)

def find_first_row_index(df, col_index, search_value, start_after_index=-1):
    """
    在 DataFrame 的指定列中查找第一个等于 search_value 的行的索引。
    可以指定从哪个索引之后开始查找。
    """
    try:
        # 从指定行之后开始切片
        search_area = df.iloc[start_after_index + 1:]
        # 在指定列 (col_index) 中查找值
        # 使用 .astype(str) 确保比较的是字符串，避免类型问题
        matches = search_area[search_area[col_index].astype(str) == str(search_value)]
        if not matches.empty:
            return matches.index[0] # 返回第一个匹配项的原始索引
    except IndexError:
        # 如果列索引不存在
        print(f"    警告: 列索引 {col_index} 不存在。")
    except Exception as e:
        print(f"    查找 '{search_value}' 时出错: {e}")
    return None # 未找到

def find_first_row_containing(df, col_index, search_string, start_after_index=-1):
    """
    在 DataFrame 的指定列中查找第一个包含 search_string 的行的索引。
    可以指定从哪个索引之后开始查找。
    """
    try:
        # 从指定行之后开始切片
        search_area = df.iloc[start_after_index + 1:]
        # 在指定列 (col_index) 中查找包含子字符串的行
        # 使用 .astype(str).str.contains() 处理 NaN 和非字符串类型
        matches = search_area[search_area[col_index].astype(str).str.contains(search_string, na=False)]
        if not matches.empty:
            return matches.index[0] # 返回第一个匹配项的原始索引
    except IndexError:
        # 如果列索引不存在
        print(f"    警告: 列索引 {col_index} 不存在。")
    except Exception as e:
        print(f"    查找包含 '{search_string}' 的行时出错: {e}")
    return None # 未找到

def process_excel_file(file_path):
    """处理单个 Excel 文件"""
    print(f"--- 正在处理: {file_path} ---")
    try:
        # 1. 打开 sheet1
        # 使用 header=None 读取，这样第一行就是索引 0，第三行就是索引 2
        # 使用 engine='openpyxl' 确保兼容性
        try:
            df_sheet1 = pd.read_excel(file_path, sheet_name='Sheet1', header=None, engine='openpyxl')
        except Exception as e:
            print(f"    错误: 无法读取文件 '{os.path.basename(file_path)}' 的 Sheet1. 可能文件已损坏或 Sheet1 不存在。错误: {e}")
            return False

        if df_sheet1.empty:
            print(f"    警告: 文件 '{os.path.basename(file_path)}' 的 Sheet1 是空的，跳过。")
            return False

        # 检查第一列是否存在 (列索引为 0)
        if 0 not in df_sheet1.columns:
            print(f"    错误: 文件 '{os.path.basename(file_path)}' 的 Sheet1 没有第一列 (索引 0)，无法继续处理。")
            return False

        # 2. 删除第一列内容为 "填报人：" 的行
        initial_rows = len(df_sheet1)
        # 使用 .astype(str).str.contains() 来安全地检查，即使列中有非字符串数据
        rows_to_drop = df_sheet1[df_sheet1[0].astype(str).str.contains("填报人：", na=False)].index
        df_sheet1 = df_sheet1.drop(rows_to_drop)
        # 重置索引，方便后续使用 iloc 按位置切片
        df_sheet1.reset_index(drop=True, inplace=True)
        print(f"    已删除 {len(rows_to_drop)} 行包含 '填报人：'.")

        # 检查删除后是否还有足够的行 (至少需要 3 行来获取标题)
        if len(df_sheet1) < 3:
            print(f"    错误: 删除 '填报人' 行后，文件 '{os.path.basename(file_path)}' 的 Sheet1 行数不足 (<3)，无法获取标题行。")
            return False

        # 3. 获取第三行 (现在索引是 2) 作为标题行模板
        # 使用 .iloc[[2]] 获取单行 DataFrame，保持格式一致性
        header_row_template = df_sheet1.iloc[[2]]

        # --- 处理国际航线 ---
        intl_stats_data = []
        intl_airline_stats_data = []

        # 查找 "国际航线" 所在的行索引
        intl_start_index = find_first_row_index(df_sheet1, 0, "国际航线")

        if intl_start_index is not None:
            print(f"    找到 '国际航线' 在原始索引 {intl_start_index} (删除行后)。")
            # 查找 "国际航线" 行之后第一个包含 "-" 的行 (标志行)
            intl_marker_index = find_first_row_containing(df_sheet1, 0, "-", start_after_index=intl_start_index)

            if intl_marker_index is not None:
                print(f"    找到国际航线标志行 ('-') 在原始索引 {intl_marker_index}。")
                # 复制 "国际航线行" 到 "标志行" 之前一行
                intl_stats_data = df_sheet1.loc[intl_start_index:intl_marker_index-1]
                # 复制从 "标志行" 开始到最后
                intl_airline_stats_data = df_sheet1.loc[intl_marker_index:]
            else:
                print(f"    警告: 未找到 '国际航线' 后的标志行 ('-')。将 '国际航线' 及之后所有行放入 '国际航司统计'。")
                # 如果没找到标志行，则从 "国际航线" 开始的所有行都属于第一部分
                intl_stats_data = df_sheet1.loc[intl_start_index:]
                # 航空公司部分将为空 (只有标题)
                intl_airline_stats_data = pd.DataFrame() # 创建空的 DataFrame

            # 组合数据和标题行
            df_intl_stats = pd.concat([header_row_template, intl_stats_data], ignore_index=True)
            df_intl_airline_stats = pd.concat([header_row_template, intl_airline_stats_data], ignore_index=True)
            print(f"    准备 '国际航司统计' ({len(df_intl_stats)} 行), '国际航线航司统计' ({len(df_intl_airline_stats)} 行)。")

        else:
            print(f"    警告: 文件 '{os.path.basename(file_path)}' 未找到 '国际航线' 行。将跳过国际航线相关表格的创建。")
            df_intl_stats = pd.DataFrame() # 创建空的 DataFrame
            df_intl_airline_stats = pd.DataFrame()

        # --- 处理地区航线 ---
        regional_stats_data = []
        regional_airline_stats_data = []

        # 查找 "地区航线" 所在的行索引
        regional_start_index = find_first_row_index(df_sheet1, 0, "地区航线")

        if regional_start_index is not None:
            print(f"    找到 '地区航线' 在原始索引 {regional_start_index} (删除行后)。")
            # 查找 "地区航线" 行之后第一个包含 "-" 的行 (标志行)
            regional_marker_index = find_first_row_containing(df_sheet1, 0, "-", start_after_index=regional_start_index)

            if regional_marker_index is not None:
                print(f"    找到地区航线标志行 ('-') 在原始索引 {regional_marker_index}。")
                # 复制 "地区航线行" 到 "标志行" 之前一行
                regional_stats_data = df_sheet1.loc[regional_start_index:regional_marker_index-1]
                # 复制从 "标志行" 开始到最后
                regional_airline_stats_data = df_sheet1.loc[regional_marker_index:]
            else:
                print(f"    警告: 未找到 '地区航线' 后的标志行 ('-')。将 '地区航线' 及之后所有行放入 '地区航司统计'。")
                # 如果没找到标志行，则从 "地区航线" 开始的所有行都属于第一部分
                regional_stats_data = df_sheet1.loc[regional_start_index:]
                # 航空公司部分将为空 (只有标题)
                regional_airline_stats_data = pd.DataFrame() # 创建空的 DataFrame

            # 组合数据和标题行
            df_regional_stats = pd.concat([header_row_template, regional_stats_data], ignore_index=True)
            df_regional_airline_stats = pd.concat([header_row_template, regional_airline_stats_data], ignore_index=True)
            print(f"    准备 '地区航司统计' ({len(df_regional_stats)} 行), '地区航线航司统计' ({len(df_regional_airline_stats)} 行)。")

        else:
            print(f"    警告: 文件 '{os.path.basename(file_path)}' 未找到 '地区航线' 行。将跳过地区航线相关表格的创建。")
            df_regional_stats = pd.DataFrame() # 创建空的 DataFrame
            df_regional_airline_stats = pd.DataFrame()

        # --- 保存结果到新文件 ---
        # 检查是否有任何数据被处理生成
        if df_intl_stats.empty and df_intl_airline_stats.empty and df_regional_stats.empty and df_regional_airline_stats.empty:
             print(f"    没有生成任何有效的统计表，跳过为 '{os.path.basename(file_path)}' 创建输出文件。")
             return False # 标记为未成功处理 (因为没有输出)

        # 构建输出文件名
        base, ext = os.path.splitext(file_path)
        output_filename = f"{base}_处理后{ext}"

        # 使用 ExcelWriter 写入多个 sheet
        try:
            with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
                # 只写入有内容的 DataFrame
                if not df_intl_stats.empty:
                    df_intl_stats.to_excel(writer, sheet_name='国际航司统计', index=False, header=False)
                if not df_intl_airline_stats.empty:
                    df_intl_airline_stats.to_excel(writer, sheet_name='国际航线航司统计', index=False, header=False)
                if not df_regional_stats.empty:
                    df_regional_stats.to_excel(writer, sheet_name='地区航司统计', index=False, header=False)
                if not df_regional_airline_stats.empty:
                    df_regional_airline_stats.to_excel(writer, sheet_name='地区航线航司统计', index=False, header=False)
            print(f"    成功处理并保存到: {os.path.basename(output_filename)}")
            return True
        except Exception as e:
            print(f"    错误: 写入文件 '{os.path.basename(output_filename)}' 时失败。错误: {e}")
            # 尝试删除可能已创建的不完整文件
            if os.path.exists(output_filename):
                try:
                    os.remove(output_filename)
                    print(f"    已删除不完整的输出文件: {os.path.basename(output_filename)}")
                except OSError as oe:
                    print(f"    无法删除不完整的输出文件: {os.path.basename(output_filename)}. 错误: {oe}")
            return False

    except Exception as e:
        print(f"    处理文件 '{os.path.basename(file_path)}' 时发生未预料的严重错误: {e}")
        import traceback
        print("------ 错误详情 ------")
        traceback.print_exc()
        print("----------------------")
        return False

# --- 主程序 ---
# !!! 修改为你的实际根目录 !!!
root_dir = '/Users/steve/PycharmProjects/HGH/code/pack/WUH'

processed_files_count = 0
failed_files_count = 0
skipped_files_count = 0

print(f"开始在目录中搜索并处理 XLSX 文件: {root_dir}")
print("-" * 30)

# 遍历根目录及其所有子目录
for subdir, dirs, files in os.walk(root_dir):
    for filename in files:
        # 检查文件扩展名是否为 .xlsx，且不是临时文件 (通常以 ~$ 开头)
        if filename.lower().endswith('.xlsx') and not filename.startswith('~$'):
            # 检查文件名是否已包含 "_处理后"，避免重复处理
            if '_处理后' in filename:
                print(f"--- 跳过已处理文件: {filename} ---")
                skipped_files_count += 1
                continue

            file_full_path = os.path.join(subdir, filename)

            # 调用处理函数
            success = process_excel_file(file_full_path)

            if success:
                processed_files_count += 1
            else:
                failed_files_count += 1
            print("-" * 30) # 添加分隔符

print("\n======= 处理完成 =======")
print(f"成功处理文件数: {processed_files_count}")
print(f"处理失败或未生成输出的文件数: {failed_files_count}")
print(f"跳过的已处理文件数: {skipped_files_count}")
print("========================")
