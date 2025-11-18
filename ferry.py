import os
import pandas as pd
import warnings

# 忽略 pandas 读取 Excel 文件时可能出现的某些警告
warnings.simplefilter(action='ignore', category=UserWarning)
# 忽略未来版本 pandas 可能产生的警告
warnings.simplefilter(action='ignore', category=FutureWarning)

def find_col_index(columns, col_name):
    """在列名列表中查找指定列名的索引"""
    try:
        # 清理列名中的潜在空格并进行比较
        cleaned_columns = [str(c).strip() for c in columns]
        return cleaned_columns.index(col_name)
    except ValueError:
        return None # 未找到

def process_passenger_data(file_path):
    """处理 _处理后.xlsx 文件，删除旅客和过站旅客均为空的行"""
    print(f"--- 开始处理客运数据: {os.path.basename(file_path)} ---")
    output_filename = file_path.replace('_处理后.xlsx', '_客运.xlsx')

    # 检查输出文件是否已存在，避免重复处理或覆盖
    if os.path.exists(output_filename):
        print(f"    跳过: 输出文件 '{os.path.basename(output_filename)}' 已存在。")
        return "skipped", output_filename # 返回特殊状态

    try:
        # 使用 ExcelFile 可以先获取所有 sheet 名称，而无需立即加载所有数据
        xls = pd.ExcelFile(file_path, engine='openpyxl')
        sheet_names = xls.sheet_names

        if not sheet_names:
            print(f"    警告: 文件 '{os.path.basename(file_path)}' 不包含任何 sheet，跳过。")
            return "failed", None

        cleaned_sheets = {}
        total_rows_dropped = 0

        for sheet_name in sheet_names:
            print(f"    正在处理 Sheet: '{sheet_name}'")
            # 读取 sheet，将第一行作为 header
            try:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=0, engine='openpyxl')
            except Exception as e:
                print(f"      错误: 无法读取 Sheet '{sheet_name}'. 错误: {e}")
                continue # 跳过这个 sheet

            if df.empty:
                print("      Sheet 为空，无需处理。")
                # 仍然需要将空（或只有标题的）sheet 添加到输出，以保持结构
                # 但我们需要原始的“无header”读取方式来获取标题行本身
                try:
                    df_original_header = pd.read_excel(xls, sheet_name=sheet_name, header=None, engine='openpyxl').iloc[[0]]
                    cleaned_sheets[sheet_name] = df_original_header
                except Exception: # 如果连读取header=None都失败，就创建一个空的
                     cleaned_sheets[sheet_name] = pd.DataFrame()
                continue

            # 查找“旅客”和“过站旅客”列的索引
            passenger_col_name = "旅客"
            transit_passenger_col_name = "过站旅客"

            # 使用 df.columns (读取时 header=0 得到的列名)
            passenger_col_idx = find_col_index(df.columns, passenger_col_name)
            transit_passenger_col_idx = find_col_index(df.columns, transit_passenger_col_name)

            if passenger_col_idx is None or transit_passenger_col_idx is None:
                missing_cols = []
                if passenger_col_idx is None:
                    missing_cols.append(f"'{passenger_col_name}'")
                if transit_passenger_col_idx is None:
                    missing_cols.append(f"'{transit_passenger_col_name}'")
                print(f"      警告: 在 Sheet '{sheet_name}' 中未找到列: {', '.join(missing_cols)}。将不对此 Sheet 执行行删除操作。")
                # 即使不处理，也要将原始数据（包括标题行）放入结果
                # 需要重新读取，这次不带 header，然后添加数据部分
                try:
                    df_original = pd.read_excel(xls, sheet_name=sheet_name, header=None, engine='openpyxl')
                    cleaned_sheets[sheet_name] = df_original
                except Exception as e:
                     print(f"      错误: 重新读取 Sheet '{sheet_name}' 以保留原始数据时失败: {e}")
                     cleaned_sheets[sheet_name] = pd.DataFrame() # 放一个空的以防万一
                continue # 处理下一个 sheet

            # 获取实际的列名（可能包含空格等，但我们用索引来操作更安全）
            # 使用 .iloc[:, idx] 通过索引访问列，避免列名本身的问题
            passenger_col_actual_name = df.columns[passenger_col_idx]
            transit_passenger_col_actual_name = df.columns[transit_passenger_col_idx]

            # 找出两列都为空（NaN）的行的索引
            # 注意：df 的索引是相对于 header=0 读取后的，从 0 开始代表数据的第一行
            rows_to_drop_indices = df[
                pd.isna(df.iloc[:, passenger_col_idx]) & pd.isna(df.iloc[:, transit_passenger_col_idx])
            ].index

            rows_dropped_count = len(rows_to_drop_indices)
            total_rows_dropped += rows_dropped_count

            if rows_dropped_count > 0:
                print(f"      将删除 {rows_dropped_count} 行 (旅客和过站旅客均为空)。")
                df_cleaned = df.drop(rows_to_drop_indices)
            else:
                print("      没有需要删除的行。")
                df_cleaned = df # 保持不变

            # --- 准备写入 ---
            # 我们需要将标题行和清理后的数据合并，然后写入时不写 header
            # 获取原始标题行（来自 df 的列名）
            header_df = pd.DataFrame([df.columns], columns=df.columns)
            # 将清理后的数据（df_cleaned）的列名重置为默认数字索引，避免与标题行冲突
            df_cleaned.columns = range(df_cleaned.shape[1])
            # 将标题行 DataFrame 的列名也重置为默认数字索引
            header_df.columns = range(header_df.shape[1])

            # 合并标题行和数据行
            df_to_write = pd.concat([header_df, df_cleaned], ignore_index=True)

            cleaned_sheets[sheet_name] = df_to_write


        # --- 保存结果到新文件 ---
        if not cleaned_sheets:
             print(f"    没有可写入的 Sheet 数据，不创建输出文件 '{os.path.basename(output_filename)}'。")
             return "failed", None

        try:
            with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
                for sheet_name, df_data in cleaned_sheets.items():
                    # 写入时不包含 pandas 的 index 和 header
                    df_data.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
            print(f"    成功处理并保存到: {os.path.basename(output_filename)}")
            return "success", output_filename
        except Exception as e:
            print(f"    错误: 写入文件 '{os.path.basename(output_filename)}' 时失败。错误: {e}")
            # 尝试删除可能已创建的不完整文件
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
# !!! 确保这个路径和第一个脚本使用的根目录一致 !!!
root_dir = '/Users/steve/PycharmProjects/HGH/集团机场客运数据（2019、2024、2025.01-05）--2025.06.10/集团五场机场吞吐量分析（分公司）统计表'

processed_files_count = 0
failed_files_count = 0
skipped_files_count = 0

print(f"\n开始在目录中搜索并处理 *_处理后.xlsx 文件: {root_dir}")
print("-" * 30)

# 遍历根目录及其所有子目录
for subdir, dirs, files in os.walk(root_dir):
    for filename in files:
        # 检查文件是否是上一步处理的结果
        if filename.lower().endswith('_处理后.xlsx') and not filename.startswith('~$'):
            file_full_path = os.path.join(subdir, filename)

            # 调用处理函数
            status, output_name = process_passenger_data(file_full_path)

            if status == "success":
                processed_files_count += 1
            elif status == "skipped":
                skipped_files_count += 1
            else: # status == "failed"
                failed_files_count += 1
            print("-" * 30) # 添加分隔符

print("\n======= 客运数据处理完成 =======")
print(f"成功处理并生成客运文件数: {processed_files_count}")
print(f"处理失败的文件数: {failed_files_count}")
print(f"因输出文件已存在而跳过的文件数: {skipped_files_count}")
print("==============================")
