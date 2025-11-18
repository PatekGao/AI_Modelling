import os
import pandas as pd
import re
import numpy as np # Needed for np.nan potentially
import warnings

# Ignore openpyxl warnings about data validation extensions if they occur
warnings.simplefilter(action='ignore', category=UserWarning)

# --- Configuration ---
ROOT_DIR = '/Users/steve/PycharmProjects/HGH/code/pack/WUH'
OUTPUT_FILENAME = '合并后_机场数据汇总_带标志位.xlsx' # Updated output filename
EXCLUDE_SUFFIX = '_生成'
TARGET_SHEET = 'Sheet1'
REPORTER_ROW_TEXT = '填报人：'
INTL_MARKER = '国际航线'
REG_MARKER = '地区航线'
HYPHEN_MARKER = '-' # Character indicating route rows

# --- Helper Function ---
def parse_filename(filename):
    """
    Parses filename like 'xx机场xxxx年xxxxx.xlsx' to extract airport and year.
    Returns (airport, year) or (None, None).
    """
    match = re.match(r'^(.*?)[\s_]*(\d{4})年.*\.xlsx$', filename, re.IGNORECASE)
    if match:
        airport = match.group(1).strip()
        year = int(match.group(2))
        return airport, year
    else:
        print(f"    警告: 无法从文件名 '{filename}' 解析机场和年份。")
        return None, None

def assign_flags(df, section_name):
    """
    Assigns flags ('航司总计', '航线总', '航线分') to a DataFrame section.
    Operates on a DataFrame that starts *after* the section marker row (e.g., '国际航线').
    Returns the DataFrame with the '标志位' column added.
    """
    if df.empty:
        return df # Return empty df if nothing to process

    # Ensure the first column is treated as string for contains check
    first_col_name = df.columns[0]
    df[first_col_name] = df[first_col_name].astype(str)

    # Find the index of the first row containing the hyphen marker in the first column
    try:
        # Use .str.contains, handle potential NaN with na=False
        first_hyphen_index = df[df[first_col_name].str.contains(HYPHEN_MARKER, na=False)].index[0]
        # first_hyphen_index now refers to the index *within the df*
    except IndexError:
        # No hyphen found in this section
        first_hyphen_index = len(df) # Set index beyond the end
        print(f"      在 {section_name} 部分未找到含 '{HYPHEN_MARKER}' 的行，全部标记为 '航司总计'。")

    # Initialize the flag column
    df['标志位'] = np.nan # Or use ''

    # Assign '航司总计' up to the first hyphen row (exclusive)
    # Use .loc with index slicing for assignment
    # Get the integer position corresponding to the index label
    try:
        # Find the integer position of the first hyphen index label
        first_hyphen_pos = df.index.get_loc(first_hyphen_index)
    except KeyError:
         # This happens if first_hyphen_index was set to len(df) because no hyphen was found
         first_hyphen_pos = len(df)

    df.iloc[:first_hyphen_pos, df.columns.get_loc('标志位')] = '航司总计'


    # Assign '航线总' and '航线分' from the first hyphen row onwards
    if first_hyphen_pos < len(df):
        # Condition for '航线总': index >= first_hyphen_pos AND first col contains hyphen
        condition_route_total = (df.index >= first_hyphen_index) & (df[first_col_name].str.contains(HYPHEN_MARKER, na=False))
        df.loc[condition_route_total, '标志位'] = '航线总'

        # Condition for '航线分': index >= first_hyphen_pos AND first col DOES NOT contain hyphen
        condition_route_detail = (df.index >= first_hyphen_index) & (~df[first_col_name].str.contains(HYPHEN_MARKER, na=False))
        df.loc[condition_route_detail, '标志位'] = '航线分'

    # Handle cases where the flag might still be NaN (shouldn't happen with above logic, but as safety)
    df['标志位'] = df['标志位'].fillna('未知') # Or handle differently

    return df


# --- Main Processing Logic ---
all_data_list = []
processed_files_count = 0
skipped_files_count = 0
error_files_count = 0

print(f"开始在目录中搜索并处理文件: {ROOT_DIR}")
print(f"将跳过名称以 '{EXCLUDE_SUFFIX}' 结尾的文件夹。")
print("-" * 30)

# Walk through the directory structure
for subdir, dirs, files in os.walk(ROOT_DIR):
    dirs[:] = [d for d in dirs if not d.endswith(EXCLUDE_SUFFIX)]
    current_folder_name = os.path.basename(subdir)
    print(f"正在检查文件夹: {current_folder_name}")

    for filename in files:
        if filename.lower().endswith('.xlsx') and not filename.startswith('~$'):
            file_full_path = os.path.join(subdir, filename)
            print(f"  -- 处理文件: {filename}")

            airport, year = parse_filename(filename)
            if airport is None or year is None:
                print(f"      跳过文件: 无法从文件名解析机场/年份。")
                skipped_files_count += 1
                continue

            try:
                df = pd.read_excel(file_full_path, sheet_name=TARGET_SHEET, header=None)
                if df.empty:
                    print(f"      跳过文件: Sheet '{TARGET_SHEET}' 为空。")
                    skipped_files_count += 1
                    continue

                # 1. Delete reporter rows
                rows_before = len(df)
                df = df[df[0].astype(str).str.strip() != REPORTER_ROW_TEXT]
                rows_after = len(df)
                if rows_before > rows_after:
                    print(f"      已删除 {rows_before - rows_after} 行 '填报人：'。")

                # 2. Delete first two rows
                if len(df) >= 2:
                    df = df.iloc[2:].reset_index(drop=True)
                    print("      已删除前两行。")
                else:
                    print(f"      跳过文件: 删除行后数据不足。")
                    skipped_files_count += 1
                    continue

                if df.empty:
                    print(f"      跳过文件: 删除行后数据为空。")
                    skipped_files_count += 1
                    continue

                # 3. Find marker rows and extract header
                header = df.iloc[0].tolist()
                df_data = df.iloc[1:].reset_index(drop=True)
                df_data.columns = header

                # Find indices of marker rows in the *first column*
                try:
                    intl_marker_index = df_data[df_data.iloc[:, 0].astype(str).str.strip() == INTL_MARKER].index[0]
                except IndexError:
                    print(f"      警告: 文件 '{filename}' 未找到 '{INTL_MARKER}' 标记。")
                    intl_marker_index = -1

                try:
                    reg_marker_index = df_data[df_data.iloc[:, 0].astype(str).str.strip() == REG_MARKER].index[0]
                except IndexError:
                    print(f"      警告: 文件 '{filename}' 未找到 '{REG_MARKER}' 标记。")
                    reg_marker_index = len(df_data) # Treat as end of data if not found

                # 4. Split data into International and Regional sections
                df_intl = pd.DataFrame(columns=header)
                df_reg = pd.DataFrame(columns=header)

                if intl_marker_index != -1:
                    # Intl data: from row *after* INTL_MARKER up to REG_MARKER (exclusive)
                    df_intl = df_data.iloc[intl_marker_index + 1 : reg_marker_index].copy()
                    # Regional data: from row *after* REG_MARKER to the end
                    if reg_marker_index < len(df_data):
                         df_reg = df_data.iloc[reg_marker_index + 1 :].copy()
                    elif reg_marker_index == len(df_data):
                         print(f"      '{REG_MARKER}' 未找到或在末尾，无地区数据（或国际数据延伸至末尾）。")
                else:
                     print(f"      未找到 '{INTL_MARKER}'，无法明确划分国际/地区数据。")


                # 5. Assign Flags and Add Metadata
                data_extracted_from_file = False # Flag to track if any rows were added

                if not df_intl.empty:
                    print(f"      处理国际部分...")
                    df_intl = assign_flags(df_intl, "国际")
                    df_intl.insert(0, '机场', airport)
                    df_intl.insert(1, '年份', year)
                    df_intl.insert(2, '类型', '国际')
                    # Reorder to put '标志位' after '类型'
                    flag_col = df_intl.pop('标志位')
                    df_intl.insert(3, '标志位', flag_col)
                    all_data_list.append(df_intl)
                    print(f"      提取到 {len(df_intl)} 行国际数据 (含标志位)。")
                    data_extracted_from_file = True


                if not df_reg.empty:
                    print(f"      处理地区部分...")
                    df_reg = assign_flags(df_reg, "地区")
                    df_reg.insert(0, '机场', airport)
                    df_reg.insert(1, '年份', year)
                    df_reg.insert(2, '类型', '地区')
                    # Reorder to put '标志位' after '类型'
                    flag_col = df_reg.pop('标志位')
                    df_reg.insert(3, '标志位', flag_col)
                    all_data_list.append(df_reg)
                    print(f"      提取到 {len(df_reg)} 行地区数据 (含标志位)。")
                    data_extracted_from_file = True

                if data_extracted_from_file:
                     processed_files_count += 1
                else:
                     print(f"      未能从文件 '{filename}' 提取任何分类数据。")
                     # Increment skipped only if parsing was ok but no data sections found/processed
                     if airport is not None and year is not None:
                         skipped_files_count += 1


            except FileNotFoundError:
                print(f"      错误: 文件未找到: {filename}")
                error_files_count += 1
            except Exception as e:
                print(f"      错误: 处理文件 '{filename}' 时发生意外错误: {e}")
                import traceback
                print("------ 错误详情 ------")
                traceback.print_exc()
                print("----------------------")
                error_files_count += 1
            print("-" * 20)

# --- Combine and Save ---
if not all_data_list:
    print("\n未收集到任何数据，无法生成汇总文件。")
else:
    print("\n正在合并所有提取的数据...")
    try:
        # Ensure all dataframes have the same columns before concat, especially '标志位'
        # (Should be handled by assign_flags, but good practice)
        final_df = pd.concat(all_data_list, ignore_index=True)

        # Define output path
        output_path = os.path.join(os.path.dirname(ROOT_DIR), OUTPUT_FILENAME)

        print(f"正在将合并后的数据 ({len(final_df)} 行) 写入到: {output_path}")
        final_df.to_excel(output_path, index=False, engine='openpyxl')
        print("文件写入成功！")

    except Exception as e:
        print(f"\n错误: 合并数据或写入 Excel 文件时失败: {e}")
        error_files_count += 1

print("\n======= 处理完成 =======")
print(f"成功处理并提取数据的文件数: {processed_files_count}")
print(f"因无法解析/数据为空/无分类数据而跳过的文件数: {skipped_files_count}")
print(f"处理过程中发生错误的文件数: {error_files_count}")
if all_data_list:
    print(f"汇总文件已生成: {output_path}")
else:
    print("未生成汇总文件。")
print("========================")
