import os
import pandas as pd
import warnings

# Ignore warnings if necessary
warnings.simplefilter(action='ignore', category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

# --- Configuration ---
BASE_DIR = '/Users/steve/PycharmProjects/HGH/集团机场客运数据（2019、2024、2025.01-05）--2025.06.10'
FILENAME = '合并后_机场数据汇总_最终版.xlsx'
OUTPUT_FILENAME = '合并后_机场数据汇总_最终版_v2.xlsx' # Save to a new file to avoid data loss on error
SHEET_DATA = 'Sheet1'
SHEET_LOOKUP = 'DOM_LOOKUP' # Name of the sheet with domestic airports
COL_DOMESTIC_AIRPORT_LOOKUP = '国内机场' # Column name in DOM_LOOKUP sheet

# Column names in the main data sheet (Sheet1)
COL_AIRPORT = '机场'
COL_ROUTE_UNDIRECTED = '航线无方向'
COL_WAYPOINT_INT = '航点(INT)'
# COL_SEGMENTS = '航线段数' # We will calculate this from COL_ROUTE_UNDIRECTED

NULL_VALUE = "NULL" # The value used for NULL in the route column

# --- Helper Function ---

def extract_home_airport(airport_string):
    """Extracts 'xx' from 'xx机场'."""
    if isinstance(airport_string, str) and airport_string.endswith('机场'):
        return airport_string[:-2].strip()
    return str(airport_string).strip() # Return stripped string otherwise

# --- Main Processing Logic ---

input_file_path = os.path.join(BASE_DIR, FILENAME)
output_file_path = os.path.join(BASE_DIR, OUTPUT_FILENAME)

print(f"开始处理文件: {input_file_path}")
print(f"国内机场信息将在 Sheet '{SHEET_LOOKUP}' 的 '{COL_DOMESTIC_AIRPORT_LOOKUP}' 列查找。")
print(f"结果将保存到: {output_file_path}")

try:
    # Read both sheets
    try:
        excel_data = pd.read_excel(input_file_path, sheet_name=[SHEET_DATA, SHEET_LOOKUP])
        df = excel_data[SHEET_DATA]
        df_lookup = excel_data[SHEET_LOOKUP]
        print(f"成功读取 Sheet '{SHEET_DATA}' ({len(df)} 行) 和 Sheet '{SHEET_LOOKUP}' ({len(df_lookup)} 行)。")
    except FileNotFoundError:
        print(f"错误: 输入文件未找到: {input_file_path}")
        exit()
    except KeyError as e:
        print(f"错误: 找不到所需的 Sheet: {e}。请确保文件包含 '{SHEET_DATA}' 和 '{SHEET_LOOKUP}'。")
        exit()
    except Exception as e:
        print(f"错误: 读取 Excel 文件时出错: {e}")
        exit()


    # --- Prepare Domestic Airport Lookup ---
    if COL_DOMESTIC_AIRPORT_LOOKUP not in df_lookup.columns:
        print(f"错误: 在 Sheet '{SHEET_LOOKUP}' 中找不到列 '{COL_DOMESTIC_AIRPORT_LOOKUP}'。")
        exit()

    # Create a set of domestic airports for fast lookups. Clean the names.
    domestic_airports = set(df_lookup[COL_DOMESTIC_AIRPORT_LOOKUP].dropna().astype(str).str.strip())
    print(f"加载了 {len(domestic_airports)} 个国内机场名称到查找集。")
    if not domestic_airports:
        print(f"警告: 未从 '{SHEET_LOOKUP}' 加载任何国内机场信息。所有机场将被视为国际机场。")


    # --- Check and Prepare Main DataFrame ---
    required_cols = [COL_AIRPORT, COL_ROUTE_UNDIRECTED, COL_WAYPOINT_INT]
    if not all(col in df.columns for col in required_cols):
        missing = [col for col in required_cols if col not in df.columns]
        print(f"错误: 主数据 Sheet '{SHEET_DATA}' 缺少必需列: {missing}")
        # If COL_WAYPOINT_INT is missing, we can create it.
        if COL_WAYPOINT_INT in missing:
            print(f"列 '{COL_WAYPOINT_INT}' 不存在，将创建该列。")
            df[COL_WAYPOINT_INT] = None # Initialize the column
            missing.remove(COL_WAYPOINT_INT)
        if missing: # If other essential columns are still missing
             print(f"错误: 无法继续，缺少核心列: {missing}")
             exit()
    else:
         # Ensure the target column is suitable for updates (e.g., object type)
         # And maybe clear existing values if re-running
         print(f"准备更新现有的 '{COL_WAYPOINT_INT}' 列。")
         # df[COL_WAYPOINT_INT] = None # Uncomment this line to clear existing values before processing


    # --- Process Each Row ---
    print("开始逐行处理并填充 '航点(INT)' 列...")
    processed_rows = 0
    skipped_null = 0
    errors_this_run = 0

    # Use iterrows for row-by-row logic
    for index, row in df.iterrows():
        route_str = row[COL_ROUTE_UNDIRECTED]
        airport_str = row[COL_AIRPORT]
        waypoint_int = None # Default value for the cell in this iteration

        # 1. Skip NULL routes
        if pd.isna(route_str) or str(route_str).strip() == NULL_VALUE:
            skipped_null += 1
            # Ensure the cell is empty or None if skipped
            df.at[index, COL_WAYPOINT_INT] = None
            continue

        # 2. Extract home airport and route nodes
        try:
            home_airport = extract_home_airport(airport_str)
            # Split route, strip whitespace from each part, remove empty parts
            nodes = [node.strip() for node in str(route_str).split('-') if node.strip()]
            num_nodes = len(nodes)

            if num_nodes == 0: # Should not happen with non-NULL check, but safety
                 print(f"  警告: 行 {index+2} 的 '{COL_ROUTE_UNDIRECTED}' 解析后为空: '{route_str}'")
                 errors_this_run += 1
                 df.at[index, COL_WAYPOINT_INT] = "解析错误"
                 continue

            # Calculate number of segments (航线段数)
            num_segments = num_nodes - 1

            # 3. Logic based on number of segments
            if num_segments == 0: # Only one node (likely just the home airport)
                # No other node to assign
                waypoint_int = None # Or perhaps a specific marker like "单点航线"?
            elif num_segments == 1:
                # Route is Home-Other or Other-Home. Find 'Other'.
                # The previous script should ensure it's Home-Other format.
                if nodes[0] == home_airport and num_nodes == 2:
                    waypoint_int = nodes[1]
                elif nodes[1] == home_airport and num_nodes == 2:
                     waypoint_int = nodes[0] # Should not happen if previous script worked
                     print(f"  注意: 行 {index+2} 的单段航线未以本场 '{home_airport}' 开头: '{route_str}'")
                else:
                     # This case means home_airport wasn't found or num_nodes != 2
                     print(f"  警告: 行 {index+2} 无法确定单段航线的非本场节点: '{route_str}', 本场: '{home_airport}'")
                     waypoint_int = "处理错误"
                     errors_this_run += 1

            elif num_segments > 1:
                # Find the closest international node
                try:
                    home_index = nodes.index(home_airport)
                except ValueError:
                    print(f"  警告: 行 {index+2} 的本场 '{home_airport}' 未在航线节点中找到: '{route_str}'")
                    waypoint_int = "本场缺失"
                    errors_this_run += 1
                    df.at[index, COL_WAYPOINT_INT] = waypoint_int
                    continue # Skip to next row

                found_intl = False
                # Search outwards from home_index
                for distance in range(1, num_nodes):
                    # Check node before home_airport
                    prev_index = home_index - distance
                    if prev_index >= 0:
                        node_to_check = nodes[prev_index]
                        if node_to_check not in domestic_airports:
                            waypoint_int = node_to_check
                            found_intl = True
                            break # Found closest international

                    # Check node after home_airport
                    next_index = home_index + distance
                    if next_index < num_nodes:
                        node_to_check = nodes[next_index]
                        if node_to_check not in domestic_airports:
                            waypoint_int = node_to_check
                            found_intl = True
                            break # Found closest international

                if not found_intl:
                    # print(f"  信息: 行 {index+2} 的多段航线未找到国际节点: '{route_str}'")
                    waypoint_int = "无国际点" # Or None

            # 4. Update the DataFrame cell
            df.at[index, COL_WAYPOINT_INT] = waypoint_int
            processed_rows += 1

        except Exception as e:
            print(f"  错误: 处理行 {index+2} 时发生意外错误: {e}")
            print(f"    数据: Airport='{airport_str}', Route='{route_str}'")
            df.at[index, COL_WAYPOINT_INT] = "处理异常"
            errors_this_run += 1
            # Optionally add traceback here for debugging
            # import traceback
            # traceback.print_exc()


    print(f"\n处理完成。共处理 {processed_rows} 行有效数据。")
    print(f"跳过了 {skipped_null} 行 'NULL' 航线。")
    if errors_this_run > 0:
        print(f"在处理过程中记录了 {errors_this_run} 个警告/错误 (详见上面日志)。")

    # --- Save Output ---
    print(f"\n准备将更新后的数据保存到: {output_file_path}")
    try:
        # Use ExcelWriter to save back to the same file if needed, but saving to new is safer
        # To overwrite original: output_file_path = input_file_path
        df.to_excel(output_file_path, index=False, sheet_name=SHEET_DATA, engine='openpyxl')
        # Note: This will only save Sheet1. If you need to preserve other sheets like DOM_LOOKUP,
        # you need to use ExcelWriter and write both DataFrames.
        # Example using ExcelWriter to preserve other sheets:
        # with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
        #     df.to_excel(writer, sheet_name=SHEET_DATA, index=False)
        #     # Read other sheets from original and write them back if needed
        #     original_sheets = pd.read_excel(input_file_path, sheet_name=None)
        #     for sheet_name, df_original in original_sheets.items():
        #         if sheet_name != SHEET_DATA:
        #             df_original.to_excel(writer, sheet_name=sheet_name, index=False)

        print("文件保存成功！")

    except Exception as e:
        print(f"错误: 保存文件时失败: {e}")
        print("请确保文件未被其他程序打开，并且您有写入权限。")

except Exception as e:
    print(f"\n处理过程中发生未预料的严重错误: {e}")
    import traceback
    print("------ 错误详情 ------")
    traceback.print_exc()
    print("----------------------")

print("\n======= 脚本执行结束 =======")
