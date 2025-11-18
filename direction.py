import os
import pandas as pd
import re
import warnings

# Ignore warnings if necessary
warnings.simplefilter(action='ignore', category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

# --- Configuration ---
INPUT_DIR = '/Users/steve/PycharmProjects/HGH/集团机场客运数据（2019、2024、2025.01-05）--2025.06.10'
INPUT_FILENAME = '合并后_机场数据汇总_带标志位.xlsx'
OUTPUT_FILENAME = '合并后_机场数据汇总_最终版.xlsx' # New output file name

# Column names (use variables for easier maintenance)
COL_AIRPORT = '机场'
COL_FLAG = '标志位'
COL_PROJECT = '项目' # Assuming this is the column with route strings like 'xx-xx'
COL_ROUTE_UNDIRECTED = '航线无方向'
COL_WAYPOINT_INT = '航点(INT)'

FLAG_AIRLINE_TOTAL = '航司总计'
FLAG_ROUTE_TOTAL = '航线总'
FLAG_ROUTE_DETAIL = '航线分'

# --- Helper Function ---

def extract_home_airport(airport_string):
    """Extracts 'xx' from 'xx机场'."""
    if isinstance(airport_string, str) and airport_string.endswith('机场'):
        return airport_string[:-2].strip()
    # Return original or None if format is unexpected? Returning original for now.
    return str(airport_string).strip()

def process_route_string(route_str, home_airport):
    """
    Processes the route string based on the number of segments and home airport location.
    - Ensures 2-segment routes start with the home airport.
    - Ensures 3-segment routes start with the home airport if it's an endpoint.
    - If home airport is middle in 3-segment, sorts endpoints alphabetically and puts the 'smaller' one first.
    Returns the standardized route string or the original if format is unexpected.
    """
    if not isinstance(route_str, str) or not home_airport:
        return route_str # Return original if input is not string or home airport is missing

    parts = [p.strip() for p in route_str.split('-') if p.strip()] # Split and remove empty parts

    n_parts = len(parts)

    if n_parts == 2:
        p1, p2 = parts[0], parts[1]
        if p1 == home_airport:
            return f"{p1}-{p2}"
        elif p2 == home_airport:
            return f"{p2}-{p1}" # Put home airport first
        else:
            # Home airport not in route? Return original or a specific format?
            # For now, assume home airport is always present and return canonical form A-B vs B-A
            # Let's default to alphabetical if home airport isn't present, though this case shouldn't happen based on logic
             return f"{min(p1, p2)}-{max(p1, p2)}"

    elif n_parts == 3:
        p1, p2, p3 = parts[0], parts[1], parts[2]
        if p1 == home_airport:
            return f"{p1}-{p2}-{p3}" # Already starts with home
        elif p3 == home_airport:
            return f"{p3}-{p2}-{p1}" # Reverse to start with home
        elif p2 == home_airport:
            # Home is in the middle, sort endpoints (p1, p3) alphabetically
            if p1 <= p3:
                return f"{p1}-{p2}-{p3}"
            else:
                return f"{p3}-{p2}-{p1}"
        else:
            # Home airport not in the 3-segment route? Return original.
            return route_str
    else:
        # Handles cases with 0, 1, or >3 parts - return original string
        return route_str

# --- Main Processing Logic ---

input_file_path = os.path.join(INPUT_DIR, INPUT_FILENAME)
output_file_path = os.path.join(INPUT_DIR, OUTPUT_FILENAME)

print(f"开始处理文件: {input_file_path}")

try:
    # Read the input Excel file
    df = pd.read_excel(input_file_path)
    print(f"成功读取文件，共 {len(df)} 行。")

    # Check if required columns exist
    required_cols = [COL_AIRPORT, COL_FLAG, COL_PROJECT]
    if not all(col in df.columns for col in required_cols):
        missing = [col for col in required_cols if col not in df.columns]
        print(f"错误: 输入文件缺少必需列: {missing}")
        exit() # Or raise an error

    # --- Add New Columns ---
    # Find the index of the '标志位' column
    try:
        flag_col_index = df.columns.get_loc(COL_FLAG)
    except KeyError:
        print(f"错误: 找不到列 '{COL_FLAG}'")
        exit()

    # Insert new columns after '标志位'
    # Initialize with a default value (e.g., None or empty string)
    df.insert(flag_col_index + 1, COL_ROUTE_UNDIRECTED, None)
    df.insert(flag_col_index + 2, COL_WAYPOINT_INT, None) # Added as requested, logic TBD
    print(f"已添加新列: '{COL_ROUTE_UNDIRECTED}' 和 '{COL_WAYPOINT_INT}'")


    # --- Populate '航线无方向' Column ---
    print("开始计算 '航线无方向' 列...")
    last_processed_route_total = None # To store the value for '航线分' rows

    # Using iterrows for row-by-row logic involving look-up/state
    for index, row in df.iterrows():
        flag_value = row[COL_FLAG]
        project_value = row[COL_PROJECT]
        airport_value = row[COL_AIRPORT]

        home_airport = extract_home_airport(airport_value)

        processed_route = None # Value to put in the cell

        if flag_value == FLAG_AIRLINE_TOTAL:
            processed_route = "NULL"
        elif flag_value == FLAG_ROUTE_TOTAL:
            if pd.isna(project_value) or not isinstance(project_value, str):
                 processed_route = "格式错误" # Or None, or original value
                 print(f"  警告: 行 {index+2} '{FLAG_ROUTE_TOTAL}' 的 '{COL_PROJECT}' 值无效: {project_value}")
            elif '-' not in project_value:
                 processed_route = project_value # Keep as is if no hyphen (e.g., just airport name?)
                 print(f"  警告: 行 {index+2} '{FLAG_ROUTE_TOTAL}' 的 '{COL_PROJECT}' 值不含 '-': {project_value}")
            else:
                processed_route = process_route_string(project_value, home_airport)
            # Update the last seen value for subsequent '航线分' rows
            last_processed_route_total = processed_route
        elif flag_value == FLAG_ROUTE_DETAIL:
            # Use the value calculated from the last '航线总' row
            processed_route = last_processed_route_total
            if processed_route is None:
                 print(f"  警告: 行 {index+2} '{FLAG_ROUTE_DETAIL}' 无法找到前序的 '{FLAG_ROUTE_TOTAL}' 值。")


        # Update the DataFrame cell
        # Use df.at for faster scalar setting by label
        df.at[index, COL_ROUTE_UNDIRECTED] = processed_route

        # Placeholder for COL_WAYPOINT_INT logic - currently does nothing
        # if flag_value == FLAG_ROUTE_TOTAL or flag_value == FLAG_ROUTE_DETAIL:
        #     # Add logic here later if needed to extract waypoint(s)
        #     # e.g., waypoint = extract_int_waypoint(project_value, home_airport)
        #     # df.at[index, COL_WAYPOINT_INT] = waypoint
        #     pass

    print("'航线无方向' 列计算完成。")

    # --- Save Output ---
    print(f"准备将结果保存到: {output_file_path}")
    try:
        df.to_excel(output_file_path, index=False, engine='openpyxl')
        print("文件保存成功！")
    except Exception as e:
        print(f"错误: 保存文件时失败: {e}")

except FileNotFoundError:
    print(f"错误: 输入文件未找到: {input_file_path}")
except Exception as e:
    print(f"处理过程中发生意外错误: {e}")
    import traceback
    print("------ 错误详情 ------")
    traceback.print_exc()
    print("----------------------")

print("\n======= 处理完成 =======")
