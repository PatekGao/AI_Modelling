import os
import pandas as pd
import numpy as np
import warnings

warnings.simplefilter(action='ignore', category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

# === Configuration ===
INPUT_FILE = '/path/to/单本工作簿.xlsx'
OUTPUT_FILE = '合并后_单本工作簿带标志位.xlsx'

# Sheet name -> 类型 mapping
SHEET_TYPE_MAPPING = {
    '国内航线': '国内',
    '地区航线': '地区',
    '国际航线': '国际',
}

ROUTE_COLUMN_CANDIDATE = '项目'  # 默认“项目”列里存放航线或航司名称
HYPHEN_MARKER = '-'

REQUIRED_OUTPUT_COLUMNS = [
    '标志位', '航线无方向', '航线段数', '航点', '项目', '起降架次', '比重%',
    '旅客', '过站旅客', '比重%.1', '行邮货', '行李', '货物', '邮件',
    '比重%.2', '客座率', '载运率'
]


def resolve_route_column(df):
    """Return the column to inspect for hyphen markers."""
    if ROUTE_COLUMN_CANDIDATE in df.columns:
        return ROUTE_COLUMN_CANDIDATE
    return df.columns[0]


def assign_flags(df, sheet_name):
    """Assign 标志位 (航司总计/航线总/航线分) based on the first column."""
    df = df.copy()
    if df.empty:
        df['标志位'] = []
        return df

    route_col = resolve_route_column(df)
    df[route_col] = df[route_col].astype(str)

    hyphen_mask = df[route_col].str.contains(HYPHEN_MARKER, na=False)
    if hyphen_mask.any():
        first_route_idx = df[hyphen_mask].index[0]
    else:
        first_route_idx = None
        print(f"  [警告] sheet '{sheet_name}' 中未找到包含 '{HYPHEN_MARKER}' 的行，全部标记为航司总计。")

    df['标志位'] = '航司总计'
    if first_route_idx is not None:
        post_mask = df.index >= first_route_idx
        df.loc[post_mask, '标志位'] = np.where(
            hyphen_mask[post_mask], '航线总', '航线分'
        )
    return df


def canonicalize_route(route_value):
    """Remove direction by normalizing endpoint order."""
    if not isinstance(route_value, str):
        return None
    parts = [p.strip() for p in route_value.split(HYPHEN_MARKER) if p.strip()]
    if not parts:
        return None
    if len(parts) == 1:
        return parts[0]
    if len(parts) == 2:
        return f"{min(parts)}-{max(parts)}"
    if len(parts) == 3:
        endpoints = sorted([parts[0], parts[2]])
        return f"{endpoints[0]}-{parts[1]}-{endpoints[1]}"
    return HYPHEN_MARKER.join(parts)


def count_segments(route_value):
    if not isinstance(route_value, str):
        return None
    parts = [p.strip() for p in route_value.split(HYPHEN_MARKER) if p.strip()]
    return len(parts) if parts else None


def add_route_columns(df):
    """Populate 航线无方向 / 航线段数 / 航点 columns."""
    df = df.copy()
    route_col = resolve_route_column(df)

    insert_pos = df.columns.get_loc('标志位') + 1
    df.insert(insert_pos, '航线无方向', None)
    df.insert(insert_pos + 1, '航线段数', None)
    df.insert(insert_pos + 2, '航点', None)

    last_route = None
    last_segment_count = None

    for idx, row in df.iterrows():
        flag_value = row['标志位']
        project_value = row.get(route_col)

        normalized_route = None
        segment_count = None

        if flag_value == '航司总计':
            normalized_route = None
        elif flag_value == '航线总':
            normalized_route = canonicalize_route(project_value)
            segment_count = count_segments(normalized_route)
            last_route = normalized_route
            last_segment_count = segment_count
        elif flag_value == '航线分':
            normalized_route = last_route
            segment_count = last_segment_count

        df.at[idx, '航线无方向'] = normalized_route
        df.at[idx, '航线段数'] = segment_count
        # 航点列保持空值，留待后续脚本补充
    return df


def ensure_required_columns(df):
    for col in REQUIRED_OUTPUT_COLUMNS:
        if col not in df.columns:
            df[col] = None
    ordered = []
    if '类型' in df.columns:
        ordered.append('类型')
    ordered.extend([col for col in REQUIRED_OUTPUT_COLUMNS if col in df.columns])
    remaining = [col for col in df.columns if col not in ordered]
    return df[ordered + remaining]


def main():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"未找到输入文件: {INPUT_FILE}")

    all_sections = []

    for sheet_name, type_label in SHEET_TYPE_MAPPING.items():
        print(f"处理 sheet: {sheet_name} (类型: {type_label})")
        try:
            df = pd.read_excel(INPUT_FILE, sheet_name=sheet_name)
        except ValueError:
            print(f"  [警告] 工作簿中不存在 sheet '{sheet_name}'，跳过。")
            continue

        if df.empty:
            print(f"  [警告] sheet '{sheet_name}' 为空，跳过。")
            continue

        df = assign_flags(df, sheet_name)
        df = add_route_columns(df)
        df.insert(0, '类型', type_label)
        df = ensure_required_columns(df)
        all_sections.append(df)
        print(f"  -> 已收集 {len(df)} 行。")

    if not all_sections:
        print('未收集到任何数据，无法生成汇总。')
        return

    result = pd.concat(all_sections, ignore_index=True)
    output_path = os.path.join(os.path.dirname(INPUT_FILE), OUTPUT_FILE)
    print(f"写入 {len(result)} 行到 {output_path}")
    result.to_excel(output_path, index=False, engine='openpyxl')
    print('完成。')


if __name__ == '__main__':
    main()
