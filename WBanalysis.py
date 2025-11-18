import pandas as pd
import numpy as np
import re
from collections import defaultdict


def transform_world_bank_data_with_fallback(file_path: str, sheet_name: str) -> pd.DataFrame:
    """
    读取世界银行数据，实现回退逻辑，并生成【极其详细】的备注，
    精确标注每个回退指标的来源年份。
    """
    try:
        df_raw = pd.read_excel(file_path, sheet_name=sheet_name)
    except FileNotFoundError:
        print(f"错误: 文件未找到 '{file_path}'")
        return pd.DataFrame()
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return pd.DataFrame()

    # --- 1. 数据准备和清洗 ---
    df_raw.replace('..', np.nan, inplace=True)
    year_cols = sorted([col for col in df_raw.columns if re.match(r'\d{4} \[YR\d{4}\]', col)])
    if not year_cols:
        print("错误：在文件中未找到任何年份列。")
        return pd.DataFrame()
    for col in year_cols:
        df_raw[col] = pd.to_numeric(df_raw[col], errors='coerce')

    # --- 2. 实现回退逻辑 ---
    id_vars = ['Country Name', 'Series Name']
    df_subset = df_raw[id_vars + year_cols]
    df_values = df_subset[year_cols]
    df_years = pd.DataFrame(index=df_values.index, columns=df_values.columns)
    for col in year_cols:
        year = int(col.split(' ')[0])
        df_years[col] = np.where(df_values[col].notna(), year, np.nan)
    df_values_filled = df_values.ffill(axis=1)
    df_years_filled = df_years.ffill(axis=1)
    latest_year_col = year_cols[-1]
    latest_data = df_raw[id_vars].copy()
    latest_data['Value'] = df_values_filled[latest_year_col]
    latest_data['Source Year'] = df_years_filled[latest_year_col]

    # --- 3. 数据透视 ---
    df_pivot_values = latest_data.pivot_table(index='Country Name', columns='Series Name', values='Value')
    df_pivot_years = latest_data.pivot_table(index='Country Name', columns='Series Name', values='Source Year')

    # --- 4. 构建最终表格 ---
    df_final = pd.DataFrame(index=df_pivot_values.index)

    # --- 5. 填充和计算数据 ---
    exports = df_pivot_values.get('Exports of goods and services (current US$)', pd.Series(dtype='float64'))
    imports = df_pivot_values.get('Imports of goods and services (current US$)', pd.Series(dtype='float64'))
    total_trade = exports.fillna(0) + imports.fillna(0)
    arrivals = df_pivot_values.get('International tourism, number of arrivals', pd.Series(dtype='float64'))

    df_final['Origin Country / Subregion'] = df_pivot_values.index
    df_final['GDP（亿美元）'] = df_pivot_values.get('GDP (current US$)') / 1e8
    df_final['人均GDP（美元）'] = df_pivot_values.get('GDP per capita (current US$)')
    df_final['人口（万）'] = df_pivot_values.get('Population, total') / 10000
    df_final['进出口额（亿美元）'] = total_trade / 1e8
    df_final['接待入境旅客数（万）'] = arrivals / 10000

    df_final.replace(0, np.nan, inplace=True)

    # --- 6. 生成【高精度】备注列 ---

    # a) 确定基准年份 (例如 2024)
    target_year = int(year_cols[-1].split(' ')[0])

    # b) 建立最终指标到源指标的映射关系
    metric_to_source_map = {
        'GDP': ['GDP (current US$)'],
        '人均GDP': ['GDP per capita (current US$)'],
        '人口': ['Population, total'],
        '进出口额': ['Exports of goods and services (current US$)', 'Imports of goods and services (current US$)'],
        '接待入境旅客数': ['International tourism, number of arrivals']
    }

    remarks = []
    for country in df_final.index:
        # 检查该国家是否有任何数据
        if not df_pivot_years.loc[country].notna().any():
            remarks.append("无可用数据。")
            continue

        exceptions_by_year = defaultdict(list)

        # c) 逐个检查每个指标的来源年份
        for metric_name, source_series_list in metric_to_source_map.items():
            years_for_this_metric = []
            for source_series in source_series_list:
                if source_series in df_pivot_years.columns:
                    year = df_pivot_years.loc[country, source_series]
                    if pd.notna(year):
                        years_for_this_metric.append(int(year))

            if not years_for_this_metric:
                continue  # 如果该指标完全没数据，则跳过

            # 对于组合指标（如进出口），其有效年份取决于最旧的那个数据
            effective_year = min(years_for_this_metric)

            # d) 如果年份不是基准年，则记录为例外
            if effective_year < target_year:
                exceptions_by_year[effective_year].append(f"“{metric_name}”")

        # e) 根据例外情况生成最终备注
        if not exceptions_by_year:
            remarks.append(f"所有数据均基于 {target_year} 年。")
        else:
            remark_parts = []
            # 按年份从旧到新排序，使备注更有条理
            for year in sorted(exceptions_by_year.keys()):
                metrics_string = "、".join(exceptions_by_year[year])
                remark_parts.append(f"{metrics_string}采用{year}年数据")

            full_remark = "；".join(remark_parts) + f"，其余数据基于{target_year}年。"
            remarks.append(full_remark)

    df_final['备注'] = remarks

    return df_final.reset_index(drop=True)


# --- 主程序 ---
if __name__ == "__main__":
    FILE_PATH = '/Users/steve/PycharmProjects/HGH/资料/7-21 新增 World Bank.xlsx'
    SHEET_NAME = 'Data'

    final_table = transform_world_bank_data_with_fallback(FILE_PATH, SHEET_NAME)

    if not final_table.empty:
        preferred_order = [
            'Origin Country / Subregion',
            'GDP（亿美元）', '人均GDP（美元）', '人口（万）',
            '进出口额（亿美元）', '接待入境旅客数（万）', '备注'
        ]

        # 确保列存在才进行排序
        existing_cols = [col for col in preferred_order if col in final_table.columns]
        final_table = final_table[existing_cols]

        output_filename = 'final_data_with_detailed_remarks.xlsx'
        final_table.to_excel(output_filename, index=False, float_format='%.2f')
        print(f"处理完成！包含【详细指标备注】的结果已保存至 '{output_filename}'")
