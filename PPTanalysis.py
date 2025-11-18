import pandas as pd
import numpy as np
import os

# --- 1. 配置区域 (请根据您的实际情况修改) ---

# ★★★ 请在这里输入您要查询的国家列表 ★★★
TARGET_COUNTRIES = [
    "Kyrgyz Republic",
    "Kazakhstan",
    "Uzbekistan",
    "Turkmenistan",
    "Tajikistan"
]

# 文件和文件夹路径
BASE_PATH = '/Users/steve/PycharmProjects/HGH/资料/'
OUTPUT_FILENAME = '国家数据分析报告.xlsx' # 使用新文件名以防覆盖

# 源文件名
FILE_COUNTRY_STATS = 'HGH analysis-ZW 0620.xlsx'
FILE_FLIGHTS = '0　World airport 2019 2024.xlsx'
FILE_ZJ_AIRPORTS = '2. 浙江机场DIIOMI.xlsx'

# Sheet 名称
SHEET_COUNTRY_STATS = '国家数据'
SHEET_FLIGHTS = 'Schedule Dynamic Table Report'
SHEET_ZJ_AIRPORTS = 'Schedule Dynamic Table Report'


# --- 2. 程序主要逻辑 (通常无需修改) ---

def generate_country_report():
    """
    主函数，用于生成国家数据分析报告。
    """
    print("--- 开始生成国家数据分析报告 ---")

    # --- 数据加载 ---
    try:
        print(f"正在加载文件: {FILE_COUNTRY_STATS}...")
        df_stats = pd.read_excel(
            os.path.join(BASE_PATH, FILE_COUNTRY_STATS),
            sheet_name=SHEET_COUNTRY_STATS,
            header=3
        )

        print(f"正在加载文件: {FILE_FLIGHTS}...")
        df_flights = pd.read_excel(
            os.path.join(BASE_PATH, FILE_FLIGHTS),
            sheet_name=SHEET_FLIGHTS
        )

        print(f"正在加载文件: {FILE_ZJ_AIRPORTS}...")
        df_zj_airports = pd.read_excel(
            os.path.join(BASE_PATH, FILE_ZJ_AIRPORTS),
            sheet_name=SHEET_ZJ_AIRPORTS
        )
        print("所有源文件加载成功！\n")
    except FileNotFoundError as e:
        print(f"\n错误: 文件未找到 - {e}")
        print("请检查 BASE_PATH 和文件名是否正确。")
        return
    except Exception as e:
        print(f"\n错误: 加载文件时出错 - {e}")
        return

    # --- 数据预处理 ---
    df_flights_2024 = df_flights[df_flights['Travel Year'] == 2024].copy()
    df_flights_19_24 = df_flights[df_flights['Travel Year'].isin([2019, 2024])].copy()
    print("已预先筛选 2019、2024 年度航班数据。")

    df_zj_filtered = df_zj_airports[
        (df_zj_airports['D/I'] == 'INT') & (df_zj_airports['浙江'] == 1)
    ].copy()
    print("浙江机场国际通航数据已筛选完毕。")


    # --- 逐个国家处理 ---
    results_list = []
    for country in TARGET_COUNTRIES:
        print(f"正在处理国家: {country}...")
        country_data = {'国家': country}

        # 1. 从 '国家数据' sheet 提取信息
        stats_row = df_stats[df_stats['Origin Country / Subregion'] == country]
        if not stats_row.empty:
            gdp_usd = pd.to_numeric(stats_row.iloc[0]['GDP（current UC$）/10^9'], errors='coerce')
            country_data['GDP（亿美元）'] = gdp_usd / 100_000_000 if pd.notna(gdp_usd) else np.nan
            country_data['人均GDP（美元）'] = pd.to_numeric(stats_row.iloc[0]['人均GDP（current UC$）'], errors='coerce')
            population = pd.to_numeric(stats_row.iloc[0]['人口'], errors='coerce')
            country_data['人口（万）'] = population / 10000 if pd.notna(population) else np.nan
            trade_usd = pd.to_numeric(stats_row.iloc[0]['进出口总额'], errors='coerce')
            country_data['进出口额（亿美元）'] = trade_usd / 100_000_000 if pd.notna(trade_usd) else np.nan
            arrivals = pd.to_numeric(stats_row.iloc[0]['International tourism, number of arrivals'], errors='coerce')
            country_data['接待入境旅客数（万）'] = arrivals / 10000 if pd.notna(arrivals) else np.nan
        else:
            print(f"  -> 警告: 在 '{FILE_COUNTRY_STATS}' 中未找到 '{country}' 的数据。")
            keys = ['GDP（亿美元）', '人均GDP（美元）', '人口（万）', '进出口额（亿美元）', '接待入境旅客数（万）']
            for k in keys:
                country_data[k] = np.nan

        # 2. 从航班数据 sheet 提取信息
        country_flights_for_airports = df_flights_19_24[df_flights_19_24['Origin Country / Subregion'] == country]
        country_data['民用机场数'] = country_flights_for_airports['Origin Code'].nunique()
        country_flights_for_daily = df_flights_2024[df_flights_2024['Origin Country / Subregion'] == country]
        if not country_flights_for_daily.empty:
            international_flights = country_flights_for_daily[country_flights_for_daily['D/I'] == 'I']
            total_flights = international_flights['Flights'].sum()
            country_data['日均出境航班量'] = total_flights / 366
        else:
            country_data['日均出境航班量'] = 0

        # 3. 从浙江机场航班数据 sheet 提取信息
        zj_country_flights = df_zj_filtered[df_zj_filtered['Destination Country / Subregion'] == country]
        num_zj_airports = zj_country_flights['Destination Code'].nunique()
        country_data['浙江省通航机场数'] = num_zj_airports

        results_list.append(country_data)

    # --- 结果汇总与保存 ---
    if not results_list:
        print("\n没有处理任何国家，无法生成报告。")
        return

    print("\n--- 所有国家处理完毕，正在生成Excel文件 ---")
    final_df = pd.DataFrame(results_list)

    output_columns = [
        '国家', 'GDP（亿美元）', '人均GDP（美元）', '人口（万）', '进出口额（亿美元）',
        '接待入境旅客数（万）', '民用机场数', '日均出境航班量', '浙江省通航机场数'
    ]
    final_df = final_df[output_columns]

    # --- 【新】增加排序逻辑 ---
    print("正在按 GDP（亿美元）对结果进行降序排序...")
    # 在格式化为字符串之前进行排序，确保数值排序正确
    final_df = final_df.sort_values(by='GDP（亿美元）', ascending=False, na_position='last')

    # --- 格式化输出 ---
    print("正在格式化数据，所有数值将取整...")
    numeric_cols = [
        'GDP（亿美元）', '人均GDP（美元）', '人口（万）', '进出口额（亿美元）',
        '接待入境旅客数（万）', '民用机场数', '日均出境航班量', '浙江省通航机场数'
    ]
    for col in numeric_cols:
        # 先将列转为数字，无法转换的变为NaN，然后填充NaN为0，四舍五入到整数
        final_df[col] = pd.to_numeric(final_df[col], errors='coerce').fillna(0).round(0).astype(int)
        # 应用带千位分隔符的格式
        final_df[col] = final_df[col].map('{:,}'.format)

    output_path = os.path.join(BASE_PATH, OUTPUT_FILENAME)
    try:
        final_df.to_excel(output_path, index=False, engine='openpyxl')
        print(f"\n报告生成成功！文件已保存至:\n{output_path}")
    except Exception as e:
        print(f"\n错误: 保存文件时出错 - {e}")
        print("请确保您有权限写入该目录，并且文件未被其他程序打开。")


if __name__ == '__main__':
    generate_country_report()
