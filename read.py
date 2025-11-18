import pandas as pd

# 文件路径
file_path = '/Users/steve/PycharmProjects/HGH/1 HGH analysis-线下.xlsx'

# 读取 sheet，不自动识别 header（将所有行都当数据处理）
df = pd.read_excel(file_path, sheet_name='汇总表', header=None)

# 获取第三行数据（索引为2）
third_row = df.iloc[2]

# 查找“城市”和“国家”列的位置
city_col = third_row.eq('城市').idxmax() if '城市' in third_row.values else None
country_col = third_row.eq('国家').idxmax() if '国家' in third_row.values else None

if city_col is not None and country_col is not None:
    # 提取城市和国家列的数据，并清洗
    cities = df[city_col].dropna().astype(str).str.strip()
    countries = df[country_col].dropna().astype(str).str.strip()

    # 合并成 DataFrame
    city_country_df = pd.DataFrame({
        '国家': countries,
        '城市': cities
    })

    # 以“城市”为标准去重
    unique_cities_df = city_country_df.drop_duplicates(subset=['城市'])

    # 格式化输出
    print("国家 - 城市列表（按城市去重）：")
    for idx, row in enumerate(unique_cities_df.itertuples(index=False), start=1):
        print(f"{row.国家} - {row.城市}")
else:
    print("未找到‘城市’或‘国家’列，请确认第三行是否有这两个列名。")