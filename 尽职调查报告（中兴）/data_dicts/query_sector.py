import pandas as pd

# 读取csv并构建字典
df = pd.read_csv('t_industry_(企业行业信息）枚举.csv')
sector_dict = {
    row['板块代码']: {
        '板块名称': row['板块名称'],
        '级数': row['级数']
    }
    for _, row in df.iterrows()
}

# 查询函数
def get_sector_info(code):
    return sector_dict.get(code)

# 使用示例
if __name__ == '__main__':
    code = "C4000"  # 上一步返回的板块代码
    result = get_sector_info(code)
    if result:
        print(f"板块名称: {result['板块名称']}, 级数: {result['级数']}")
    else:
        print("未找到该板块代码")
