import pandas as pd

# 读取xlsx并转换为csv
df = pd.read_excel('t_industry_(企业行业信息）枚举.xlsx')
df.to_csv('t_industry_(企业行业信息）枚举.csv', index=False, encoding='utf-8-sig')
print("转换完成！")
