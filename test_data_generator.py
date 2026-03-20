# -*- coding: utf-8 -*-
"""
测试数据生成器 - 为Excel合并工具生成示例数据
"""

import pandas as pd
import os
from pathlib import Path

def create_test_data():
    """创建测试用的Excel和CSV文件"""
    
    # 创建测试文件夹
    test_folder = Path("test_data")
    test_folder.mkdir(exist_ok=True)
    
    print("正在生成测试数据...")
    
    # 文件1：销售数据1（标准格式）
    df1 = pd.DataFrame({
        '订单号': ['A001', 'A002', 'A003', 'A004'],
        '客户名称': ['张三', '李四', '王五', '赵六'],
        '产品': ['产品X', '产品Y', '产品Z', '产品X'],
        '数量': [10, 20, 15, 8],
        '金额': [1000, 2000, 1500, 800],
        '日期': ['2024-01-01', '2024-01-02', '2024-01-03', '2024-01-04']
    })
    df1.to_excel(test_folder / "销售数据_1月.xlsx", index=False)
    print(f"✓ 创建: 销售数据_1月.xlsx ({len(df1)} 行)")
    
    # 文件2：销售数据2（列名顺序不同，有重复数据）
    df2 = pd.DataFrame({
        '客户名称': ['钱七', '孙八', '张三'],  # 张三重复
        '金额': [1200, 900, 1000],
        '产品': ['产品Y', '产品Z', '产品X'],
        '订单号': ['A005', 'A006', 'A001'],  # A001重复
        '日期': ['2024-02-01', '2024-02-02', '2024-01-01'],
        '数量': [12, 9, 10]
    })
    df2.to_excel(test_folder / "销售数据_2月.xlsx", index=False)
    print(f"✓ 创建: 销售数据_2月.xlsx ({len(df2)} 行)")
    
    # 文件3：CSV格式（列名大小写不同）
    df3 = pd.DataFrame({
        '订单号': ['A007', 'A008', 'A009'],
        '客户名称': ['周九', '吴十', '郑十一'],
        '产品': ['产品A', '产品B', '产品C'],
        '数量': [5, 25, 30],
        '金额': [500, 2500, 3000],
        '日期': ['2024-03-01', '2024-03-02', '2024-03-03']
    })
    df3.to_csv(test_folder / "销售数据_3月.csv", index=False, encoding='utf-8-sig')
    print(f"✓ 创建: 销售数据_3月.csv ({len(df3)} 行)")
    
    # 文件4：缺少部分列的数据
    df4 = pd.DataFrame({
        '订单号': ['A010', 'A011'],
        '客户名称': ['王十二', '李十三'],
        '产品': ['产品D', '产品E'],
        '数量': [18, 22]
        # 缺少"金额"和"日期"列
    })
    df4.to_excel(test_folder / "销售数据_补充.xlsx", index=False)
    print(f"✓ 创建: 销售数据_补充.xlsx ({len(df4)} 行)")
    
    # 文件5：空文件（用于测试跳过功能）
    df5 = pd.DataFrame()
    df5.to_excel(test_folder / "空文件.xlsx", index=False)
    print(f"✓ 创建: 空文件.xlsx (空文件，用于测试跳过)")
    
    print(f"\n测试数据已生成到文件夹: {test_folder.absolute()}")
    print(f"共创建 5 个测试文件")
    print("\n你可以运行以下命令测试合并工具:")
    print(f"  python excel_merger.py {test_folder}")

if __name__ == "__main__":
    create_test_data()
