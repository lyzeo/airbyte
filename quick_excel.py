#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
快速Excel生成器 - 简化版本
用于快速生成Excel表格并进行非空判断
"""

import pandas as pd
import numpy as np

def quick_excel_with_null_check(data_dict, filename='output.xlsx', check_column=None):
    """
    快速生成Excel并进行非空判断
    
    Args:
        data_dict: 数据字典 {列名: [数据列表]}
        filename: 输出文件名
        check_column: 要检查非空的列名，如果为None则检查所有列
    
    Returns:
        tuple: (文件路径, 检查结果)
    """
    
    # 创建DataFrame
    df = pd.DataFrame(data_dict)
    
    # 保存Excel文件
    file_path = f'/workspace/{filename}'
    df.to_excel(file_path, index=False, engine='openpyxl')
    
    print(f"✅ Excel文件已生成: {file_path}")
    print(f"📊 数据概览: {df.shape[0]}行 x {df.shape[1]}列")
    
    # 进行非空判断
    check_results = {}
    columns_to_check = [check_column] if check_column else df.columns
    
    print(f"\n🔍 数据质量检查结果:")
    print("=" * 60)
    
    for col in columns_to_check:
        if col not in df.columns:
            print(f"❌ 列 '{col}' 不存在")
            continue
            
        # 统计空值
        null_count = df[col].isnull().sum()
        empty_count = (df[col] == '').sum() if df[col].dtype == 'object' else 0
        total_invalid = null_count + empty_count
        total_rows = len(df)
        valid_count = total_rows - total_invalid
        completeness = (valid_count / total_rows * 100) if total_rows > 0 else 0
        
        # 存储结果
        check_results[col] = {
            'total_rows': total_rows,
            'valid_count': valid_count,
            'null_count': null_count,
            'empty_count': empty_count,
            'invalid_count': total_invalid,
            'completeness': completeness
        }
        
        # 打印结果
        status = "✅ 完整" if total_invalid == 0 else f"⚠️  有{total_invalid}个无效值"
        print(f"📋 {col:15s} | {status:20s} | 完整度: {completeness:5.1f}%")
        
        # 如果有无效数据，显示详情
        if total_invalid > 0:
            invalid_indices = df[(df[col].isnull()) | (df[col] == '')].index.tolist()
            print(f"   └─ 无效数据位置: 第 {invalid_indices} 行")
    
    print("=" * 60)
    return file_path, check_results

# 示例使用
if __name__ == "__main__":
    # 示例数据
    sample_data = {
        '员工ID': ['E001', 'E002', 'E003', '', 'E005', None, 'E007'],
        '姓名': ['张三', '李四', '王五', '赵六', '', None, '孙七'],
        '部门': ['研发部', '销售部', '', '人事部', '财务部', '研发部', '市场部'],
        '薪资': [8000, 12000, 9500, 7000, None, 11000, 6500],
        '邮箱': ['zhang@company.com', 'li@company.com', 'wang@company.com', 
                '', 'empty@company.com', None, 'sun@company.com']
    }
    
    print("🚀 快速Excel生成器演示")
    print("-" * 40)
    
    # 生成Excel并检查所有列
    file_path, results = quick_excel_with_null_check(
        sample_data, 
        'employee_data.xlsx'
    )
    
    # 重点检查姓名列
    print(f"\n🎯 重点检查 '姓名' 列:")
    name_result = results['姓名']
    if name_result['invalid_count'] > 0:
        print(f"⚠️  发现问题: {name_result['invalid_count']}个无效姓名")
        print("💡 建议: 请补充缺失的姓名信息")
    else:
        print("✅ 姓名数据完整，无需处理")
    
    print(f"\n📁 文件保存位置: {file_path}")