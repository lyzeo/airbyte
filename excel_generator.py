#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel表格生成器
功能：生成Excel表格并对指定列进行非空判断
"""

import pandas as pd
import numpy as np
from typing import List, Dict, Any, Optional
import os
from datetime import datetime

class ExcelGenerator:
    def __init__(self):
        """初始化Excel生成器"""
        self.df = None
        self.file_path = None
    
    def create_sample_data(self) -> pd.DataFrame:
        """创建示例数据"""
        data = {
            '姓名': ['张三', '李四', '', '王五', '赵六', None, '孙七'],
            '年龄': [25, 30, 28, None, 35, 32, 27],
            '邮箱': ['zhangsan@email.com', 'lisi@email.com', 'empty@email.com', 
                    '', 'zhaoliu@email.com', None, 'sunqi@email.com'],
            '部门': ['技术部', '销售部', '人事部', '技术部', '', '市场部', '技术部'],
            '入职日期': ['2020-01-15', '2019-05-20', '2021-03-10', 
                       '2020-11-05', '2018-08-15', '2021-06-01', '2022-02-28'],
            '薪资': [8000, 12000, 6000, 9500, None, 11000, 7500]
        }
        return pd.DataFrame(data)
    
    def create_excel_with_data(self, data: Optional[Dict[str, List[Any]]] = None, 
                              file_path: str = 'generated_excel.xlsx') -> str:
        """
        创建Excel表格
        
        Args:
            data: 数据字典，如果为None则使用示例数据
            file_path: 保存文件路径
            
        Returns:
            str: 生成的文件路径
        """
        if data is None:
            self.df = self.create_sample_data()
        else:
            self.df = pd.DataFrame(data)
        
        # 确保文件路径是绝对路径
        if not os.path.isabs(file_path):
            file_path = os.path.join('/workspace', file_path)
        
        self.file_path = file_path
        
        # 创建Excel写入器
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            # 写入原始数据
            self.df.to_excel(writer, sheet_name='原始数据', index=False)
            
            # 创建数据分析表
            self.create_analysis_sheet(writer)
        
        print(f"Excel文件已生成: {file_path}")
        return file_path
    
    def create_analysis_sheet(self, writer):
        """创建数据分析表，包含非空判断结果"""
        if self.df is None:
            return
        
        # 创建分析数据
        analysis_data = []
        
        for column in self.df.columns:
            null_count = self.df[column].isnull().sum()
            empty_string_count = (self.df[column] == '').sum() if self.df[column].dtype == 'object' else 0
            total_null_empty = null_count + empty_string_count
            total_rows = len(self.df)
            valid_count = total_rows - total_null_empty
            valid_percentage = (valid_count / total_rows) * 100 if total_rows > 0 else 0
            
            analysis_data.append({
                '列名': column,
                '总行数': total_rows,
                '有效数据行数': valid_count,
                'NULL值数量': null_count,
                '空字符串数量': empty_string_count,
                '无效数据总数': total_null_empty,
                '数据完整度(%)': round(valid_percentage, 2),
                '数据类型': str(self.df[column].dtype)
            })
        
        analysis_df = pd.DataFrame(analysis_data)
        analysis_df.to_excel(writer, sheet_name='数据质量分析', index=False)
    
    def check_column_not_null(self, column_name: str) -> Dict[str, Any]:
        """
        检查指定列的非空情况
        
        Args:
            column_name: 要检查的列名
            
        Returns:
            Dict: 包含检查结果的字典
        """
        if self.df is None:
            raise ValueError("请先创建或加载数据")
        
        if column_name not in self.df.columns:
            raise ValueError(f"列 '{column_name}' 不存在")
        
        column_data = self.df[column_name]
        
        # 检查NULL值
        null_mask = column_data.isnull()
        null_count = null_mask.sum()
        null_indices = self.df[null_mask].index.tolist()
        
        # 检查空字符串（仅对字符串类型）
        empty_string_mask = pd.Series([False] * len(column_data))
        empty_string_indices = []
        if column_data.dtype == 'object':
            empty_string_mask = (column_data == '')
            empty_string_indices = self.df[empty_string_mask].index.tolist()
        
        empty_string_count = empty_string_mask.sum()
        
        # 总的无效数据
        invalid_mask = null_mask | empty_string_mask
        invalid_count = invalid_mask.sum()
        invalid_indices = self.df[invalid_mask].index.tolist()
        
        # 有效数据
        valid_count = len(column_data) - invalid_count
        
        result = {
            'column_name': column_name,
            'total_rows': len(column_data),
            'valid_count': valid_count,
            'null_count': null_count,
            'empty_string_count': empty_string_count,
            'invalid_count': invalid_count,
            'data_completeness_percentage': round((valid_count / len(column_data)) * 100, 2) if len(column_data) > 0 else 0,
            'null_indices': null_indices,
            'empty_string_indices': empty_string_indices,
            'invalid_indices': invalid_indices,
            'data_type': str(column_data.dtype)
        }
        
        return result
    
    def print_column_analysis(self, column_name: str):
        """打印列分析结果"""
        try:
            result = self.check_column_not_null(column_name)
            
            print(f"\n=== 列 '{column_name}' 数据质量分析 ===")
            print(f"数据类型: {result['data_type']}")
            print(f"总行数: {result['total_rows']}")
            print(f"有效数据: {result['valid_count']} 行")
            print(f"NULL值: {result['null_count']} 行")
            print(f"空字符串: {result['empty_string_count']} 行")
            print(f"无效数据总计: {result['invalid_count']} 行")
            print(f"数据完整度: {result['data_completeness_percentage']}%")
            
            if result['invalid_indices']:
                print(f"无效数据行号: {result['invalid_indices']}")
                print("\n无效数据详情:")
                for idx in result['invalid_indices']:
                    value = self.df.iloc[idx][column_name]
                    if pd.isnull(value):
                        print(f"  行 {idx}: NULL")
                    elif value == '':
                        print(f"  行 {idx}: 空字符串")
            else:
                print("✅ 该列数据完整，无NULL值或空字符串")
                
        except Exception as e:
            print(f"❌ 分析失败: {e}")
    
    def load_excel(self, file_path: str, sheet_name: str = 0):
        """加载现有Excel文件"""
        self.df = pd.read_excel(file_path, sheet_name=sheet_name)
        self.file_path = file_path
        print(f"已加载Excel文件: {file_path}")
        print(f"数据形状: {self.df.shape}")
        print(f"列名: {list(self.df.columns)}")

def main():
    """主函数 - 演示使用"""
    print("=== Excel表格生成器演示 ===\n")
    
    # 创建生成器实例
    generator = ExcelGenerator()
    
    # 生成示例Excel文件
    print("1. 生成示例Excel文件...")
    excel_file = generator.create_excel_with_data()
    
    # 显示数据概览
    print(f"\n2. 数据概览:")
    print(generator.df.head())
    print(f"\n数据形状: {generator.df.shape}")
    print(f"列名: {list(generator.df.columns)}")
    
    # 对各列进行非空判断分析
    print(f"\n3. 各列数据质量分析:")
    for column in generator.df.columns:
        generator.print_column_analysis(column)
        print("-" * 50)
    
    # 重点分析某一列（例如：姓名列）
    print(f"\n4. 重点分析 '姓名' 列:")
    name_analysis = generator.check_column_not_null('姓名')
    
    if name_analysis['invalid_count'] > 0:
        print(f"⚠️  发现 {name_analysis['invalid_count']} 行无效数据")
        print("建议处理方案：")
        print("- 删除无效行")
        print("- 填充默认值")
        print("- 手动补充数据")
    else:
        print("✅ 姓名列数据完整")
    
    print(f"\n=== 完成！Excel文件保存在: {excel_file} ===")

if __name__ == "__main__":
    main()