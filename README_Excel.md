# Excel表格生成器使用说明

## 功能概述

这个Excel表格生成器可以帮您：
1. **生成Excel表格** - 创建包含示例数据或自定义数据的Excel文件
2. **非空判断** - 对指定列进行数据质量分析，检测NULL值和空字符串
3. **数据质量报告** - 生成详细的数据完整度分析报告

## 安装依赖

```bash
# 如果在受管理的环境中，使用以下命令：
pip3 install --break-system-packages pandas openpyxl numpy

# 或者创建虚拟环境（推荐）：
python3 -m venv excel_env
source excel_env/bin/activate
pip install pandas openpyxl numpy
```

## 快速开始

### 1. 运行示例程序

```bash
python3 excel_generator.py
```

这将生成一个包含示例数据的Excel文件，并对所有列进行数据质量分析。

### 2. 使用自定义数据

```python
from excel_generator import ExcelGenerator

# 创建生成器实例
generator = ExcelGenerator()

# 自定义数据
custom_data = {
    '产品名称': ['iPhone 14', 'Samsung S23', '', 'Xiaomi 13', None],
    '价格': [7999, 6999, 4999, None, 3999],
    '库存': [100, 150, 200, 80, 0],
    '供应商': ['苹果', '三星', '华为', '', '小米']
}

# 生成Excel文件
excel_file = generator.create_excel_with_data(custom_data, 'products.xlsx')

# 分析特定列
generator.print_column_analysis('产品名称')
```

## 主要功能

### 1. ExcelGenerator类

#### 方法说明：

- `create_sample_data()` - 创建示例数据
- `create_excel_with_data(data, file_path)` - 生成Excel文件
- `check_column_not_null(column_name)` - 检查指定列的非空情况
- `print_column_analysis(column_name)` - 打印列分析结果
- `load_excel(file_path, sheet_name)` - 加载现有Excel文件

### 2. 数据质量检查

程序会检查以下类型的无效数据：
- **NULL值** - pandas中的NaN值
- **空字符串** - 长度为0的字符串 `""`
- **数据完整度** - 计算有效数据的百分比

### 3. 生成的Excel文件结构

生成的Excel文件包含两个工作表：
1. **原始数据** - 包含您的原始数据
2. **数据质量分析** - 包含每列的质量分析结果

## 使用示例

### 示例1：基本使用

```python
# 创建生成器
generator = ExcelGenerator()

# 生成示例Excel
file_path = generator.create_excel_with_data()
print(f"Excel文件已生成: {file_path}")

# 分析姓名列
generator.print_column_analysis('姓名')
```

### 示例2：自定义数据和分析

```python
# 学生成绩数据
student_data = {
    '学号': ['001', '002', '003', '', '005'],
    '姓名': ['张三', '李四', '', '王五', None],
    '数学': [95, 87, None, 92, 88],
    '英语': [88, 92, 85, '', 90],
    '物理': [90, None, 87, 89, 92]
}

generator = ExcelGenerator()
generator.create_excel_with_data(student_data, 'students.xlsx')

# 分析所有列
for column in ['学号', '姓名', '数学', '英语', '物理']:
    result = generator.check_column_not_null(column)
    if result['invalid_count'] > 0:
        print(f"⚠️  {column}列有{result['invalid_count']}个无效数据")
    else:
        print(f"✅ {column}列数据完整")
```

### 示例3：批量处理和数据清理

```python
# 检查所有列的数据质量
def analyze_all_columns(generator):
    results = {}
    for column in generator.df.columns:
        results[column] = generator.check_column_not_null(column)
    return results

# 找出数据质量最差的列
def find_worst_columns(results, threshold=80):
    worst_columns = []
    for column, result in results.items():
        if result['data_completeness_percentage'] < threshold:
            worst_columns.append((column, result['data_completeness_percentage']))
    return sorted(worst_columns, key=lambda x: x[1])

# 使用示例
generator = ExcelGenerator()
generator.create_excel_with_data()  # 使用示例数据

results = analyze_all_columns(generator)
worst_columns = find_worst_columns(results, 80)

print("数据质量低于80%的列：")
for column, percentage in worst_columns:
    print(f"  {column}: {percentage}%")
```

## 输出文件说明

### 原始数据表
包含您提供的原始数据，保持原有格式。

### 数据质量分析表
包含以下列：
- **列名** - 数据列的名称
- **总行数** - 该列的总记录数
- **有效数据行数** - 非NULL且非空字符串的记录数
- **NULL值数量** - NULL值的数量
- **空字符串数量** - 空字符串的数量
- **无效数据总数** - NULL值和空字符串的总数
- **数据完整度(%)** - 有效数据占总数据的百分比
- **数据类型** - 该列的数据类型

## 常见问题

### Q: 如何处理发现的无效数据？
A: 根据业务需求，可以选择：
- 删除包含无效数据的行
- 用默认值填充无效数据
- 手动补充缺失数据
- 标记为需要进一步处理

### Q: 支持哪些数据类型？
A: 支持pandas支持的所有数据类型，包括：
- 字符串 (object)
- 数值 (int64, float64)
- 日期时间 (datetime64)
- 布尔值 (bool)

### Q: 如何自定义输出文件路径？
A: 在调用`create_excel_with_data()`时指定完整路径：
```python
generator.create_excel_with_data(data, '/path/to/your/file.xlsx')
```

## 注意事项

1. **文件路径** - 确保输出路径有写入权限
2. **数据格式** - 输入数据应为字典格式，键为列名，值为列表
3. **内存使用** - 大数据集可能需要较多内存
4. **Excel兼容性** - 生成的文件兼容Excel 2010及以上版本

## 技术实现

- **pandas** - 数据处理和分析
- **openpyxl** - Excel文件读写
- **numpy** - 数值计算支持

---

如有问题或建议，请随时联系！