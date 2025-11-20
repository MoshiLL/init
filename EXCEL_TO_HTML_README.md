# 📊 Excel to HTML Converter

一个强大的Python脚本工具，用于将Excel文件转换为HTML格式，完整保留原始表格的所有格式特性。

## ✨ 功能特性

- ✅ **支持多种Excel格式**：.xlsx 和 .xls 文件
- 🎨 **完整格式保留**：
  - 合并单元格（rowspan/colspan）
  - 单元格背景色
  - 字体样式（粗体、斜体、下划线）
  - 字体颜色
  - 字体大小
  - 字体类型
  - 边框样式
  - 文本对齐方式（水平和垂直）
- 📑 **多Sheet支持**：可转换单个或所有工作表
- 🎯 **即开即用**：生成的HTML文件可直接在浏览器中打开
- 💅 **美观界面**：内置现代化的CSS样式

## 📦 安装依赖

### 使用 pip 安装

对于 `.xlsx` 文件：
```bash
pip install openpyxl
```

对于 `.xls` 文件（可选）：
```bash
pip install xlrd==1.2.0
```

或使用 requirements.txt 一次性安装：

```bash
pip install -r requirements.txt
```

### 系统要求

- Python 3.7+
- openpyxl 3.1.2+（用于 .xlsx 文件）
- xlrd 1.2.0（用于 .xls 文件，可选）

## 🚀 使用方法

### 基本用法

```bash
# 转换Excel文件的第一个sheet
python excel_to_html.py input.xlsx -o output.html
```

### 指定Sheet转换

```bash
# 转换指定名称的sheet
python excel_to_html.py data.xlsx --sheet "Sales Report" -o sales.html
```

### 转换所有Sheets

```bash
# 将所有sheets转换到一个HTML文件
python excel_to_html.py workbook.xlsx --all-sheets -o complete.html
```

### 命令行参数

| 参数 | 简写 | 说明 | 必需 |
|------|------|------|------|
| `input` | - | Excel输入文件路径 | ✅ |
| `--output` | `-o` | HTML输出文件路径 | ✅ |
| `--sheet` | `-s` | 指定要转换的sheet名称 | ❌ |
| `--all-sheets` | `-a` | 转换所有sheets | ❌ |

## 📝 示例

### 示例 1：简单转换

```bash
python excel_to_html.py sample.xlsx -o output.html
```

这将转换 `sample.xlsx` 的第一个工作表并保存为 `output.html`。

### 示例 2：转换特定Sheet

```bash
python excel_to_html.py report.xlsx --sheet "Q4 Data" -o q4_report.html
```

### 示例 3：转换所有Sheets

```bash
python excel_to_html.py company_data.xlsx --all-sheets -o all_data.html
```

## 🎨 支持的格式特性详解

### 1. 合并单元格

Excel中的合并单元格会自动转换为HTML的 `rowspan` 和 `colspan` 属性：

```html
<td rowspan="2" colspan="3">合并的单元格</td>
```

### 2. 单元格颜色

- **背景色**：保留单元格的填充颜色
- **字体颜色**：保留文本颜色

### 3. 字体样式

- **粗体**：`font-weight: bold`
- **斜体**：`font-style: italic`
- **下划线**：`text-decoration: underline`
- **字体大小**：保留原始字号
- **字体类型**：保留字体族

### 4. 边框样式

支持上、下、左、右四个方向的边框，包括：
- 边框宽度（thin、medium、thick）
- 边框颜色

### 5. 文本对齐

- **水平对齐**：左对齐、居中、右对齐、两端对齐
- **垂直对齐**：顶部、居中、底部

## 🏗️ 代码结构

```
excel_to_html.py
├── 数据模型：BorderSpec / CellStyle / CellData / SheetData
├── 颜色处理：rgb_to_hex、apply_tint、get_openpyxl_color、get_xlrd_color
├── 样式提取：build_openpyxl_cell_style、build_xlrd_cell_style
├── 数据抽取：build_openpyxl_sheet_data、build_xlrd_sheet_data
├── 合并处理：get_openpyxl_merged_map、get_xlrd_merged_map
├── HTML 渲染：cell_style_to_css、sheet_to_html、create_html_document
├── 业务逻辑：resolve_sheet_names、convert_excel_to_html
└── CLI 入口：parse_args、main
```

## 🎯 实现原理

1. **读取Excel文件**：使用 `openpyxl` 库读取Excel文件及其格式信息
2. **提取格式**：遍历每个单元格，提取字体、颜色、边框、对齐等样式
3. **处理合并单元格**：识别合并的单元格范围，转换为rowspan/colspan
4. **生成HTML**：将单元格数据和样式转换为HTML表格标签
5. **添加CSS**：嵌入现代化的CSS样式，使表格美观易读

## 🔧 技术栈

- **openpyxl**：解析 XLSX / XLSM / XLTX / XLTM 文件及格式信息
- **xlrd 1.2.0**：解析传统 XLS 文件及格式信息
- **Python 3**：脚本语言与 CLI
- **HTML5 + CSS3**：生成现代化网页

## 📋 注意事项

1. **文件格式**：
   - 支持 `.xlsx`, `.xlsm`, `.xltx`, `.xltm` 格式（需要 openpyxl）
   - 支持 `.xls` 格式（需要 xlrd 1.2.0）

2. **颜色处理**：
   - 完全支持RGB颜色
   - 支持Excel主题颜色（使用默认主题色映射）
   - 支持颜色tint（深浅调整）
   - 支持索引颜色

3. **复杂公式**：
   - 脚本会读取单元格的显示值，而非公式本身
   - 确保Excel文件已计算完成

4. **图片和图表**：
   - 当前版本不支持Excel中的图片和图表转换
   - 仅转换表格数据和格式

5. **大文件处理**：
   - 对于非常大的Excel文件，转换可能需要较长时间
   - 建议分批处理或仅转换需要的sheets

## 🐛 故障排除

### 问题：安装依赖失败

```bash
# 尝试升级pip
pip install --upgrade pip

# 使用国内镜像源
pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
```

### 问题：找不到指定的sheet

```bash
# 查看Excel文件中的所有sheet名称
python -c "import openpyxl; wb = openpyxl.load_workbook('your_file.xlsx'); print(wb.sheetnames)"
```

### 问题：颜色显示不正确

脚本已支持Excel主题颜色、索引颜色和RGB颜色。如果颜色仍然显示不正确：
- 确保使用的是标准主题（脚本使用Office默认主题色）
- 自定义主题颜色可能显示为默认映射色
- 条件格式不被转换（仅转换单元格的基础格式）

### 问题：支持哪些Excel版本？

- **.xlsx / .xlsm / .xltx / .xltm**: Excel 2007+（需要 openpyxl）
- **.xls**: Excel 97-2003（需要 xlrd 1.2.0）

## 🎓 示例输出

生成的HTML文件包含：
- 响应式设计，适配各种屏幕尺寸
- 渐变背景和阴影效果
- 鼠标悬停高亮
- 打印友好的样式
- 完整的表格数据和格式

## 📄 许可证

本项目采用 MIT 许可证。

## 🤝 贡献

欢迎提交问题报告和改进建议！

## 📞 联系方式

如有问题或建议，请创建 Issue 或提交 Pull Request。

---

**Made with ❤️ by MoshiLL**

*将Excel的数据之美，完美呈现于网页之上* ✨
