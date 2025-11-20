#!/usr/bin/env python3
"""Excel to HTML Converter

将 Excel (.xls/.xlsx) 工作簿转换为带完整格式的 HTML 页面。
支持合并单元格、字体样式、颜色、边框、对齐方式等高级特性，
可通过命令行参数控制输出内容。
"""

from __future__ import annotations

import argparse
import os
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:  # Optional import: openpyxl 负责解析 xlsx
    from openpyxl import load_workbook
    from openpyxl.styles.colors import COLOR_INDEX
except ImportError:  # pragma: no cover - 在缺少依赖时给出友好提示
    load_workbook = None  # type: ignore
    COLOR_INDEX = ()  # type: ignore

try:  # Optional import: xlrd 负责解析 xls
    import xlrd
    from xlrd import xldate
except ImportError:  # pragma: no cover
    xlrd = None  # type: ignore
    xldate = None  # type: ignore


DEFAULT_THEME_COLORS: Dict[int, str] = {
    0: "#000000",  # Dark 1
    1: "#FFFFFF",  # Light 1
    2: "#1F497D",  # Dark 2
    3: "#EEECE1",  # Light 2
    4: "#4F81BD",  # Accent 1
    5: "#C0504D",  # Accent 2
    6: "#9BBB59",  # Accent 3
    7: "#8064A2",  # Accent 4
    8: "#4BACC6",  # Accent 5
    9: "#F79646",  # Accent 6
    10: "#0000FF",  # Hyperlink
    11: "#800080",  # Followed Hyperlink
}

OPENPYXL_BORDER_WIDTH = {
    "hair": "1px",
    "thin": "1px",
    "medium": "2px",
    "thick": "3px",
    "double": "3px",
}

XL_BORDER_WIDTH = {
    0: None,
    1: "1px",
    2: "2px",
    3: "1px",
    4: "1px",
    5: "3px",
    6: "3px",
    7: "1px",
    8: "2px",
    9: "1px",
    10: "2px",
    11: "1px",
    12: "2px",
    13: "2px",
}

XL_HORIZONTAL_ALIGN = {
    0: None,  # general
    1: "left",
    2: "center",
    3: "right",
    4: "left",  # fill
    5: "justify",
    6: "center",  # center across
    7: "justify",  # distributed
}

XL_VERTICAL_ALIGN = {
    0: "top",
    1: "center",
    2: "bottom",
    3: "justify",
    4: "middle",  # distributed
}

HORIZONTAL_ALIGN_MAP = {
    "left": "left",
    "general": "left",
    "center": "center",
    "centerContinuous": "center",
    "right": "right",
    "justify": "justify",
    "distributed": "justify",
}

VERTICAL_ALIGN_MAP = {
    "top": "top",
    "center": "middle",
    "bottom": "bottom",
    "justify": "middle",
    "distributed": "middle",
}


@dataclass
class BorderSpec:
    """边框描述"""

    width: str
    color: str


@dataclass
class CellStyle:
    """单元格样式"""

    background_color: Optional[str] = None
    font_color: Optional[str] = None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_size: Optional[float] = None
    font_name: Optional[str] = None
    horizontal_align: Optional[str] = None
    vertical_align: Optional[str] = None
    borders: Dict[str, BorderSpec] = field(default_factory=dict)


@dataclass
class CellData:
    """单元格数据 + 样式"""

    value: Any = ""
    style: CellStyle = field(default_factory=CellStyle)


@dataclass
class SheetData:
    """中间层抽象，方便 HTML 渲染"""

    name: str
    max_row: int
    max_col: int
    cells: Dict[Tuple[int, int], CellData]
    merged_map: Dict[Tuple[int, int], Tuple[int, int]]


def rgb_to_hex(rgb_value: Optional[str]) -> Optional[str]:
    """将 ARGB / RGB 字符串转换为 #RRGGBB"""

    if not rgb_value:
        return None

    rgb_str = str(rgb_value).strip()
    if len(rgb_str) == 8:
        rgb_str = rgb_str[2:]

    if len(rgb_str) != 6:
        return None

    return f"#{rgb_str.upper()}"


def apply_tint(hex_color: str, tint: Optional[float]) -> str:
    """根据 Excel 规则对颜色应用 tint 值"""

    if tint in (None, 0):
        return hex_color

    base = hex_color.lstrip('#')
    if len(base) != 6:
        return hex_color

    def _clamp(value: float) -> int:
        return max(0, min(255, int(round(value))))

    channels = [int(base[i : i + 2], 16) for i in range(0, 6, 2)]
    adjusted: List[int] = []

    for channel in channels:
        if tint < 0:
            value = channel * (1 + tint)
        else:
            value = channel * (1 - tint) + 255 * tint
        adjusted.append(_clamp(value))

    return '#{:02X}{:02X}{:02X}'.format(*adjusted)


def get_openpyxl_color(color_obj) -> Optional[str]:
    """提取 openpyxl Color 对象的 HEX 值"""

    if not color_obj:
        return None

    color_type = getattr(color_obj, 'type', None)

    if color_type == 'rgb' and getattr(color_obj, 'rgb', None):
        return rgb_to_hex(color_obj.rgb)

    if color_type == 'theme':
        theme_index = getattr(color_obj, 'theme', None)
        if theme_index is not None and theme_index in DEFAULT_THEME_COLORS:
            base = DEFAULT_THEME_COLORS[theme_index]
            return apply_tint(base, getattr(color_obj, 'tint', None))

    if color_type == 'indexed':
        indexed = getattr(color_obj, 'indexed', None)
        if indexed is not None and indexed < len(COLOR_INDEX):
            return rgb_to_hex(COLOR_INDEX[indexed])

    if getattr(color_obj, 'auto', None):
        return '#000000'

    raw_rgb = getattr(color_obj, 'rgb', None)
    return rgb_to_hex(raw_rgb)


def get_xlrd_color(book, colour_index: Optional[int]) -> Optional[str]:
    """将 xlrd 的颜色索引转换为 HEX"""

    if colour_index in (None, 0x7FFF):  # 自动
        return None

    if hasattr(book, 'colour_map') and colour_index in book.colour_map:
        r, g, b = book.colour_map[colour_index]
        return '#{:02X}{:02X}{:02X}'.format(r, g, b)

    return None


def build_openpyxl_cell_style(cell) -> CellStyle:
    """从 openpyxl 单元格抽取样式"""

    style = CellStyle()

    if cell.fill and cell.fill.patternType not in (None, 'none'):
        bg_color = get_openpyxl_color(cell.fill.fgColor)
        if bg_color:
            style.background_color = bg_color

    font = cell.font
    if font:
        style.font_color = get_openpyxl_color(font.color)
        style.bold = bool(font.bold)
        style.italic = bool(font.italic)
        style.underline = bool(font.underline and font.underline != 'none')
        style.font_size = font.size
        style.font_name = font.name

    alignment = cell.alignment
    if alignment:
        if alignment.horizontal:
            style.horizontal_align = HORIZONTAL_ALIGN_MAP.get(
                alignment.horizontal, alignment.horizontal
            )
        if alignment.vertical:
            style.vertical_align = VERTICAL_ALIGN_MAP.get(
                alignment.vertical, alignment.vertical
            )

    border = cell.border
    if border:
        for side_name in ('left', 'right', 'top', 'bottom'):
            border_side = getattr(border, side_name, None)
            if border_side and border_side.style:
                width = OPENPYXL_BORDER_WIDTH.get(border_side.style, '1px')
                color = get_openpyxl_color(border_side.color) or '#000000'
                style.borders[side_name] = BorderSpec(width=width, color=color)

    return style


def build_xlrd_cell_style(book, sheet, row: int, col: int) -> CellStyle:
    """从 xlrd 单元格抽取样式"""

    style = CellStyle()

    if not hasattr(sheet, 'cell_xf_index'):  # 没有格式信息
        return style

    xf_index = sheet.cell_xf_index(row, col)
    xf = book.xf_list[xf_index]

    font = book.font_list[xf.font_index]
    style.bold = bool(font.bold or (font.weight and font.weight >= 700))
    style.italic = bool(font.italic)
    style.underline = bool(font.underlined or font.underline_type)
    style.font_size = font.height / 20 if font.height else None
    style.font_name = font.name if font.name else None
    style.font_color = get_xlrd_color(book, font.colour_index)

    alignment = xf.alignment
    if alignment:
        style.horizontal_align = XL_HORIZONTAL_ALIGN.get(alignment.hor_align)
        style.vertical_align = XL_VERTICAL_ALIGN.get(alignment.vert_align)

    background = xf.background
    if background and background.fill_pattern:
        fg = get_xlrd_color(book, background.pattern_colour_index)
        bg = get_xlrd_color(book, background.background_colour_index)
        style.background_color = fg or bg

    border = xf.border
    if border:
        for side_name, line_style_attr, color_attr in (
            ('left', 'left_line_style', 'left_colour_index'),
            ('right', 'right_line_style', 'right_colour_index'),
            ('top', 'top_line_style', 'top_colour_index'),
            ('bottom', 'bottom_line_style', 'bottom_colour_index'),
        ):
            line_style = getattr(border, line_style_attr, 0)
            width = XL_BORDER_WIDTH.get(line_style)
            if not width:
                continue
            color = get_xlrd_color(book, getattr(border, color_attr)) or '#000000'
            style.borders[side_name] = BorderSpec(width=width, color=color)

    return style


def build_openpyxl_sheet_data(worksheet) -> SheetData:
    """将 openpyxl Worksheet 转换为 SheetData"""

    max_row = worksheet.max_row or 0
    max_col = worksheet.max_column or 0
    cells: Dict[Tuple[int, int], CellData] = {}

    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = worksheet.cell(row=row, column=col)
            value = cell.value if cell.value is not None else ""
            style = build_openpyxl_cell_style(cell)
            cells[(row, col)] = CellData(value=value, style=style)

    merged_map = get_openpyxl_merged_map(worksheet)
    return SheetData(worksheet.title, max_row, max_col, cells, merged_map)


def build_xlrd_sheet_data(book, sheet) -> SheetData:
    """将 xlrd sheet 转换为 SheetData"""

    max_row = sheet.nrows
    max_col = sheet.ncols
    cells: Dict[Tuple[int, int], CellData] = {}

    for row in range(max_row):
        for col in range(max_col):
            value = sheet.cell_value(row, col)
            cell_type = sheet.cell_type(row, col)

            if cell_type == xlrd.XL_CELL_DATE and xldate:  # type: ignore[attr-defined]
                try:
                    dt = xldate.xldate_as_datetime(value, book.datemode)
                    value = dt.strftime('%Y-%m-%d %H:%M:%S') if dt.time() else dt.strftime('%Y-%m-%d')
                except Exception:
                    pass
            elif cell_type == xlrd.XL_CELL_NUMBER:
                if value == int(value):
                    value = int(value)
            elif cell_type == xlrd.XL_CELL_BOOLEAN:
                value = 'TRUE' if value else 'FALSE'
            elif cell_type in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                value = ""

            style = build_xlrd_cell_style(book, sheet, row, col)
            cells[(row + 1, col + 1)] = CellData(value=value, style=style)

    merged_map = get_xlrd_merged_map(sheet)
    return SheetData(sheet.name, max_row, max_col, cells, merged_map)


def get_openpyxl_merged_map(worksheet) -> Dict[Tuple[int, int], Tuple[int, int]]:
    merged: Dict[Tuple[int, int], Tuple[int, int]] = {}

    for merged_range in worksheet.merged_cells.ranges:
        min_row, min_col = merged_range.min_row, merged_range.min_col
        max_row, max_col = merged_range.max_row, merged_range.max_col

        rowspan = max_row - min_row + 1
        colspan = max_col - min_col + 1
        merged[(min_row, min_col)] = (rowspan, colspan)

        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                if row == min_row and col == min_col:
                    continue
                merged[(row, col)] = (0, 0)

    return merged


def get_xlrd_merged_map(sheet) -> Dict[Tuple[int, int], Tuple[int, int]]:
    merged: Dict[Tuple[int, int], Tuple[int, int]] = {}

    for (rlo, rhi, clo, chi) in getattr(sheet, 'merged_cells', []):
            min_row = rlo + 1
            max_row = rhi
            min_col = clo + 1
            max_col = chi

            rowspan = max_row - min_row + 1
            colspan = max_col - min_col + 1
            merged[(min_row, min_col)] = (rowspan, colspan)

            for row in range(min_row, max_row + 1):
                for col in range(min_col, max_col + 1):
                    if row == min_row and col == min_col:
                        continue
                    merged[(row, col)] = (0, 0)

    return merged


def format_cell_value(value: Any) -> str:
    if value is None:
        return ""
    return str(value)


def cell_style_to_css(style: CellStyle) -> str:
    parts: List[str] = []

    if style.background_color:
        parts.append(f"background-color: {style.background_color};")

    if style.font_color:
        parts.append(f"color: {style.font_color};")

    if style.bold:
        parts.append("font-weight: bold;")

    if style.italic:
        parts.append("font-style: italic;")

    if style.underline:
        parts.append("text-decoration: underline;")

    if style.font_size:
        parts.append(f"font-size: {style.font_size:g}pt;")

    if style.font_name:
        safe_font = style.font_name.replace("'", "\'")
        parts.append(f"font-family: '{safe_font}', sans-serif;")

    if style.horizontal_align:
        parts.append(f"text-align: {style.horizontal_align};")

    if style.vertical_align:
        parts.append(f"vertical-align: {style.vertical_align};")

    for side, border in style.borders.items():
        parts.append(f"border-{side}: {border.width} solid {border.color};")

    parts.append("padding: 5px;")
    return " ".join(parts)


def sheet_to_html(sheet: SheetData) -> str:
    html: List[str] = []
    html.append('<div class="sheet-container">')
    html.append(f'<h2 class="sheet-title">{sheet.name}</h2>')
    html.append('<table class="excel-table">')

    for row in range(1, sheet.max_row + 1):
        html.append('<tr>')
        for col in range(1, sheet.max_col + 1):
            coord = (row, col)
            rowspan, colspan = (1, 1)

            if coord in sheet.merged_map:
                rowspan, colspan = sheet.merged_map[coord]
                if rowspan == 0 and colspan == 0:
                    continue

            cell = sheet.cells.get(coord, CellData())
            value = format_cell_value(cell.value)
            style_attr = cell_style_to_css(cell.style)

            rowspan_attr = f' rowspan="{rowspan}"' if rowspan > 1 else ''
            colspan_attr = f' colspan="{colspan}"' if colspan > 1 else ''
            style_html = f' style="{style_attr}"' if style_attr else ''

            html.append(f'<td{rowspan_attr}{colspan_attr}{style_html}>{value}</td>')
        html.append('</tr>')

    html.append('</table>')
    html.append('</div>')
    return '\n'.join(html)


def create_html_document(sheets_html: Sequence[str], title: str) -> str:
    return f"""<!DOCTYPE html>
<html lang=\"zh-CN\">
<head>
    <meta charset=\"UTF-8\">
    <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">
    <title>{title}</title>
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 20px;
            min-height: 100vh;
        }}
        .container {{
            max-width: 1400px;
            margin: 0 auto;
            background: white;
            border-radius: 12px;
            box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
            padding: 30px;
        }}
        h1 {{
            color: #667eea;
            text-align: center;
            margin-bottom: 30px;
            font-size: 2.5em;
            text-shadow: 2px 2px 4px rgba(0, 0, 0, 0.1);
        }}
        .sheet-container {{
            margin-bottom: 40px;
            border-radius: 8px;
            overflow: hidden;
        }}
        .sheet-title {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 15px 20px;
            margin: 0 0 20px 0;
            border-radius: 8px;
            font-size: 1.5em;
            box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        }}
        .excel-table {{
            width: 100%;
            border-collapse: collapse;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
            background: white;
        }}
        .excel-table td {{
            border: 1px solid #ddd;
            padding: 8px;
            min-width: 50px;
            word-wrap: break-word;
        }}
        .excel-table tr:hover {{
            background-color: rgba(102, 126, 234, 0.05);
        }}
        @media print {{
            body {{
                background: white;
                padding: 0;
            }}
            .container {{
                box-shadow: none;
                padding: 10px;
            }}
            .excel-table tr:hover {{
                background-color: transparent;
            }}
        }}
        .footer {{
            text-align: center;
            margin-top: 30px;
            padding-top: 20px;
            border-top: 2px solid #f0f0f0;
            color: #666;
            font-size: 0.9em;
        }}
    </style>
</head>
<body>
    <div class=\"container\">
        <h1>📊 {title}</h1>
        {''.join(sheets_html)}
        <div class=\"footer\">
            Generated by Excel to HTML Converter
        </div>
    </div>
</body>
</html>"""


def resolve_sheet_names(all_names: Sequence[str], sheet_name: Optional[str], all_sheets: bool) -> List[str]:
    if not all_names:
        raise ValueError('Workbook does not contain any sheets.')

    if sheet_name:
        if sheet_name not in all_names:
            raise ValueError(f"Sheet '{sheet_name}' not found. Available: {', '.join(all_names)}")
        return [sheet_name]

    if all_sheets:
        return list(all_names)

    return [all_names[0]]


def convert_excel_to_html(
    input_file: str,
    output_file: str,
    sheet_name: Optional[str] = None,
    all_sheets: bool = False,
) -> None:
    """主入口：读取 Excel 并写入 HTML"""

    if not os.path.exists(input_file):
        raise FileNotFoundError(f"Input file not found: {input_file}")

    input_path = Path(input_file)
    ext = input_path.suffix.lower()

    print(f"📖 Reading Excel file: {input_file}")

    sheets: List[SheetData] = []
    if ext in {'.xlsx', '.xlsm', '.xltx', '.xltm'}:
        if load_workbook is None:
            raise ImportError("openpyxl is required to read .xlsx files. Please install it first.")
        workbook = load_workbook(input_file, data_only=True)
        targets = resolve_sheet_names(workbook.sheetnames, sheet_name, all_sheets)
        print(f"📝 Converting sheets: {', '.join(targets)}")
        for name in targets:
            print(f"  ⚙️  Processing sheet: {name}")
            sheets.append(build_openpyxl_sheet_data(workbook[name]))

    elif ext == '.xls':
        if xlrd is None:
            raise ImportError("xlrd==1.2.0 is required to read .xls files. Please install it first.")
        book = xlrd.open_workbook(input_file, formatting_info=True)
        targets = resolve_sheet_names(book.sheet_names(), sheet_name, all_sheets)
        print(f"📝 Converting sheets: {', '.join(targets)}")
        for name in targets:
            print(f"  ⚙️  Processing sheet: {name}")
            sheet = book.sheet_by_name(name)
            sheets.append(build_xlrd_sheet_data(book, sheet))
    else:
        raise ValueError('Unsupported file type. Please provide .xls or .xlsx files.')

    sheets_html = [sheet_to_html(sheet) for sheet in sheets]
    html_document = create_html_document(sheets_html, title=input_path.stem)

    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open('w', encoding='utf-8') as fp:
        fp.write(html_document)

    print(f"✅ HTML file created successfully: {output_file}")
    print(f"📊 Converted {len(sheets)} sheet(s)")


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description='Excel to HTML Converter - 将 Excel 表格转换为带格式的 HTML 文件',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''Examples:\n\\
  # 转换第一个 sheet\n  python excel_to_html.py input.xlsx -o output.html\n\\
  # 转换指定 sheet\n  python excel_to_html.py input.xls --sheet "数据" -o data.html\n\\
  # 转换全部 sheet\n  python excel_to_html.py workbook.xlsx --all-sheets -o report.html'''
    )

    parser.add_argument('input', type=str, help='Input Excel file path (.xls / .xlsx)')
    parser.add_argument('-o', '--output', type=str, required=True, help='Output HTML file path')
    parser.add_argument('-s', '--sheet', type=str, help='Sheet name to convert (optional)')
    parser.add_argument('-a', '--all-sheets', action='store_true', help='Convert all sheets into a single HTML file')

    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> None:
    args = parse_args(argv)
    try:
        convert_excel_to_html(
            input_file=args.input,
            output_file=args.output,
            sheet_name=args.sheet,
            all_sheets=args.all_sheets,
        )
    except Exception as exc:  # pragma: no cover - CLI 友好报错
        print(f"❌ Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
