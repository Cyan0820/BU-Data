import pandas as pd
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.worksheet import ColumnDimension
from copy import copy
from datetime import datetime
from openpyxl.styles import numbers, Alignment

def format_date_cell(cell, row_num):
    """格式化日期单元格
    row_num: 当前行号
    """
    try:
        # 只处理第9行
        if row_num != 9:
            return
            
        if isinstance(cell.value, (int, float)):
            # 如果是Excel序列号，转换为datetime
            date = datetime.fromordinal(datetime(1900, 1, 1).toordinal() + int(cell.value) - 2)
            cell.value = date
            cell.number_format = 'yyyy/m/d'
        elif isinstance(cell.value, datetime):
            cell.number_format = 'yyyy/m/d'
    except:
        pass

def copy_cell_style(source_cell, target_cell):
    """安全地复制单元格样式"""
    try:
        # 即使has_style为False，也可能有默认样式，所以强制复制
        if source_cell.font is not None:
            target_cell.font = copy(source_cell.font)
        if source_cell.border is not None:
            target_cell.border = copy(source_cell.border)
        if source_cell.fill is not None:
            target_cell.fill = copy(source_cell.fill)
        if source_cell.number_format is not None:
            target_cell.number_format = source_cell.number_format
        if source_cell.protection is not None:
            target_cell.protection = copy(source_cell.protection)
        if source_cell.alignment is not None:
            target_cell.alignment = copy(source_cell.alignment)
    except Exception as e:
        # 如果复制样式失败，至少尝试基本样式
        try:
            if source_cell.has_style:
                target_cell.font = copy(source_cell.font)
                target_cell.border = copy(source_cell.border)
                target_cell.fill = copy(source_cell.fill)
                target_cell.number_format = source_cell.number_format
                target_cell.protection = copy(source_cell.protection)
                target_cell.alignment = copy(source_cell.alignment)
        except:
            pass

def setup_sheet_properties(ws):
    """设置工作表的基本属性，包括分组设置"""
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.summaryRight = False
    # 设置视图属性，确保分组默认收起
    ws.sheet_view.showOutlineSymbols = True
    ws.sheet_view.view = "normal"

def group_empty_columns(ws, start_col, end_col):
    """将A到BU列和CL到ET列组合起来"""
    # 第一组：A到BU (1-73)
    for col in range(1, 74):  # A到BU
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 73:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # 第二组：CL到ET (90-150)
    for col in range(90, 151):  # CL到ET
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 150:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)

def print_sheet_sample(ws, title=""):
    """打印工作表的样本数据"""
    if title:
        print(f"\n{title}")

def get_data_range(ws):
    """获取工作表中实际有数据的范围"""
    min_row = None
    max_row = None
    min_col = None
    max_col = None
    
    # 找到第一个非空单元格的行
    for row in range(1, ws.max_row + 1):
        row_has_data = False
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=row, column=col).value is not None:
                row_has_data = True
                min_row = row
                break
        if row_has_data:
            break
    
    # 找到最后一个非空单元格的行
    for row in range(ws.max_row, 0, -1):
        row_has_data = False
        for col in range(1, ws.max_column + 1):
            if ws.cell(row=row, column=col).value is not None:
                row_has_data = True
                max_row = row
                break
        if row_has_data:
            break
    
    # 找到第一个非空单元格的列
    for col in range(1, ws.max_column + 1):
        col_has_data = False
        for row in range(1, ws.max_row + 1):
            if ws.cell(row=row, column=col).value is not None:
                col_has_data = True
                min_col = col
                break
        if col_has_data:
            break
    
    # 找到最后一个非空单元格的列
    for col in range(ws.max_column, 0, -1):
        col_has_data = False
        for row in range(1, ws.max_row + 1):
            if ws.cell(row=row, column=col).value is not None:
                col_has_data = True
                max_col = col
                break
        if col_has_data:
            break
    
    if any(x is None for x in [min_row, max_row, min_col, max_col]):
        print(f"警告: 工作表 {ws.title} 似乎是空的")
        return 1, 1, 1, 1
    
    return min_row, max_row, min_col, max_col

def copy_range_with_style(source_ws, target_ws, start_row, start_col, src_min_row, src_max_row, src_min_col, src_max_col):
    """复制指定范围的数据和样式"""
    print(f"正在处理: {source_ws.title} -> {target_ws.title}")
    
    from openpyxl.styles import Alignment
    
    # 复制数据
    for i in range(src_min_row, src_max_row + 1):
        for j in range(src_min_col, src_max_col + 1):
            source_cell = source_ws.cell(row=i, column=j)
            target_row = start_row + i - src_min_row
            target_col = start_col + j - src_min_col
            target_cell = target_ws.cell(row=target_row, column=target_col)
            
            # 复制值
            target_cell.value = source_cell.value
            
            # 复制样式（包括对齐方式、底色、字体等）
            copy_cell_style(source_cell, target_cell)
            
            # 对第8行和第9行进行日期格式处理
            format_date_cell(target_cell, target_row)
            
            # 复制列宽
            source_col_letter = get_column_letter(j)
            target_col_letter = get_column_letter(target_col)
            if source_col_letter in source_ws.column_dimensions:
                target_ws.column_dimensions[target_col_letter].width = \
                    source_ws.column_dimensions[source_col_letter].width
            
            # 注意：不再强制覆盖对齐方式，保留源文件的格式
            # 如果需要特定的对齐规则，可以在copy_cell_style后单独处理

def adjust_column_width(ws):
    """调整列宽"""
    for col in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col)
        max_length = 0
        for cell in ws[col_letter]:
            try:
                if cell.value:
                    # 获取单元格内容的长度
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
            except:
                pass
        
        # 设置列宽（根据内容长度调整，最小8，最大30）
        adjusted_width = min(max(8, max_length + 2), 30)
        ws.column_dimensions[col_letter].width = adjusted_width

def get_sheet_name_mapping():
    """从handle-mapping表获取游戏名称映射关系"""
    mapping_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
    
    try:
        # 读取递延使用sheet
        mapping_df = pd.read_excel(mapping_path, sheet_name='递延使用')
        
        # 创建映射字典：四级游戏名称 -> 樱琪输出sheet名
        name_mapping = {}
        for _, row in mapping_df.iterrows():
            if pd.notna(row['四级游戏名称']) and pd.notna(row['樱琪输出sheet名']):
                name_mapping[row['四级游戏名称']] = row['樱琪输出sheet名']
        
        return name_mapping
    except Exception as e:
        print(f"读取handle-mapping表时出错: {str(e)}")
        return {}

def copy_and_group_sheet(source_ws, target_ws, is_star_sheet):
    """复制sheet内容并进行分组
    is_star_sheet: 是否是Star国服sheet
    """
    # 获取源数据范围
    min_row, max_row, min_col, max_col = get_data_range(source_ws)
    
    # 设置目标起始行
    target_start_row = 59 if is_star_sheet else 23  # 修改起始行
    
    # 复制数据到G列开始（原来是I列，现在往左移2列）
    copy_range_with_style(source_ws, target_ws, target_start_row, 7,  # G列是第7列
                         min_row, max_row, min_col, max_col)
    
    # 设置分组范围
    group_end_row = 57 if is_star_sheet else 21  # 修改分组结束行
    
    # 创建行分组并设置默认收起
    target_ws.row_dimensions.group(start=1, end=group_end_row, outline_level=1, hidden=True)
    for i in range(1, group_end_row + 1):
        target_ws.row_dimensions[i].hidden = True
        target_ws.row_dimensions[i].outline_level = 1
    
    # 使用outline_level确保分组生效
    target_ws.sheet_properties.outlinePr.summaryBelow = False
    target_ws.sheet_properties.outlinePr.summaryRight = False

def group_summary_sheets_columns(ws):
    """对汇总sheet进行列分组，并保留有数据的游戏列可见"""
    # 空白前置区域收起：B到BV (2-74)，BW开始是递延后数据块。
    for col in range(2, 75):
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 74:
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)

    # 两块汇总数据之间的空白区域收起：CN到EU (92-151)。
    for col in range(92, 152):
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 151:
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)

    # 不递延数据块之后的空白区域收起。
    for col in range(169, 192):
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 191:
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)

    # 汇总页最重要的是能直接看到游戏列；只要该列有内容，就展开显示。
    for col in range(75, min(ws.max_column, 191) + 1):
        has_value = any(ws.cell(row=row, column=col).value not in (None, '') for row in range(1, ws.max_row + 1))
        if has_value:
            col_letter = get_column_letter(col)
            ws.column_dimensions[col_letter].hidden = False
            ws.column_dimensions[col_letter].outline_level = 0

    try:
        ws.sheet_view.selection[0].activeCell = 'BW8'
        ws.sheet_view.selection[0].sqref = 'BW8'
    except Exception:
        pass

def is_summary_output_sheet(sheet_name):
    """最终输出中的财年汇总或当月汇总sheet"""
    return (
        sheet_name.startswith('FY') and sheet_name.endswith('汇总')
    ) or re.match(r'^\d{4}年\d{1,2}月$', sheet_name) is not None

def sheet_has_numeric_data(ws):
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, (int, float)) and abs(cell.value) > 1e-9:
                return True
    return False

def group_other_sheets_columns(ws):
    """对游戏sheet进行列分组"""
    # 第一组：B到BV (2-74)
    for col in range(2, 75):  # B到BV
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 74:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # 第二组：BY到CJ (77-88)
    for col in range(77, 89):  # BY到CJ
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 88:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # CK (89) 不组合，跳过
    
    # 第二点五组：CL (90)
    col_letter = get_column_letter(90)
    ws.column_dimensions[col_letter].outline_level = 1
    ws.column_dimensions[col_letter].hidden = True
    
    # 第三组：CM到CW (91-101)
    for col in range(91, 102):  # CM到CW
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 101:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # CX (102) 不组合，跳过
    
    # 第四组：CY到DJ (103-114) - CX和DK列不组合，中间的要组合
    for col in range(103, 115):  # CY到DJ
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 114:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # DK (115) 不组合，跳过
    
    # DL (116) 不组合，跳过
    
    # 第五组：DM到EK (117-141)
    for col in range(117, 142):  # DM到EK
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 141:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # 第五点五组：EL到EU (142-151)
    for col in range(142, 152):  # EL到EU
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 151:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # EV (152) 是不递延数据起始，跳过
    
    # 第五点七五组：EW到FI (153-165) - 新增组合
    for col in range(153, 166):  # EW到FI
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 165:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # FJ (166) 不组合，跳过
    
    # 第六组：FK到FV (167-178) - 新增组合
    for col in range(167, 179):  # FK到FV
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 178:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)
    
    # 第七组：FX到GI (180-191)
    for col in range(180, 192):  # FX到GI
        col_letter = get_column_letter(col)
        next_letter = get_column_letter(col + 1)
        ws.column_dimensions[col_letter].outline_level = 1
        ws.column_dimensions[col_letter].hidden = True
        if col < 191:  # 除了最后一列，每列都要和下一列分组
            ws.column_dimensions.group(start=col_letter, end=next_letter, outline_level=1, hidden=True)

def copy_sheet_format(source_ws, target_ws):
    """完整复制源sheet的格式到目标sheet，像格式刷一样覆盖所有格式"""
    print(f"正在复制格式: {source_ws.title} -> {target_ws.title}")
    
    # 获取两个sheet的实际数据范围
    src_min_row, src_max_row, src_min_col, src_max_col = get_data_range(source_ws)
    tgt_min_row, tgt_max_row, tgt_min_col, tgt_max_col = get_data_range(target_ws)
    
    # 确定要复制的范围（取两者的并集，覆盖所有有数据的区域）
    min_row = min(src_min_row, tgt_min_row)
    max_row = max(src_max_row, tgt_max_row)
    min_col = min(src_min_col, tgt_min_col)
    max_col = max(src_max_col, tgt_max_col)
    
    # 完整复制所有单元格样式（包括空单元格），覆盖整个范围
    print(f"复制单元格格式: 行 {min_row}-{max_row}, 列 {min_col}-{max_col}")
    for row_idx in range(min_row, max_row + 1):
        for col_idx in range(min_col, max_col + 1):
            source_cell = source_ws.cell(row=row_idx, column=col_idx)
            target_cell = target_ws.cell(row=row_idx, column=col_idx)
            
            # 完整复制单元格样式（即使单元格为空也复制格式）
            copy_cell_style(source_cell, target_cell)
    
    # 复制所有列宽和列属性
    print("复制列格式...")
    for col_letter in source_ws.column_dimensions:
        # 如果目标sheet没有该列，创建它
        if col_letter not in target_ws.column_dimensions:
            from openpyxl.worksheet.dimensions import ColumnDimension
            target_ws.column_dimensions[col_letter] = ColumnDimension(target_ws, index=col_letter)
        
        source_col = source_ws.column_dimensions[col_letter]
        target_col = target_ws.column_dimensions[col_letter]
        
        # 复制列宽
        if hasattr(source_col, 'width') and source_col.width is not None:
            target_col.width = source_col.width
        
        # 复制列分组信息
        if hasattr(source_col, 'outline_level'):
            target_col.outline_level = source_col.outline_level
        if hasattr(source_col, 'hidden'):
            target_col.hidden = source_col.hidden
        if hasattr(source_col, 'collapsed'):
            target_col.collapsed = source_col.collapsed
    
    # 复制所有行高和行属性
    print("复制行格式...")
    for row_num in source_ws.row_dimensions:
        # 如果目标sheet没有该行，创建它
        if row_num not in target_ws.row_dimensions:
            from openpyxl.worksheet.dimensions import RowDimension
            target_ws.row_dimensions[row_num] = RowDimension(target_ws, index=row_num)
        
        source_row = source_ws.row_dimensions[row_num]
        target_row = target_ws.row_dimensions[row_num]
        
        # 复制行高
        if hasattr(source_row, 'height') and source_row.height is not None:
            target_row.height = source_row.height
        
        # 复制行分组信息
        if hasattr(source_row, 'outline_level'):
            target_row.outline_level = source_row.outline_level
        if hasattr(source_row, 'hidden'):
            target_row.hidden = source_row.hidden
        if hasattr(source_row, 'collapsed'):
            target_row.collapsed = source_row.collapsed
    
    # 复制合并单元格信息
    print("复制合并单元格...")
    # 先取消目标sheet的所有合并单元格（需要转换为字符串列表）
    merged_ranges_list = [str(r) for r in target_ws.merged_cells.ranges]
    if merged_ranges_list:
        target_ws.unmerge_cells(merged_ranges_list)
    # 复制源sheet的合并单元格
    for merged_range in source_ws.merged_cells.ranges:
        try:
            target_ws.merge_cells(str(merged_range))
        except:
            pass
    
    # 复制sheet属性
    print("复制sheet属性...")
    if hasattr(source_ws.sheet_properties, 'outlinePr'):
        target_ws.sheet_properties.outlinePr.summaryBelow = source_ws.sheet_properties.outlinePr.summaryBelow
        target_ws.sheet_properties.outlinePr.summaryRight = source_ws.sheet_properties.outlinePr.summaryRight
    
    # 复制sheet视图设置
    if hasattr(source_ws, 'sheet_view'):
        try:
            # 复制视图属性
            target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
            target_ws.sheet_view.showRowColHeaders = source_ws.sheet_view.showRowColHeaders
            target_ws.sheet_view.showOutlineSymbols = source_ws.sheet_view.showOutlineSymbols
            target_ws.sheet_view.view = source_ws.sheet_view.view
        except:
            pass
    
    print("格式复制完成")

def main():
    # 设置基础路径
    base_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(__file__))))
    
    # 输入文件路径
    input_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '处理樱琪格式')
    deferred_file = os.path.join(input_dir, '樱琪格式-第一步-递延后展示报表.xlsx')
    non_deferred_file = os.path.join(input_dir, '樱琪格式-第一步-递延前展示报表.xlsx')
    jiuyou_file = os.path.join(input_dir, '樱琪格式-第二步-九游摊销处理.xlsx')
    
    # 获取当前日期
    current_date = datetime.now().strftime('%Y%m%d')
    
    # 输出文件路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '处理樱琪格式')
    output_file = os.path.join(output_dir, f'樱琪格式-第三步-合并FY26数据_{current_date}.xlsx')
    
    # 桌面输出路径 - 修改文件名格式
    desktop_file = os.path.join('/Users/yuqingchen/Desktop', f'月度预测_{current_date}.xlsx')
    
    try:
        # 获取sheet名称映射关系
        sheet_name_mapping = get_sheet_name_mapping()
        
        # 检查输入文件是否存在
        if not os.path.exists(deferred_file):
            raise FileNotFoundError(f'递延文件不存在: {deferred_file}')
        if not os.path.exists(non_deferred_file):
            raise FileNotFoundError(f'不递延文件不存在: {non_deferred_file}')
        if not os.path.exists(jiuyou_file):
            raise FileNotFoundError(f'九游摊销处理文件不存在: {jiuyou_file}')
        
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
        
        print("开始处理...")
        # 读取工作簿（保留样式，不使用data_only）
        deferred_wb = load_workbook(deferred_file, data_only=False)
        non_deferred_wb = load_workbook(non_deferred_file, data_only=False)
        jiuyou_wb = load_workbook(jiuyou_file, data_only=False)
        
        # 创建新的工作簿
        new_wb = Workbook()
        
        # 删除新工作簿的默认sheet
        if 'Sheet' in new_wb.sheetnames:
            del new_wb['Sheet']
        
        print("\n处理递延数据...")
        # 首先处理递延数据
        for sheet_name in deferred_wb.sheetnames:
            if sheet_name != '递延':  # 排除模板sheet
                source_ws = deferred_wb[sheet_name]
                if sheet_name == '汇总' and not sheet_has_numeric_data(source_ws):
                    print("跳过空的旧汇总sheet: 汇总")
                    continue

                game_name = sheet_name.replace('_递延', '')
                
                # 获取映射后的sheet名称
                mapped_sheet_name = sheet_name_mapping.get(game_name, game_name)
                
                # 获取源数据范围
                min_row, max_row, min_col, max_col = get_data_range(source_ws)
                
                # 创建新sheet并设置属性
                new_sheet = new_wb.create_sheet(title=mapped_sheet_name)
                setup_sheet_properties(new_sheet)
                
                # 复制数据
                copy_range_with_style(source_ws, new_sheet, 8, 75,  # BW列是第75列
                                    min_row, max_row, min_col, max_col)
                
                # 添加列分组
                if is_summary_output_sheet(mapped_sheet_name):
                    group_summary_sheets_columns(new_sheet)
                else:
                    group_other_sheets_columns(new_sheet)
                
                # 调整列宽
                adjust_column_width(new_sheet)

        # 处理递延汇总sheet -> 合并到“汇总”
        if '递延' in deferred_wb.sheetnames:
            summary_sheet_name = 'FY27汇总'
            if summary_sheet_name not in new_wb.sheetnames:
                summary_ws = new_wb.create_sheet(title=summary_sheet_name)
                setup_sheet_properties(summary_ws)
            else:
                summary_ws = new_wb[summary_sheet_name]

            source_ws = deferred_wb['递延']
            min_row, max_row, min_col, max_col = get_data_range(source_ws)
            # 将递延汇总放到与其他sheet一致的位置：从BW列开始
            copy_range_with_style(source_ws, summary_ws, 8, 75,
                                  min_row, max_row, min_col, max_col)
            group_summary_sheets_columns(summary_ws)
            adjust_column_width(summary_ws)
        
        print("\n处理不递延数据...")
        # 然后处理不递延数据
        for sheet_name in non_deferred_wb.sheetnames:
            if sheet_name != '不递延':  # 排除模板sheet
                source_ws = non_deferred_wb[sheet_name]
                if sheet_name == '汇总' and not sheet_has_numeric_data(source_ws):
                    print("跳过空的旧汇总sheet: 汇总")
                    continue

                game_name = sheet_name.replace('_不递延', '')
                
                # 获取映射后的sheet名称
                mapped_sheet_name = sheet_name_mapping.get(game_name, game_name)
                
                # 检查对应的sheet是否存在
                if mapped_sheet_name not in new_wb.sheetnames:
                    print(f"创建新sheet: {mapped_sheet_name}")
                    new_sheet = new_wb.create_sheet(title=mapped_sheet_name)
                    setup_sheet_properties(new_sheet)
                else:
                    new_sheet = new_wb[mapped_sheet_name]
                
                # 获取源数据范围
                min_row, max_row, min_col, max_col = get_data_range(source_ws)
                
                # 复制数据到FV列（第152列）
                copy_range_with_style(source_ws, new_sheet, 8, 152,
                                    min_row, max_row, min_col, max_col)
                
                # 添加列分组
                if is_summary_output_sheet(mapped_sheet_name):
                    group_summary_sheets_columns(new_sheet)
                else:
                    group_other_sheets_columns(new_sheet)
                
                # 调整列宽
                adjust_column_width(new_sheet)

        # 处理不递延汇总sheet -> 合并到“汇总”
        if '不递延' in non_deferred_wb.sheetnames:
            summary_sheet_name = 'FY27汇总'
            if summary_sheet_name not in new_wb.sheetnames:
                summary_ws = new_wb.create_sheet(title=summary_sheet_name)
                setup_sheet_properties(summary_ws)
            else:
                summary_ws = new_wb[summary_sheet_name]

            source_ws = non_deferred_wb['不递延']
            min_row, max_row, min_col, max_col = get_data_range(source_ws)
            # 将不递延汇总放到与其他sheet一致的位置：从FV列（第152列）开始
            copy_range_with_style(source_ws, summary_ws, 8, 152,
                                  min_row, max_row, min_col, max_col)
            group_summary_sheets_columns(summary_ws)
            adjust_column_width(summary_ws)
        
        print("\n处理九游摊销数据...")
        # 最后处理九游摊销数据
        for sheet_name in jiuyou_wb.sheetnames:
            source_ws = jiuyou_wb[sheet_name]
            
            # 检查对应的sheet是否存在
            if sheet_name not in new_wb.sheetnames:
                print(f"创建新sheet: {sheet_name}")
                target_ws = new_wb.create_sheet(title=sheet_name)
                setup_sheet_properties(target_ws)
            else:
                target_ws = new_wb[sheet_name]
            
            # 判断是否是Star国服sheet
            is_star_sheet = (sheet_name == '收入预测公式版-Star国服')
            
            # 复制并分组
            copy_and_group_sheet(source_ws, target_ws, is_star_sheet)
            
            # 调整列宽
            adjust_column_width(target_ws)
        
        # 保存新工作簿
        print("\n保存结果...")

        if '汇总' in new_wb.sheetnames and not sheet_has_numeric_data(new_wb['汇总']):
            print("删除空的旧汇总sheet: 汇总")
            del new_wb['汇总']
        
        # 对sheet排序：FY27汇总sheet放第一位，xxxx年x月格式的放第二位，其余按字母排序
        print(f"\n当前所有sheet: {[ws.title for ws in new_wb.worksheets]}")

        summary_ws = None
        month_format_ws = None  # xxxx年x月格式的sheet
        other_sheets = []
        
        # 使用worksheets而不是_sheets，更可靠
        import re
        for ws in list(new_wb.worksheets):
            title = ws.title
            if title == 'FY27汇总':
                summary_ws = ws
                print(f"找到FY27汇总sheet: {title}")
            elif re.match(r'\d{4}年\d{1,2}月', title):
                # xxxx年x月格式的sheet
                if month_format_ws is None:
                    month_format_ws = ws
                    print(f"找到xxxx年x月格式sheet: {title}")
            else:
                other_sheets.append(ws)
        
        # 按字母排序其他sheet
        other_sheets.sort(key=lambda x: x.title)
        
        # 组装sheet顺序：FY27汇总 -> xxxx年x月格式的sheet -> 其他
        ordered_sheets = []
        if summary_ws:
            ordered_sheets.append(summary_ws)
        if month_format_ws:
            # 复制FY27汇总sheet的格式到xxxx年x月格式的sheet
            print(f"\n开始复制格式: FY27汇总 -> {month_format_ws.title}")
            if summary_ws:
                copy_sheet_format(summary_ws, month_format_ws)
            ordered_sheets.append(month_format_ws)
        else:
            print("警告: 未找到xxxx年x月格式的sheet！")
        ordered_sheets.extend(other_sheets)
        
        # 重新排列sheet顺序
        new_wb._sheets = ordered_sheets
        print(f"\n最终sheet顺序: {[ws.title for ws in new_wb.worksheets]}")
        
        # 保存系统路径文件
        new_wb.save(output_file)
        
        # 保存桌面文件
        new_wb.save(desktop_file)
        
        print(f"\n✅文件已保存至：")
        print(f"系统路径：{output_file}")
        print(f"桌面路径：{desktop_file}")
        
    except Exception as e:
        print(f"❌保存失败: {str(e)}")
        raise

if __name__ == "__main__":
    main() 
