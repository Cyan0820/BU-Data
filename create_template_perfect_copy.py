#!/usr/bin/env python3
"""
严格按照模板格式创建Excel文件
"""
from openpyxl import load_workbook, Workbook
from copy import copy
import subprocess
import os

def create_template_perfect_copy():
    """严格按照模板格式创建Excel文件"""
    template_file = "/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/经营月会大表.xlsx"
    source_file = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表/展示报表-第四步-经营月会大表.xlsx"
    target_file = "/Users/yuqingchen/Desktop/经营月会大表_模板格式版.xlsx"
    
    if not os.path.exists(template_file):
        print(f"模板文件不存在: {template_file}")
        return False
    
    if not os.path.exists(source_file):
        print(f"源文件不存在: {source_file}")
        return False
    
    try:
        print("正在严格按照模板格式创建Excel文件...")
        
        # 加载模板文件（保持原始格式）
        template_wb = load_workbook(template_file)
        
        # 加载源文件（包含数据）
        source_wb = load_workbook(source_file)
        
        # 创建新的工作簿
        new_wb = Workbook()
        new_wb.remove(new_wb.active)  # 删除默认工作表
        
        # 处理每个工作表
        for sheet_name in ['大表 Star', '大表M2', '大表UWM']:
            if sheet_name in template_wb.sheetnames and sheet_name in source_wb.sheetnames:
                print(f"处理工作表: {sheet_name}")
                
                template_ws = template_wb[sheet_name]
                source_ws = source_wb[sheet_name]
                new_ws = new_wb.create_sheet(sheet_name)
                
                # 完全复制模板的格式和结构
                _copy_worksheet_structure(template_ws, new_ws)
                
                # 复制源文件的数据到对应位置
                _copy_data_from_source(source_ws, new_ws)
        
        # 复制其他工作表（PPT等）
        for sheet_name in template_wb.sheetnames:
            if sheet_name not in ['大表 Star', '大表M2', '大表UWM']:
                print(f"复制工作表: {sheet_name}")
                template_ws = template_wb[sheet_name]
                new_ws = new_wb.create_sheet(sheet_name)
                _copy_worksheet_structure(template_ws, new_ws)
        
        # 关闭工作簿
        template_wb.close()
        source_wb.close()
        
        # 保存新文件
        print(f"保存到: {target_file}")
        new_wb.save(target_file)
        new_wb.close()
        
        # 清除扩展属性
        print("清除扩展属性...")
        subprocess.run(['xattr', '-c', target_file], check=False, capture_output=True)
        
        # 验证文件
        print("验证文件...")
        test_wb = load_workbook(target_file)
        print(f"✅ 模板格式版文件创建成功！工作表: {test_wb.sheetnames}")
        test_wb.close()
        
        return True
        
    except Exception as e:
        print(f"❌ 创建失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def _copy_worksheet_structure(source_ws, target_ws):
    """复制工作表结构（格式、隐藏、分组等）"""
    # 复制工作表基本属性
    target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
    target_ws.sheet_view.showRowColHeaders = source_ws.sheet_view.showRowColHeaders
    target_ws.sheet_view.showZeros = source_ws.sheet_view.showZeros
    target_ws.sheet_view.rightToLeft = source_ws.sheet_view.rightToLeft
    target_ws.sheet_view.tabSelected = source_ws.sheet_view.tabSelected
    target_ws.sheet_view.zoomScale = source_ws.sheet_view.zoomScale
    target_ws.sheet_view.zoomScaleNormal = source_ws.sheet_view.zoomScaleNormal
    
    # 复制工作表保护
    if source_ws.protection.sheet:
        target_ws.protection.sheet = source_ws.protection.sheet
        target_ws.protection.password = source_ws.protection.password
    
    # 复制所有单元格的格式（不复制值）
    for row in source_ws.iter_rows():
        for cell in row:
            target_cell = target_ws[cell.coordinate]
            
            # 只复制格式，不复制值
            if cell.has_style:
                target_cell.font = copy(cell.font)
                target_cell.border = copy(cell.border)
                target_cell.fill = copy(cell.fill)
                target_cell.number_format = cell.number_format
                target_cell.protection = copy(cell.protection)
                target_cell.alignment = copy(cell.alignment)
    
    # 复制列宽和属性（包括隐藏和分组）
    for col in source_ws.column_dimensions:
        source_col = source_ws.column_dimensions[col]
        target_col = target_ws.column_dimensions[col]
        target_col.width = source_col.width
        target_col.hidden = source_col.hidden
        if hasattr(source_col, 'auto_size'):
            target_col.auto_size = source_col.auto_size
        if hasattr(source_col, 'bestFit'):
            target_col.bestFit = source_col.bestFit
        if hasattr(source_col, 'collapsed'):
            target_col.collapsed = source_col.collapsed
        if hasattr(source_col, 'outlineLevel'):
            target_col.outlineLevel = source_col.outlineLevel
        if hasattr(source_col, 'visible'):
            target_col.visible = source_col.visible
    
    # 复制行高和属性（包括隐藏和分组）
    for row in source_ws.row_dimensions:
        source_row = source_ws.row_dimensions[row]
        target_row = target_ws.row_dimensions[row]
        target_row.height = source_row.height
        target_row.hidden = source_row.hidden
        if hasattr(source_row, 'auto_size'):
            target_row.auto_size = source_row.auto_size
        if hasattr(source_row, 'collapsed'):
            target_row.collapsed = source_row.collapsed
        if hasattr(source_row, 'outlineLevel'):
            target_row.outlineLevel = source_row.outlineLevel
        if hasattr(source_row, 'visible'):
            target_row.visible = source_row.visible
    
    # 复制合并单元格
    for merged_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged_range))
    
    # 复制工作表视图
    if hasattr(source_ws.sheet_view, 'pane'):
        target_ws.sheet_view.pane = copy(source_ws.sheet_view.pane)
    
    if hasattr(source_ws.sheet_view, 'selection'):
        target_ws.sheet_view.selection = copy(source_ws.sheet_view.selection)

def _copy_data_from_source(source_ws, target_ws):
    """从源文件复制数据到目标工作表"""
    # 只复制有数据的单元格的值
    for row in source_ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                target_ws[cell.coordinate].value = cell.value


if __name__ == "__main__":
    create_template_perfect_copy()
