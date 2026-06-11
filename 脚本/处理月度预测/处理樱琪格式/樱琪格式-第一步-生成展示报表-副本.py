import pandas as pd
import os
from datetime import datetime
import shutil
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from copy import copy

def convert_excel_date(excel_date):
    """将Excel日期序号转换为datetime对象"""
    try:
        return pd.to_datetime(excel_date, origin='1900-01-01', unit='D')
    except:
        return None

def get_month_str(date):
    """将datetime对象转换为'YYYY年MM月'格式的字符串"""
    if pd.isna(date):
        return None
    return date.strftime('%Y年%m月')

def calculate_column_derived_values(df, col_idx, is_mainland):
    """计算单列的税金、变动成本、毛利和毛利率"""
    # 获取各个科目的值（只取二级分类为空的行）
    revenue = df[(df[0] == '收入') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '收入') & (df[1].isna())].empty else 0
    channel_cost = df[(df[0] == '渠道成本') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '渠道成本') & (df[1].isna())].empty else 0
    ip_cost = df[(df[0] == 'IP成本') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == 'IP成本') & (df[1].isna())].empty else 0
    market_cost = df[(df[0] == '市场投入') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '市场投入') & (df[1].isna())].empty else 0
    ops_cost = df[(df[0] == '运维成本') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '运维成本') & (df[1].isna())].empty else 0
    cs_cost = df[(df[0] == '客服&信息处理') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '客服&信息处理') & (df[1].isna())].empty else 0
    fee_cost = df[(df[0] == '手续费') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '手续费') & (df[1].isna())].empty else 0
    other_cost = df[(df[0] == '其他费用') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '其他费用') & (df[1].isna())].empty else 0
    cp_cost = df[(df[0] == 'CP成本') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == 'CP成本') & (df[1].isna())].empty else 0
    turnover = df[(df[0] == '流水') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '流水') & (df[1].isna())].empty else 0
    
    # 将None值转换为0进行计算
    revenue = 0 if pd.isna(revenue) else revenue
    channel_cost = 0 if pd.isna(channel_cost) else channel_cost
    ip_cost = 0 if pd.isna(ip_cost) else ip_cost
    market_cost = 0 if pd.isna(market_cost) else market_cost
    ops_cost = 0 if pd.isna(ops_cost) else ops_cost
    cs_cost = 0 if pd.isna(cs_cost) else cs_cost
    fee_cost = 0 if pd.isna(fee_cost) else fee_cost
    other_cost = 0 if pd.isna(other_cost) else other_cost
    cp_cost = 0 if pd.isna(cp_cost) else cp_cost
    turnover = 0 if pd.isna(turnover) else turnover
    
    # 1. 计算税金
    if is_mainland:  # 国服游戏
        total_for_tax = revenue + channel_cost + ip_cost + market_cost + ops_cost + cs_cost + fee_cost + other_cost + cp_cost
        tax = total_for_tax * -0.0072  # -0.72%
    else:
        tax = 0
        
    # 2. 计算变动成本
    variable_cost = tax + channel_cost + ip_cost + market_cost + ops_cost + cs_cost + fee_cost + other_cost + cp_cost
    
    # 3. 计算毛利
    gross_profit = revenue + tax + channel_cost + ip_cost + market_cost + ops_cost + cs_cost + fee_cost + other_cost + cp_cost
    
    # 4. 计算毛利率
    gross_margin = gross_profit / turnover if turnover != 0 else None
    
    # 更新计算字段
    tax_row_idx = df[df[0] == '税金'].index
    if not tax_row_idx.empty:
        df.iloc[tax_row_idx[0], col_idx] = tax if tax != 0 else None
        
    cost_row_idx = df[df[0] == '变动成本'].index
    if not cost_row_idx.empty:
        df.iloc[cost_row_idx[0], col_idx] = variable_cost if variable_cost != 0 else None
        
    profit_row_idx = df[df[0] == '毛利'].index
    if not profit_row_idx.empty:
        df.iloc[profit_row_idx[0], col_idx] = gross_profit if gross_profit != 0 else None
        
    margin_row_idx = df[df[0] == '毛利率'].index
    if not margin_row_idx.empty:
        df.iloc[margin_row_idx[0], col_idx] = gross_margin

def process_template_and_data(template_df, data_df, game_name, game_type, amount_column='递延后金额'):
    """处理模板和数据，返回填充后的DataFrame"""
    result_df = template_df.copy()
    
    # 获取是否国服标识
    game_data = data_df[data_df['四级游戏名称'] == game_name]
    is_mainland = game_data['是否国服'].iloc[0] == 1 if not game_data.empty else False
    
    # 遍历每一行
    for idx in range(len(template_df)):
        account_subject = template_df.iloc[idx, 0]  # 入账科目
        sub_category = template_df.iloc[idx, 1]     # 入账科目二级分类
        
        # 跳过空行和计算行（计算行稍后处理）
        if pd.isna(account_subject) or account_subject in ['变动成本', '税金', '毛利', '毛利率']:
            continue
            
        # 遍历每个数据列（从第2列开始）
        for col_idx in range(1, len(template_df.columns)):
            # 获取列标识（第1行）和筛选值（第2行）
            col_type = template_df.iloc[0, col_idx]  # 财年或月份
            filter_value = template_df.iloc[1, col_idx]  # 筛选值
            
            if pd.isna(filter_value):
                continue
            
            # 根据列类型进行不同的处理
            if pd.notna(col_type) and '财年' in str(col_type):  # 财年列
                mask = (data_df['四级游戏名称'] == game_name) & \
                       (data_df['财年'] == filter_value)
                
                if pd.notna(account_subject):
                    mask &= (data_df['入账科目'] == account_subject)
                    
                if pd.notna(sub_category):
                    mask &= (data_df['入账科目二级分类'] == sub_category)
                
                # 计算整个财年的总和
                filtered_data = data_df[mask]
                total = filtered_data[amount_column].sum() if not filtered_data.empty else 0
                result_df.iloc[idx, col_idx] = total if total != 0 else None
            
            elif pd.notna(col_type) and '月份' in str(col_type):  # 月份列
                # 将Excel序列号转换为年月格式
                date = convert_excel_date(filter_value)
                if date is None:
                    continue
                month_str = get_month_str(date)
                
                # 获取该列对应的财年
                fiscal_year = None
                for prev_col in range(col_idx-1, 0, -1):
                    if pd.notna(template_df.iloc[0, prev_col]) and '财年' in str(template_df.iloc[0, prev_col]):
                        fiscal_year = template_df.iloc[1, prev_col]
                        break
                if fiscal_year is None:
                    for next_col in range(col_idx+1, len(template_df.columns)):
                        if pd.notna(template_df.iloc[0, next_col]) and '财年' in str(template_df.iloc[0, next_col]):
                            fiscal_year = template_df.iloc[1, next_col]
                            break
                
                if fiscal_year is None:
                    print(f"警告: 列 {col_idx+1} ({month_str}) 找不到对应的财年")
                    continue
                
                mask = (data_df['四级游戏名称'] == game_name) & \
                       (data_df['月份'].dt.strftime('%Y年%m月') == month_str) & \
                       (data_df['财年'] == fiscal_year)
                
                if pd.notna(account_subject):
                    mask &= (data_df['入账科目'] == account_subject)
                    
                if pd.notna(sub_category):
                    mask &= (data_df['入账科目二级分类'] == sub_category)
                
                # 计算符合条件的数据总和
                filtered_data = data_df[mask]
                total = filtered_data[amount_column].sum() if not filtered_data.empty else 0
                result_df.iloc[idx, col_idx] = total if total != 0 else None
            
            # 在每列数据填充完成后计算派生值
            calculate_column_derived_values(result_df, col_idx, is_mainland)
    
    # 写入游戏名称
    result_df.iloc[1, 0] = game_name
    
    return result_df

def process_current_month_data(template_df, data_df, game_name, game_type, current_month_str, amount_column='递延后金额'):
    """处理当月数据，返回填充后的DataFrame"""
    result_df = template_df.copy()
    
    # 获取是否国服标识
    game_data = data_df[data_df['四级游戏名称'] == game_name]
    is_mainland = game_data['是否国服'].iloc[0] == 1 if not game_data.empty else False
    
    # 遍历每一行
    for idx in range(len(template_df)):
        account_subject = template_df.iloc[idx, 0]  # 入账科目
        sub_category = template_df.iloc[idx, 1]     # 入账科目二级分类
        
        # 跳过空行和计算行（计算行稍后处理）
        if pd.isna(account_subject) or account_subject in ['变动成本', '税金', '毛利', '毛利率']:
            continue
            
        # 只处理当月数据列（从第2列开始）
        for col_idx in range(1, len(template_df.columns)):
            # 获取列标识（第1行）和筛选值（第2行）
            col_type = template_df.iloc[0, col_idx]  # 财年或月份
            filter_value = template_df.iloc[1, col_idx]  # 筛选值
            
            # 我们只关心当月的数据列
            if pd.notna(col_type) and '月份' in str(col_type):
                # 将Excel序列号转换为年月格式
                date = convert_excel_date(filter_value)
                if date is None:
                    continue
                month_str = get_month_str(date)
                
                # 只处理与当前月份匹配的列
                if month_str == current_month_str:
                    # 获取该列对应的财年
                    fiscal_year = None
                    for prev_col in range(col_idx-1, 0, -1):
                        if pd.notna(template_df.iloc[0, prev_col]) and '财年' in str(template_df.iloc[0, prev_col]):
                            fiscal_year = template_df.iloc[1, prev_col]
                            break
                    if fiscal_year is None:
                        for next_col in range(col_idx+1, len(template_df.columns)):
                            if pd.notna(template_df.iloc[0, next_col]) and '财年' in str(template_df.iloc[0, next_col]):
                                fiscal_year = template_df.iloc[1, next_col]
                                break
                    
                    if fiscal_year is None:
                        print(f"警告: 列 {col_idx+1} ({month_str}) 找不到对应的财年")
                        continue
                    
                    # 构建筛选条件
                    mask = (data_df['四级游戏名称'] == game_name) & \
                           (data_df['月份'].dt.strftime('%Y年%m月') == current_month_str) & \
                           (data_df['财年'] == fiscal_year)
                    
                    if pd.notna(account_subject):
                        mask &= (data_df['入账科目'] == account_subject)
                        
                    if pd.notna(sub_category):
                        mask &= (data_df['入账科目二级分类'] == sub_category)
                    
                    # 计算符合条件的数据总和
                    filtered_data = data_df[mask]
                    total = filtered_data[amount_column].sum() if not filtered_data.empty else 0
                    result_df.iloc[idx, col_idx] = total if total != 0 else None
                    
                    # 计算派生值
                    calculate_column_derived_values(result_df, col_idx, is_mainland)
    
    # 写入游戏名称
    result_df.iloc[1, 0] = game_name
    
    return result_df

def copy_cell_format(source_cell, target_cell):
    """复制单元格格式"""
    if source_cell.has_style:
        # 复制字体
        target_cell._style = source_cell._style

def find_fiscal_year_column_index(template_df, fiscal_year_label='FY26'):
    """在模板DataFrame中查找指定财年(FYxx)所在的列索引（基于第1、2行的标识）"""
    for col_idx in range(1, len(template_df.columns)):
        col_type = template_df.iloc[0, col_idx]
        fy_value = template_df.iloc[1, col_idx]
        if pd.notna(col_type) and '财年' in str(col_type) and fy_value == fiscal_year_label:
            return col_idx
    return None

def build_summary_aggregator():
    """构造用于聚合的嵌套dict: {top_game: {(subject, sub): sum}}"""
    return {}

def add_to_summary(summary_dict, top_game_name, template_df, fy_col_idx, skip_ratio_rows=True):
    """将单个sheet的FY列数据累加到汇总结构中。
    - summary_dict: {top_game: {(A,B): value_sum}}
    - template_df: 当前游戏对应的模板填充结果(result_df)
    - fy_col_idx: 财年列索引
    - skip_ratio_rows: 是否跳过'毛利率'行
    """
    if fy_col_idx is None:
        return
    if top_game_name not in summary_dict:
        summary_dict[top_game_name] = {}
    bucket = summary_dict[top_game_name]

    for row_idx in range(len(template_df)):
        subject = template_df.iloc[row_idx, 0]
        sub_category = template_df.iloc[row_idx, 1]

        # 归一化空的二级分类：将NaN或空字符串/仅空白转换为None，确保与'汇总'sheet中的空单元格键一致
        if pd.isna(sub_category) or (isinstance(sub_category, str) and sub_category.strip() == ''):
            sub_category = None
        # 保护：若subject为空字符串，也按空处理
        if isinstance(subject, str) and subject.strip() == '':
            subject = None

        # 检查subject是否为NaN
        if subject is None or pd.isna(subject):
            continue
        if skip_ratio_rows and subject == '毛利率':
            continue

        raw_value = template_df.iloc[row_idx, fy_col_idx] if fy_col_idx < len(template_df.columns) else None
        # 安全数值转换，无法转换则跳过
        try:
            value = pd.to_numeric(raw_value)
        except Exception:
            value = pd.to_numeric(raw_value, errors='coerce')
        if not pd.isna(value):
            key = (subject, sub_category)
            bucket[key] = bucket.get(key, 0) + float(value)

def write_summary_sheet(workbook, summary_dict, sheet_name='汇总'):
    """将聚合结果写入工作簿中的'汇总'sheet，复用模板中的'汇总'版式与AB列。"""
    # 优先使用当前工作簿内的'汇总'作为模板
    if sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
    else:
        # 兜底：若不存在，则新建一个空的'汇总'并参考'代理'样式
        style_sheet_name = '代理' if '代理' in workbook.sheetnames else workbook.sheetnames[0]
        sheet = workbook.create_sheet(title=sheet_name)
        # 基础表头
        sheet['A1'] = '入账科目'
        sheet['B1'] = '入账科目二级分类'

    # 收集AB列作为行模板（从第3行开始，第二行用于放置二级游戏名称表头）
    ab_rows = []
    max_row = sheet.max_row
    for excel_row in range(3, max_row + 1):
        subject = sheet[f'A{excel_row}'].value
        sub_category = sheet[f'B{excel_row}'].value
        ab_rows.append((subject, sub_category))

    # 列宽参考（C列作为数据列宽参照）
    try:
        c_width = sheet.column_dimensions.get('C').width if sheet.column_dimensions.get('C') else None
        a_width = sheet.column_dimensions.get('A').width if sheet.column_dimensions.get('A') else None
        b_width = sheet.column_dimensions.get('B').width if sheet.column_dimensions.get('B') else None
    except Exception:
        c_width = None
        a_width = None
        b_width = None

    # 生成所有游戏列（按名称排序）
    top_games = sorted(summary_dict.keys())

    # 在清理列前，缓存整列 C 的样式（表头与每一行的数据样式）
    header_style_source = None
    column_c_style_by_row = {}
    last_data_style_row = None
    try:
        # 缓存表头样式
        header_style_source = sheet['C2']
        # 缓存数据行样式（逐行）
        for r in range(3, max_row + 1):
            column_c_style_by_row[r] = sheet[f'C{r}']
            last_data_style_row = r
        # 若没有数据行，则数据样式退化到C2
        if last_data_style_row is None:
            last_data_style_row = 2
            column_c_style_by_row[2] = sheet['C2']
    except Exception:
        header_style_source = None
        column_c_style_by_row = {}
        last_data_style_row = None

    # 清理原有游戏列：如果原来有多余列，先删除C列之后的所有列，再重新写入
    try:
        existing_cols = sheet.max_column
        if existing_cols > 2:
            sheet.delete_cols(3, existing_cols - 2)
    except Exception:
        pass

    # 写表头：第2行为各二级游戏名称（从C列开始），最后追加"合计"列
    for offset, top_game in enumerate(top_games):
        col_idx = 3 + offset
        cell = sheet.cell(row=2, column=col_idx)
        cell.value = top_game
        # 复制样式：参考缓存的 C2
        try:
            if header_style_source is not None:
                copy_cell_format(header_style_source, cell)
        except Exception:
            pass

    # 合计列
    total_col_idx = 3 + len(top_games)
    total_header_cell = sheet.cell(row=2, column=total_col_idx)
    total_header_cell.value = '合计'
    try:
        if header_style_source is not None:
            copy_cell_format(header_style_source, total_header_cell)
    except Exception:
        pass

    # 写数据行：保持AB不动，从第3行开始写各游戏值，最后一列写合计
    for row_offset, (subject, sub_category) in enumerate(ab_rows):
        excel_row = 3 + row_offset
        # 为每个游戏写值
        row_total = 0
        any_value = False
        is_ratio_row = (subject == '毛利率')
        # 用于毛利率合计 = 毛利合计 / 流水合计
        total_gross = 0
        total_turnover = 0
        for offset, top_game in enumerate(top_games):
            col_idx = 3 + offset
            cell = sheet.cell(row=excel_row, column=col_idx)
            if not is_ratio_row:
                value = summary_dict.get(top_game, {}).get((subject, sub_category))
            else:
                gross = summary_dict.get(top_game, {}).get(('毛利', sub_category))
                turnover = summary_dict.get(top_game, {}).get(('流水', sub_category))
                try:
                    value = (gross / turnover) if (gross is not None and turnover not in (None, 0)) else None
                except Exception:
                    value = None
            # 值与样式
            cell.value = None if value in (None, 0) else value
            try:
                # 使用与当前行号对应的C列样式；若不存在则回退到最后一行的数据样式
                style_src_row = excel_row if excel_row in column_c_style_by_row else last_data_style_row
                if style_src_row is not None and style_src_row in column_c_style_by_row:
                    copy_cell_format(column_c_style_by_row[style_src_row], cell)
            except Exception:
                pass
            if value not in (None, 0):
                any_value = True
                try:
                    if not is_ratio_row:
                        row_total += float(value)
                    else:
                        # 为合计毛利率准备分子分母
                        if summary_dict.get(top_game, {}) is not None:
                            g = summary_dict.get(top_game, {}).get(('毛利', sub_category))
                            t = summary_dict.get(top_game, {}).get(('流水', sub_category))
                            if g not in (None, 0):
                                try:
                                    total_gross += float(g)
                                except Exception:
                                    pass
                            if t not in (None, 0):
                                try:
                                    total_turnover += float(t)
                                except Exception:
                                    pass
                except Exception:
                    pass
        # 合计列写入
        total_cell = sheet.cell(row=excel_row, column=total_col_idx)
        if not is_ratio_row:
            total_cell.value = None if not any_value else row_total
        else:
            try:
                total_cell.value = (total_gross / total_turnover) if total_turnover not in (None, 0) else None
            except Exception:
                total_cell.value = None
        try:
            style_src_row = excel_row if excel_row in column_c_style_by_row else last_data_style_row
            if style_src_row is not None and style_src_row in column_c_style_by_row:
                copy_cell_format(column_c_style_by_row[style_src_row], total_cell)
        except Exception:
            pass

    # 设置列宽
    try:
        if a_width:
            sheet.column_dimensions['A'].width = a_width
        if b_width:
            sheet.column_dimensions['B'].width = b_width
        if c_width:
            # 为所有数据列（含合计）设置C宽度
            for col_idx in range(3, total_col_idx + 1):
                sheet.column_dimensions[get_column_letter(col_idx)].width = c_width
    except Exception:
        pass

def write_current_month_sheet(workbook, game_data, data_df, template_self_dev, template_agency):
    """生成当月sheet，命名为'xxxx年x月'格式"""
    # 获取当前月份
    current_date = datetime.now()
    current_month_str = current_date.strftime('%Y年%m月')
    
    # 如果sheet已存在，先删除
    if current_month_str in workbook.sheetnames:
        del workbook[current_month_str]
    
    # 创建新的当月sheet（基于自研模板）
    template_name = '自研' if '自研' in workbook.sheetnames else workbook.sheetnames[0]
    current_month_sheet = workbook.create_sheet(title=current_month_str)
    
    # 复制模板格式
    template_sheet = workbook[template_name]
    for row in template_sheet.iter_rows():
        for cell in row:
            new_cell = current_month_sheet.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell._style = copy(cell._style)
    
    # 处理每个游戏的数据
    for _, game_row in game_data.iterrows():
        game_name = str(game_row['四级游戏名称'])  # 转换为字符串
        game_type = str(game_row['游戏类型'])  # 转换为字符串
        
        # 选择对应的模板
        template_df = template_self_dev if game_type == '自研' else template_agency
        
        # 处理当月数据 - 使用专门的函数处理当月数据
        result_df = process_current_month_data(template_df, data_df, game_name, game_type, current_month_str, '递延后金额')
        
        # 如果游戏sheet不存在，创建它
        if game_name not in workbook.sheetnames:
            game_sheet = workbook.create_sheet(title=game_name)
            # 复制模板格式
            for row in template_sheet.iter_rows():
                for cell in row:
                    new_cell = game_sheet.cell(row=cell.row, column=cell.column, value=cell.value)
                    if cell.has_style:
                        new_cell._style = copy(cell._style)
        else:
            game_sheet = workbook[game_name]
        
        # 复制当月数据到游戏sheet
        for row_idx in range(len(result_df)):
            for col_idx in range(len(result_df.columns)):
                # 获取Excel的列字母
                col_letter = get_column_letter(col_idx + 1)
                
                # 查找当月列
                template_col_type = template_df.iloc[0, col_idx] if col_idx < len(template_df.columns) else None
                template_filter_value = template_df.iloc[1, col_idx] if col_idx < len(template_df.columns) else None
                
                # 检查是否为当月列
                if (template_col_type is not None and pd.notna(template_col_type) and 
                    '月份' in str(template_col_type) and 
                    template_filter_value is not None and pd.notna(template_filter_value)):
                    # 将Excel序列号转换为年月格式
                    date_obj = convert_excel_date(template_filter_value)
                    if date_obj is not None and date_obj.strftime('%Y年%m月') == current_month_str:
                        # 获取值并写入
                        value = result_df.iloc[row_idx, col_idx] if col_idx < len(result_df.columns) else None
                        if value is not None and not pd.isna(value):
                            try:
                                game_sheet[f'{col_letter}{row_idx+1}'].value = float(value)
                            except (ValueError, TypeError):
                                # 如果转换失败，保持原值
                                game_sheet[f'{col_letter}{row_idx+1}'].value = value

def main():
    # 输入输出路径配置
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    
    # 输入文件路径
    template_file = os.path.join(base_dir, '输入', '报表模板','预测月报.xlsx')
    data_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '递延', '月度预测-递延-第六步-当年数据.parquet')
    
    # 输出文件路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '处理樱琪格式')
    output_file_deferred = os.path.join(output_dir, '樱琪格式-第一步-递延后展示报表.xlsx')
    output_file_total = os.path.join(output_dir, '樱琪格式-第一步-递延前展示报表.xlsx')
    
    try:
        # 检查输入文件是否存在
        if not os.path.exists(template_file):
            raise FileNotFoundError(f'模板文件不存在: {template_file}')
        if not os.path.exists(data_file):
            raise FileNotFoundError(f'数据文件不存在: {data_file}')
        
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
        
        print("正在读取数据文件...")
        data_df = pd.read_parquet(data_file)
        data_df['月份'] = pd.to_datetime(data_df['月份'])
        
        print("正在读取模板文件...")
        # 读取不同类型的模板
        template_self_dev = pd.read_excel(template_file, sheet_name='自研', header=None)
        template_agency = pd.read_excel(template_file, sheet_name='代理', header=None)
        
        # 获取所有游戏名称并按字母降序排序
        game_data_grouped = data_df.groupby('四级游戏名称').agg({
            '游戏类型': 'first'
        })
        # 确保game_data_grouped不是None
        if game_data_grouped is not None:
            game_data = game_data_grouped.reset_index()
        else:
            game_data = pd.DataFrame(columns=['四级游戏名称', '游戏类型'])
        game_data = game_data.sort_values('四级游戏名称', ascending=False)
        
        print(f"开始处理 {len(game_data)} 个游戏的数据...")
        
        # 处理递延后金额报表
        shutil.copy2(template_file, output_file_deferred)
        workbook_deferred = load_workbook(output_file_deferred)
        
        # 处理和金额报表
        shutil.copy2(template_file, output_file_total)
        workbook_total = load_workbook(output_file_total)
        
        # 记录列宽和财年列公式
        def get_template_info(sheet):
            column_dimensions = {}
            fiscal_year_formulas = {}
            for key, value in sheet.column_dimensions.items():
                column_dimensions[key] = value.width
            for row in range(1, sheet.max_row + 1):
                cell = sheet[f'B{row}']
                if cell.value is not None and isinstance(cell.value, str) and cell.value.startswith('='):
                    fiscal_year_formulas[row] = cell.value
            return column_dimensions, fiscal_year_formulas
        
        # 获取自研和代理模板的信息
        template_self_dev_info = get_template_info(workbook_deferred['自研'])
        template_agency_info = get_template_info(workbook_deferred['代理'])
        
        # 处理每个游戏
        for _, game_row in game_data.iterrows():
            game_name = str(game_row['四级游戏名称'])  # 转换为字符串
            game_type = str(game_row['游戏类型'])  # 转换为字符串
            print(f"处理游戏: {game_name} (类型: {game_type})")
            
            # 选择对应的模板
            if game_type == '自研':
                template_df = template_self_dev
                template_info = template_self_dev_info
            else:  # 代理
                template_df = template_agency
                template_info = template_agency_info
            
            # 处理递延后金额
            result_df = process_template_and_data(template_df, data_df, game_name, game_type, '递延后金额')
            
            # 创建新sheet在递延后金额报表中
            new_sheet_deferred = workbook_deferred.copy_worksheet(workbook_deferred['自研' if game_type == '自研' else '代理'])
            new_sheet_deferred.title = game_name
            
            # 处理和金额
            result_df_total = process_template_and_data(template_df, data_df, game_name, game_type, '金额')
            
            # 创建新sheet在和金额报表中
            new_sheet_total = workbook_total.copy_worksheet(workbook_total['自研' if game_type == '自研' else '代理'])
            new_sheet_total.title = game_name
            
            # 填充数据到两个报表
            for workbook, result in [(workbook_deferred, result_df), (workbook_total, result_df_total)]:
                sheet = workbook[game_name]
                column_dimensions, fiscal_year_formulas = template_info
                
                # 复制列宽
                for key, value in column_dimensions.items():
                    sheet.column_dimensions[key].width = value
                
                # 填充数据并复制格式
                for row_idx in range(len(result)):
                    for col_idx in range(len(result.columns)):
                        # 获取Excel的列字母
                        col_letter = get_column_letter(col_idx + 1)
                        # 获取源单元格和目标单元格
                        source_cell = workbook['自研' if game_type == '自研' else '代理'][f'{col_letter}{row_idx + 1}']
                        target_cell = sheet[f'{col_letter}{row_idx + 1}']
                        
                        # 如果是财年列且有公式，复制公式
                        if col_letter == 'B' and (row_idx + 1) in fiscal_year_formulas:
                            target_cell.value = fiscal_year_formulas[row_idx + 1]
                        else:
                            # 填充值
                            value = result.iloc[row_idx, col_idx]
                            target_cell.value = value if pd.notna(value) else None
                        
                        # 复制格式
                        copy_cell_format(source_cell, target_cell)

        # === 构建汇总（FY26） ===
        # 先定位FY26列索引（自研/代理模板可能不同）
        fy_col_self = find_fiscal_year_column_index(template_self_dev, 'FY26')
        fy_col_agency = find_fiscal_year_column_index(template_agency, 'FY26')

        # 构造两份汇总：递延后金额、和金额
        summary_deferred = build_summary_aggregator()
        summary_total = build_summary_aggregator()

        # 重新遍历游戏以累计FY26数
        for _, game_row in game_data.iterrows():
            game_name = str(game_row['四级游戏名称'])  # 转换为字符串
            game_type = str(game_row['游戏类型'])  # 转换为字符串

            # 跳过带 "-还原" 的sheet
            if isinstance(game_name, str) and '-还原' in game_name:
                continue

            # 二级游戏名称（若不存在则回退为当前游戏名）
            if '二级游戏名称' in data_df.columns:
                top_name_series = data_df.loc[data_df['四级游戏名称'] == game_name, '二级游戏名称']
                top_game_name = str(top_name_series.iloc[0]) if not top_name_series.empty else game_name
            else:
                top_game_name = game_name

            # 选择模板与FY列
            if game_type == '自研':
                base_template = template_self_dev
                fy_col_idx = fy_col_self
            else:
                base_template = template_agency
                fy_col_idx = fy_col_agency

            # 计算两类数据（递延后与和金额）的result以保证派生行正确
            tmp_deferred = process_template_and_data(base_template, data_df, game_name, game_type, '递延后金额')
            tmp_total = process_template_and_data(base_template, data_df, game_name, game_type, '金额')

            add_to_summary(summary_deferred, top_game_name, tmp_deferred, fy_col_idx, skip_ratio_rows=True)
            add_to_summary(summary_total, top_game_name, tmp_total, fy_col_idx, skip_ratio_rows=True)
        
        # 删除模板sheet
        for workbook in [workbook_deferred, workbook_total]:
            if '自研' in workbook.sheetnames:
                del workbook['自研']
            if '代理' in workbook.sheetnames:
                del workbook['代理']
        
        # 写入汇总sheet（复用模板中的'汇总'sheet，并追加"合计"列）
        write_summary_sheet(workbook_deferred, summary_deferred, sheet_name='汇总')
        write_summary_sheet(workbook_total, summary_total, sheet_name='汇总')
        
        # 生成当月sheet
        write_current_month_sheet(workbook_deferred, game_data, data_df, template_self_dev, template_agency)
        write_current_month_sheet(workbook_total, game_data, data_df, template_self_dev, template_agency)

        # 保存文件
        workbook_deferred.save(output_file_deferred)
        workbook_total.save(output_file_total)
        print(f'✅ 递延后金额报表已保存至: {output_file_deferred}')
        print(f'✅ 和金额报表已保存至: {output_file_total}')
        
    except Exception as e:
        print(f'数据处理过程中发生错误: {str(e)}')
        raise

if __name__ == "__main__":
    main()