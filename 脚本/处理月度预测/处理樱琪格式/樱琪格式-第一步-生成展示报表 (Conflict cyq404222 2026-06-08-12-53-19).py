import pandas as pd
import os
from datetime import datetime
import shutil
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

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
    cs_cost = df[(df[0] == '客服&信息费用') & (df[1].isna())].iloc[0, col_idx] if not df[(df[0] == '客服&信息费用') & (df[1].isna())].empty else 0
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
        # 调试信息：只在第一个数据列打印
        if col_idx == 2:
            print(f"  [税金计算] 是否国服: {is_mainland}, 收入: {revenue:.2f}, 成本总和: {total_for_tax - revenue:.2f}, total_for_tax: {total_for_tax:.2f}, tax: {tax:.2f}")
    else:
        tax = 0
        if col_idx == 2:
            print(f"  [税金计算] 是否国服: {is_mainland}, tax: 0 (非国服游戏)")
        
    # 2. 计算变动成本
    variable_cost = tax + channel_cost + ip_cost + market_cost + ops_cost + cs_cost + fee_cost + other_cost + cp_cost
    
    # 3. 计算毛利
    gross_profit = revenue + tax + channel_cost + ip_cost + market_cost + ops_cost + cs_cost + fee_cost + other_cost + cp_cost
    
    # 4. 计算毛利率
    gross_margin = gross_profit / turnover if turnover != 0 else None
    
    # 更新计算字段
    tax_row_idx = df[df[0] == '税金'].index
    if not tax_row_idx.empty:
        # 修改：即使税金为0也要显示，而不是None
        df.iloc[tax_row_idx[0], col_idx] = tax
        
    cost_row_idx = df[df[0] == '变动成本'].index
    if not cost_row_idx.empty:
        df.iloc[cost_row_idx[0], col_idx] = variable_cost if variable_cost != 0 else None
        
    profit_row_idx = df[df[0] == '毛利'].index
    if not profit_row_idx.empty:
        df.iloc[profit_row_idx[0], col_idx] = gross_profit if gross_profit != 0 else None
        
    margin_row_idx = df[df[0] == '毛利率'].index
    if not margin_row_idx.empty:
        df.iloc[margin_row_idx[0], col_idx] = gross_margin

def process_template_and_data(template_df, game_data, game_name, game_type, amount_column='递延后金额'):
    """处理模板和数据，返回填充后的DataFrame
    注意：game_data 已经是筛选后的该游戏数据，不是全量数据
    """
    result_df = template_df.copy()
    
    # 获取是否国服标识
    is_mainland = game_data['是否国服'].iloc[0] == '是' if not game_data.empty else False
    
    # 调试输出：针对森之国度
    if game_name == '森之国度':
        print(f"\n{'='*60}")
        print(f"开始处理游戏: {game_name}")
        print(f"游戏类型: {game_type}, 是否国内: {is_mainland}, 金额列: {amount_column}")
        print(f"该游戏数据行数: {len(game_data)}")
        print(f"模板列数: {len(template_df.columns)}")
        
        # 检查数据源中的财年
        if not game_data.empty:
            fiscal_years = game_data['财年'].unique()
            print(f"\n数据源中该游戏的财年: {sorted(fiscal_years)}")
            for fy in sorted(fiscal_years):
                fy_data = game_data[game_data['财年'] == fy]
                print(f"  {fy}: {len(fy_data)}条记录, 月份数: {fy_data['月份'].nunique()}")
                if fy == 'FY27':
                    print(f"  FY27月份列表: {sorted(fy_data['月份'].dt.strftime('%Y年%m月').unique())}")
                    print(f"  FY27总金额({amount_column}): {fy_data[amount_column].sum()}")
        else:
            print(f"警告：数据源中没有找到游戏 {game_name} 的数据！")
        
        # 检查模板中FY27相关列
        print(f"\n模板中的财年列：")
        for col_idx in range(len(template_df.columns)):
            col_type = template_df.iloc[0, col_idx]
            filter_value = template_df.iloc[1, col_idx]
            if pd.notna(col_type) and '财年' in str(col_type):
                print(f"  列{col_idx}: {col_type} = {filter_value}")
        
        print(f"{'='*60}\n")
    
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
                mask = (game_data['财年'] == filter_value)
                
                if pd.notna(account_subject):
                    mask &= (game_data['入账科目'] == account_subject)
                    
                if pd.notna(sub_category):
                    mask &= (game_data['入账科目二级分类'] == sub_category)
                
                # 计算整个财年的总和
                filtered_data = game_data[mask]
                total = filtered_data[amount_column].sum() if not filtered_data.empty else 0
                result_df.iloc[idx, col_idx] = total if total != 0 else None
            
            elif pd.notna(col_type) and '月份' in str(col_type):  # 月份列
                # 将Excel序列号转换为年月格式
                date = convert_excel_date(filter_value)
                if date is None:
                    continue
                month_str = get_month_str(date)
                
                # 获取该列对应的财年
                # 优先向后查找（因为模板结构是：月份列在前，财年汇总列在后）
                fiscal_year = None
                for next_col in range(col_idx+1, len(template_df.columns)):
                    if pd.notna(template_df.iloc[0, next_col]) and '财年' in str(template_df.iloc[0, next_col]):
                        fiscal_year = template_df.iloc[1, next_col]
                        break
                # 如果向后找不到，再向前查找
                if fiscal_year is None:
                    for prev_col in range(col_idx-1, 0, -1):
                        if pd.notna(template_df.iloc[0, prev_col]) and '财年' in str(template_df.iloc[0, prev_col]):
                            fiscal_year = template_df.iloc[1, prev_col]
                            break
                
                if fiscal_year is None:
                    print(f"警告: 列 {col_idx+1} ({month_str}) 找不到对应的财年")
                    continue
                
                mask = (game_data['月份'].dt.strftime('%Y年%m月') == month_str) & \
                       (game_data['财年'] == fiscal_year)
                
                # 调试输出：针对森之国度的FY27月份
                if game_name == '森之国度' and fiscal_year == 'FY27' and idx == 2:  # 只在第一个数据行输出
                    filtered_data_debug = game_data[mask]
                    print(f"  月份列{col_idx} ({month_str}, {fiscal_year}): 找到 {len(filtered_data_debug)} 条记录, 总金额={filtered_data_debug[amount_column].sum() if not filtered_data_debug.empty else 0}")
                
                if pd.notna(account_subject):
                    mask &= (game_data['入账科目'] == account_subject)
                    
                if pd.notna(sub_category):
                    mask &= (game_data['入账科目二级分类'] == sub_category)
                
                # 计算符合条件的数据总和
                filtered_data = game_data[mask]
                total = filtered_data[amount_column].sum() if not filtered_data.empty else 0
                result_df.iloc[idx, col_idx] = total if total != 0 else None
    
    # 在所有行数据填充完成后，对每一列计算派生值（税金、变动成本、毛利、毛利率）
    # 注意：跳过B列（col_idx=1），从第2列开始计算
    for col_idx in range(2, len(template_df.columns)):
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

def find_current_month_column_index(template_df):
    """在模板DataFrame中查找当前月份所在的列索引"""
    current_date = datetime.now()
    current_month_str = current_date.strftime('%Y年%m月')
    
    for col_idx in range(1, len(template_df.columns)):
        col_type = template_df.iloc[0, col_idx]
        month_value = template_df.iloc[1, col_idx]
        
        if pd.notna(col_type) and '月份' in str(col_type):
            date_obj = convert_excel_date(month_value)
            if date_obj and date_obj.strftime('%Y年%m月') == current_month_str:
                return col_idx
    return None

def build_summary_aggregator():
    """构造用于聚合的嵌套dict: {top_game: {(subject, sub): sum}}"""
    return {}

def add_to_summary(summary_dict, top_game_name, template_df, col_idx, skip_ratio_rows=True):
    """将单个sheet的指定列数据累加到汇总结构中"""
    if col_idx is None:
        return
    if top_game_name not in summary_dict:
        summary_dict[top_game_name] = {}
    bucket = summary_dict[top_game_name]

    for row_idx in range(len(template_df)):
        subject = template_df.iloc[row_idx, 0]
        sub_category = template_df.iloc[row_idx, 1]

        # 归一化空的二级分类
        if pd.isna(sub_category) or (isinstance(sub_category, str) and sub_category.strip() == ''):
            sub_category = None
        if isinstance(subject, str) and subject.strip() == '':
            subject = None

        if pd.isna(subject):
            continue
        if skip_ratio_rows and subject == '毛利率':
            continue

        raw_value = template_df.iloc[row_idx, col_idx] if col_idx < len(template_df.columns) else None
        try:
            value = pd.to_numeric(raw_value)
        except Exception:
            value = pd.to_numeric(raw_value, errors='coerce')
        
        # 对于税金、变动成本、毛利这些计算行，即使为0也要累加
        # 对于其他行，如果为None或NaN则跳过
        if pd.isna(value):
            if subject in ['税金', '变动成本', '毛利']:
                value = 0  # 计算行默认为0
            else:
                continue

        key = (subject, sub_category)
        bucket[key] = bucket.get(key, 0) + value

def write_summary_sheet(workbook, summary_dict, sheet_name='汇总'):
    """将聚合结果写入工作簿中的'汇总'sheet"""
    if sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
    else:
        # 找到模板sheet（优先使用代理，如果不存在则使用自研）
        style_sheet_name = '代理' if '代理' in workbook.sheetnames else ('自研' if '自研' in workbook.sheetnames else workbook.sheetnames[0])
        template_sheet = workbook[style_sheet_name]
        
        # 复制模板sheet的整个结构
        sheet = workbook.copy_worksheet(template_sheet)
        sheet.title = sheet_name

    # 收集AB列作为行模板（从第3行开始）
    ab_rows = []
    max_row = sheet.max_row
    for excel_row in range(3, max_row + 1):
        subject = sheet[f'A{excel_row}'].value
        sub_category = sheet[f'B{excel_row}'].value
        ab_rows.append((subject, sub_category))

    # 列宽参考
    try:
        c_width = sheet.column_dimensions.get('C').width if sheet.column_dimensions.get('C') else None
        a_width = sheet.column_dimensions.get('A').width if sheet.column_dimensions.get('A') else None
        b_width = sheet.column_dimensions.get('B').width if sheet.column_dimensions.get('B') else None
    except Exception:
        c_width = None
        a_width = None
        b_width = None

    # 缓存样式（在删除数据列之前保存样式）
    header_style_source = None
    column_c_style_by_row = {}
    last_data_style_row = None
    try:
        header_style_source = sheet['C2']
        for r in range(3, max_row + 1):
            column_c_style_by_row[r] = sheet[f'C{r}']
            last_data_style_row = r
        if last_data_style_row is None:
            last_data_style_row = 2
            column_c_style_by_row[2] = sheet['C2']
    except Exception:
        header_style_source = None
        column_c_style_by_row = {}
        last_data_style_row = None

    # 清理原有数据列（在缓存样式之后）
    try:
        existing_cols = sheet.max_column
        if existing_cols > 2:
            sheet.delete_cols(3, existing_cols - 2)
    except Exception:
        pass

    # 生成所有游戏列
    top_games = sorted(summary_dict.keys())

    # 写表头
    for offset, top_game in enumerate(top_games):
        col_idx = 3 + offset
        cell = sheet.cell(row=2, column=col_idx)
        cell.value = top_game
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

    # 写数据行
    for row_offset, (subject, sub_category) in enumerate(ab_rows):
        excel_row = 3 + row_offset
        row_total = 0
        any_value = False
        is_ratio_row = (subject == '毛利率')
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
            
            cell.value = None if value in (None, 0) else value
            try:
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
            for col_idx in range(3, total_col_idx + 1):
                sheet.column_dimensions[get_column_letter(col_idx)].width = c_width
    except Exception:
        pass

def write_current_month_summary_sheet(workbook, summary_dict, sheet_name):
    """将当月汇总数据写入工作簿中的当月sheet"""
    # 使用FY26汇总sheet作为模板，如果不存在则创建新sheet
    if 'FY26汇总' in workbook.sheetnames:
        if sheet_name in workbook.sheetnames:
            del workbook[sheet_name]
        sheet = workbook.copy_worksheet(workbook['FY26汇总'])
        sheet.title = sheet_name
    else:
        if sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
        else:
            # 找到模板sheet
            style_sheet_name = '代理' if '代理' in workbook.sheetnames else ('自研' if '自研' in workbook.sheetnames else workbook.sheetnames[0])
            template_sheet = workbook[style_sheet_name]
            
            # 复制模板sheet的整个结构
            sheet = workbook.copy_worksheet(template_sheet)
            sheet.title = sheet_name

    # 收集AB列作为行模板（从第3行开始）
    ab_rows = []
    max_row = sheet.max_row
    for excel_row in range(3, max_row + 1):
        subject = sheet[f'A{excel_row}'].value
        sub_category = sheet[f'B{excel_row}'].value
        ab_rows.append((subject, sub_category))

    # 列宽参考
    try:
        c_width = sheet.column_dimensions.get('C').width if sheet.column_dimensions.get('C') else None
        a_width = sheet.column_dimensions.get('A').width if sheet.column_dimensions.get('A') else None
        b_width = sheet.column_dimensions.get('B').width if sheet.column_dimensions.get('B') else None
    except Exception:
        c_width = None
        a_width = None
        b_width = None

    # 缓存样式
    header_style_source = None
    column_c_style_by_row = {}
    last_data_style_row = None
    try:
        header_style_source = sheet['C2']
        for r in range(3, max_row + 1):
            column_c_style_by_row[r] = sheet[f'C{r}']
            last_data_style_row = r
        if last_data_style_row is None:
            last_data_style_row = 2
            column_c_style_by_row[2] = sheet['C2']
    except Exception:
        header_style_source = None
        column_c_style_by_row = {}
        last_data_style_row = None

    # 清理原有数据列
    try:
        existing_cols = sheet.max_column
        if existing_cols > 2:
            sheet.delete_cols(3, existing_cols - 2)
    except Exception:
        pass

    # 生成所有游戏列
    top_games = sorted(summary_dict.keys())

    # 写表头
    for offset, top_game in enumerate(top_games):
        col_idx = 3 + offset
        cell = sheet.cell(row=2, column=col_idx)
        cell.value = top_game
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

    # 写数据行
    for row_offset, (subject, sub_category) in enumerate(ab_rows):
        excel_row = 3 + row_offset
        row_total = 0
        any_value = False
        is_ratio_row = (subject == '毛利率')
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
            
            cell.value = None if value in (None, 0) else value
            try:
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
            for col_idx in range(3, total_col_idx + 1):
                sheet.column_dimensions[get_column_letter(col_idx)].width = c_width
    except Exception:
        pass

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
        game_data = data_df.groupby('四级游戏名称').agg({
            '游戏类型': 'first'
        }).reset_index()
        game_data = game_data.sort_values('四级游戏名称', ascending=False)
        
        print(f"开始处理 {len(game_data)} 个游戏的数据...")
        
        # 预先对数据按游戏名称分组，提高性能
        print("正在预处理数据...")
        grouped_data = {}
        for game_name in data_df['四级游戏名称'].unique():
            grouped_data[game_name] = data_df[data_df['四级游戏名称'] == game_name].copy()
        print(f"数据预处理完成，共 {len(grouped_data)} 个游戏")
        
        # 处理递延后金额报表
        shutil.copy2(template_file, output_file_deferred)
        workbook_deferred = load_workbook(output_file_deferred)
        
        # 处理和金额报表
        shutil.copy2(template_file, output_file_total)
        workbook_total = load_workbook(output_file_total)
        
        # 获取当前月份字符串
        current_date = datetime.now()
        current_month_str = current_date.strftime('%Y年%m月')
        print(f"当前月份: {current_month_str}")
        
        # 查找当前月份在模板中的列索引
        current_month_col_self = find_current_month_column_index(template_self_dev)
        current_month_col_agency = find_current_month_column_index(template_agency)
        
        # 构造财年汇总和当月汇总聚合器
        fy26_summary_deferred = build_summary_aggregator()
        fy26_summary_total = build_summary_aggregator()
        fy27_summary_deferred = build_summary_aggregator()
        fy27_summary_total = build_summary_aggregator()
        fy28_summary_deferred = build_summary_aggregator()
        fy28_summary_total = build_summary_aggregator()
        current_month_summary_deferred = build_summary_aggregator()
        current_month_summary_total = build_summary_aggregator()

        # 查找财年列索引
        fy26_col_self = find_fiscal_year_column_index(template_self_dev, 'FY26')
        fy26_col_agency = find_fiscal_year_column_index(template_agency, 'FY26')
        fy27_col_self = find_fiscal_year_column_index(template_self_dev, 'FY27')
        fy27_col_agency = find_fiscal_year_column_index(template_agency, 'FY27')
        fy28_col_self = find_fiscal_year_column_index(template_self_dev, 'FY28')
        fy28_col_agency = find_fiscal_year_column_index(template_agency, 'FY28')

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
        total_games = len(game_data)
        for game_idx, (_, game_row) in enumerate(game_data.iterrows(), 1):
            game_name = game_row['四级游戏名称']
            game_type = game_row['游戏类型']
            print(f"[{game_idx}/{total_games}] 处理游戏: {game_name} (类型: {game_type})")
            
            # 选择对应的模板
            if game_type == '自研':
                template_df = template_self_dev
                template_info = template_self_dev_info
                fy26_col_idx = fy26_col_self
                fy27_col_idx = fy27_col_self
                fy28_col_idx = fy28_col_self
                current_month_col_idx = current_month_col_self
            else:  # 代理
                template_df = template_agency
                template_info = template_agency_info
                fy26_col_idx = fy26_col_agency
                fy27_col_idx = fy27_col_agency
                fy28_col_idx = fy28_col_agency
                current_month_col_idx = current_month_col_agency
            
            # 获取该游戏的预处理数据
            current_game_data = grouped_data.get(game_name)
            if current_game_data is None or current_game_data.empty:
                print(f"  警告: 没有找到游戏 {game_name} 的数据，跳过")
                continue
            
            # 处理递延后金额
            result_df_deferred = process_template_and_data(template_df, current_game_data, game_name, game_type, '递延后金额')
            
            # 创建新sheet在递延后金额报表中
            new_sheet_deferred = workbook_deferred.copy_worksheet(workbook_deferred['自研' if game_type == '自研' else '代理'])
            new_sheet_deferred.title = game_name
            
            # 处理和金额
            result_df_total = process_template_and_data(template_df, current_game_data, game_name, game_type, '金额')
            
            # 创建新sheet在和金额报表中
            new_sheet_total = workbook_total.copy_worksheet(workbook_total['自研' if game_type == '自研' else '代理'])
            new_sheet_total.title = game_name
            
            # 填充数据到两个报表
            for workbook, result in [(workbook_deferred, result_df_deferred), (workbook_total, result_df_total)]:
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
                            # 填充值（包括前两行的列类型和筛选值）
                            value = result.iloc[row_idx, col_idx]
                            target_cell.value = value if pd.notna(value) else None
                        
                        # 复制格式
                        copy_cell_format(source_cell, target_cell)

            # 累加数据到汇总结构
            if '二级游戏名称' in data_df.columns:
                top_name_series = data_df.loc[data_df['四级游戏名称'] == game_name, '二级游戏名称']
                top_game_name = top_name_series.iloc[0] if not top_name_series.empty else game_name
            else:
                top_game_name = game_name

            # 跳过带"-还原"的sheet
            if isinstance(game_name, str) and '-还原' in game_name:
                continue

            # 累加FY26财年数据到汇总结构
            if fy26_col_idx is not None:
                add_to_summary(fy26_summary_deferred, top_game_name, result_df_deferred, fy26_col_idx, skip_ratio_rows=True)
                add_to_summary(fy26_summary_total, top_game_name, result_df_total, fy26_col_idx, skip_ratio_rows=True)

            # 累加FY27财年数据到汇总结构
            if fy27_col_idx is not None:
                add_to_summary(fy27_summary_deferred, top_game_name, result_df_deferred, fy27_col_idx, skip_ratio_rows=True)
                add_to_summary(fy27_summary_total, top_game_name, result_df_total, fy27_col_idx, skip_ratio_rows=True)

            # 累加FY28财年数据到汇总结构
            if fy28_col_idx is not None:
                add_to_summary(fy28_summary_deferred, top_game_name, result_df_deferred, fy28_col_idx, skip_ratio_rows=True)
                add_to_summary(fy28_summary_total, top_game_name, result_df_total, fy28_col_idx, skip_ratio_rows=True)

            # 累加当月数据到汇总结构
            if current_month_col_idx is not None:
                add_to_summary(current_month_summary_deferred, top_game_name, result_df_deferred, current_month_col_idx, skip_ratio_rows=True)
                add_to_summary(current_month_summary_total, top_game_name, result_df_total, current_month_col_idx, skip_ratio_rows=True)

        # 写入财年汇总sheet（在删除模板sheet之前）
        print("生成FY26财年汇总sheet")
        write_summary_sheet(workbook_deferred, fy26_summary_deferred, sheet_name='FY26汇总')
        write_summary_sheet(workbook_total, fy26_summary_total, sheet_name='FY26汇总')
        
        print("生成FY27财年汇总sheet")
        write_summary_sheet(workbook_deferred, fy27_summary_deferred, sheet_name='FY27汇总')
        write_summary_sheet(workbook_total, fy27_summary_total, sheet_name='FY27汇总')
        
        print("生成FY28财年汇总sheet")
        write_summary_sheet(workbook_deferred, fy28_summary_deferred, sheet_name='FY28汇总')
        write_summary_sheet(workbook_total, fy28_summary_total, sheet_name='FY28汇总')
        
        # 写入当月汇总sheet
        print(f"生成当月汇总sheet: {current_month_str}")
        write_current_month_summary_sheet(workbook_deferred, current_month_summary_deferred, current_month_str)
        write_current_month_summary_sheet(workbook_total, current_month_summary_total, current_month_str)
        
        # 删除模板sheet（在所有汇总sheet创建完成后）
        for workbook in [workbook_deferred, workbook_total]:
            if '自研' in workbook.sheetnames:
                del workbook['自研']
            if '代理' in workbook.sheetnames:
                del workbook['代理']
        
        # 保存文件
        workbook_deferred.save(output_file_deferred)
        workbook_total.save(output_file_total)
        print(f'✅ 递延后金额报表已保存至: {output_file_deferred}')
        print(f'✅ 和金额报表已保存至: {output_file_total}')
        print(f'✅ FY26财年汇总sheet "FY26汇总" 已生成')
        print(f'✅ FY27财年汇总sheet "FY27汇总" 已生成')
        print(f'✅ FY28财年汇总sheet "FY28汇总" 已生成')
        print(f'✅ 当月汇总sheet "{current_month_str}" 已生成')
        
    except Exception as e:
        print(f'数据处理过程中发生错误: {str(e)}')
        raise

if __name__ == "__main__":
    main()
