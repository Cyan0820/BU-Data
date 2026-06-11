import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pathlib import Path
from datetime import datetime
import sys
import os
from urllib.parse import unquote

def get_base_path():
    # 获取当前脚本的绝对路径
    script_path = os.path.abspath(sys.argv[0])
    # URL解码路径
    script_path = unquote(script_path)
    # 获取基础路径 (到 LX系统化 目录)
    base_path = os.path.dirname(os.path.dirname(os.path.dirname(script_path)))
    return base_path

def print_flush(message):
    print(message)
    sys.stdout.flush()

def load_template():
    base_path = get_base_path()
    template_path = os.path.join(base_path, '输入', '考核日报.xlsx')
    template_path = os.path.normpath(template_path)
    print_flush(f'尝试加载模板文件: {template_path}')
    
    if not os.path.exists(template_path):
        raise FileNotFoundError(f'模板文件不存在: {template_path}')
    try:
        wb = load_workbook(template_path)
        return wb
    except Exception as e:
        raise Exception(f'加载模板文件失败: {str(e)}')

def load_source_data():
    import duckdb
    base_path = get_base_path()
    duckdb_path = os.path.normpath(os.path.join(base_path, '输出中间数据', '展示报表数据源', '展示报表数据源-第六步-添加临时数据源.duckdb'))
    excel_path = os.path.normpath(os.path.join(base_path, '输出中间数据', '展示报表数据源', '展示报表数据源-第六步-添加临时数据源.xlsx'))
    print_flush(f'尝试加载数据源文件: {duckdb_path}')

    if os.path.exists(duckdb_path):
        try:
            con = duckdb.connect(duckdb_path, read_only=True)
            df = con.execute("SELECT * FROM data").df()
            con.close()
            return df
        except Exception as e:
            print_flush(f'DuckDB文件加载失败: {str(e)}，尝试Excel文件...')

    if os.path.exists(excel_path):
        try:
            return pd.read_excel(excel_path)
        except Exception as e:
            raise Exception(f'Excel文件加载失败: {str(e)}')

    raise FileNotFoundError(f'数据源文件不存在: {duckdb_path} 或 {excel_path}')

def get_time_filter(col_name, filter_value, df):
    # 根据模板列名和筛选值匹配数据
    if not col_name or pd.isna(filter_value):
        print_flush(f'    跳过筛选条件: 列名={col_name}, 值={filter_value}')
        return pd.Series([True] * len(df), index=df.index)
        
    if col_name not in df.columns:
        print_flush(f'警告: 列 {col_name} 不在数据源中')
        print_flush(f'可用的列: {df.columns.tolist()}')
        return pd.Series([True] * len(df), index=df.index)

    # 处理日期类型转换
    if '日期' in col_name or '月份' in col_name:
        try:
            if isinstance(filter_value, (int, float)):
                excel_epoch = pd.Timestamp('1899-12-30')
            else:
                filter_date = pd.to_datetime(filter_value)           
            if pd.api.types.is_datetime64_any_dtype(df[col_name]):
                df_date = df[col_name]
            else:
                df_date = pd.to_datetime(df[col_name])
            
            if '月份' in col_name:
                result = df_date.dt.strftime('%Y年%m月') == filter_date.strftime('%Y年%m月')
                return result
            else:
                result = df_date.dt.date == filter_date.date()
                return result
        except Exception as e:
            print_flush(f'日期转换失败: {e}')
            return pd.Series([True] * len(df), index=df.index)

    result = df[col_name].fillna('').astype(str) == str(filter_value)
    return result

def fill_sheet(ws, merged_df):
    print_flush(f'\n开始处理工作表: {ws.title}')
    
    # 打印模板信息
    print_flush('\n模板信息:')
    print_flush('第60行（列名）:')
    for col in range(2, ws.max_column + 1):
        value = ws.cell(60, col).value
        if value:
            print_flush(f'  列{col}: {value}')
    
    print_flush('\n第61行（筛选值1）:')
    for col in range(2, ws.max_column + 1):
        value = ws.cell(61, col).value
        if value:
            print_flush(f'  列{col}: {value}')
    
    print_flush('\n第62行（列名）:')
    for col in range(2, ws.max_column + 1):
        value = ws.cell(62, col).value
        if value:
            print_flush(f'  列{col}: {value}')
    
    print_flush('\n第63行（筛选值2）:')
    for col in range(2, ws.max_column + 1):
        value = ws.cell(63, col).value
        if value:
            print_flush(f'  列{col}: {value}')
    
    # 计算跳过的科目列表
    skip_subjects = [
        '渠道分成后收入', '税金', '市场投入', '市场投入%', '发行毛利', '毛利%',
        '活跃天数', 'DAU', '正式', '外包', '客服', '发行HC', 'HC天数', '项目利润',
        # 新增跳过的计算字段
        '发行人力（实际）', '绩效成本计提', 
        'CPA', '首日ROI 流水ROI', '回本周期', '研发人力（实际）',
        '研发绩效成本计提', '发行绩效成本计提', 
    ]
    
    # 遍历每一列
    processed_columns = set()  # 用于记录处理过的列
    e_col_debugged = False
    def is_column_hidden(ws, col_idx):
        col_letter = get_column_letter(col_idx)
        cd = ws.column_dimensions.get(col_letter)
        if cd is None:
            return False
        # 显式隐藏
        if getattr(cd, 'hidden', False):
            return True
        # 分组折叠（部分模板通过分组而非hidden来“隐藏”）
        outline_level = getattr(cd, 'outlineLevel', getattr(cd, 'outline_level', 0)) or 0
        collapsed = getattr(cd, 'collapsed', False)
        if outline_level > 0 and collapsed:
            return True
        return False

    for col_idx in range(3, ws.max_column + 1):
        # 只处理第60行不为空的列
        if ws.cell(60, col_idx).value is None:
            continue
        # 新增：跳过隐藏/分组折叠列
        if is_column_hidden(ws, col_idx):
            print_flush(f'跳过隐藏列（含分组折叠）: 列{col_idx}')
            continue
            
        # 获取列名和筛选值
        col_name = ws.cell(60, col_idx).value
        filter_value1 = ws.cell(61, col_idx).value
        filter_value2 = ws.cell(62, col_idx).value
        filter_value3 = ws.cell(63, col_idx).value
        
        # 调试第七列
        if col_idx == 7:
            print_flush(f'第七列调试信息:')
            print_flush(f'  第60行值: {col_name}')
            print_flush(f'  第61行值: {filter_value1}')
            print_flush(f'  第62行值: {filter_value2}')
            print_flush(f'  第63行值: {filter_value3}')
            print_flush(f'  第60行是否为空: {col_name is None}')
            print_flush(f'  是否会被处理: {col_name is not None}')
            print_flush(f'  列索引: {col_idx}')
            print_flush(f'  当前processed_columns: {sorted(processed_columns)}')

        # E列调试输出
        if col_idx == 5 and not e_col_debugged:
            print_flush(f'E列（第5列）筛选条件:')
            print_flush(f'  第60行（列名）: {col_name}')
            print_flush(f'  第61行（筛选值1）: {filter_value1}')
            print_flush(f'  第62行（列名）: {filter_value2}')
            print_flush(f'  第63行（筛选值2）: {filter_value3}')
            print_flush(f'  数据源字段: {list(merged_df.columns)}')
            if col_name in merged_df.columns and filter_value1 is not None:
                cnt1 = merged_df[merged_df[col_name]==filter_value1].shape[0]
                print_flush(f'  数据源中 {col_name}={filter_value1} 的数量: {cnt1}')
            if filter_value2 in merged_df.columns and filter_value3 is not None:
                cnt2 = merged_df[merged_df[filter_value2]==filter_value3].shape[0]
                print_flush(f'  数据源中 {filter_value2}={filter_value3} 的数量: {cnt2}')
            if (col_name in merged_df.columns and filter_value2 in merged_df.columns and 
                filter_value1 is not None and filter_value3 is not None):
                both = merged_df[(merged_df[col_name]==filter_value1) & (merged_df[filter_value2]==filter_value3)].shape[0]
                print_flush(f'  同时满足两个条件的数量: {both}')
            e_col_debugged = True
        
        # 构建基础筛选条件
        filter_cond1 = get_time_filter(col_name, filter_value1, merged_df)
        filter_cond2 = get_time_filter(filter_value2, filter_value3, merged_df)
        
        # 从第5行开始处理考核科目
        for row_idx in range(5, ws.max_row + 1):
            subject = ws.cell(row_idx, 2).value  # 使用第二列作为考核科目
            if not subject:  # 空值检查
                continue

            # 如果是汇总值，需要根据游戏判断币种
            if subject and subject.strip() == '汇总值':
                game_name = filter_value1  # 使用第61行的游戏名称
                # 用第60行的列名直接查，与数据匹配逻辑保持一致
                if col_name and col_name in merged_df.columns:
                    match = merged_df[merged_df[col_name] == game_name]
                else:
                    match = pd.DataFrame()
                is_domestic = match['是否国服'].iloc[0] if not match.empty else None
                # 币种条件
                if is_domestic == '是':
                    currency_cond = merged_df['币种'] == '人民币'
                else:
                    currency_cond = merged_df['币种'] == '美元'
                # 组合所有筛选条件
                subject_cond = merged_df['考核科目'] == subject
                filtered = merged_df[filter_cond1 & filter_cond2 & subject_cond & currency_cond]
                value = filtered['数值'].sum() if not filtered.empty else None
                old_value = ws.cell(row_idx, col_idx).value
                ws.cell(row_idx, col_idx).value = value
                # 只要处理了数据，就添加到processed_columns中，不管值是否变化
                processed_columns.add(col_idx)
                if col_idx == 7:
                    if value != old_value:
                        print_flush(f"*** 第七列汇总值已添加到processed_columns（数据有变化）***")
                        print_flush(f"  新值: {value}")
                        print_flush(f"  旧值: {old_value}")
                    else:
                        print_flush(f"*** 第七列汇总值已添加到processed_columns（数据无变化）***")
                        print_flush(f"  新值: {value}")
                        print_flush(f"  旧值: {old_value}")
                        print_flush(f"  是否相等: {value == old_value}")
                continue

            # 如果不是计算行，则从数据源获取数据
            if str(subject).strip() not in skip_subjects:
                # 使用考核科目进行匹配
                subject_cond = merged_df['考核科目'] == subject
                
                # 组合所有筛选条件
                filtered = merged_df[filter_cond1 & filter_cond2 & subject_cond]
                
                value = filtered['数值'].sum() if not filtered.empty else None
                old_value = ws.cell(row_idx, col_idx).value
                ws.cell(row_idx, col_idx).value = value
            
                # 只要处理了数据，就添加到processed_columns中，不管值是否变化
                processed_columns.add(col_idx)  # 记录处理过的列
                if col_idx == 7:
                    if value != old_value:
                        print_flush(f"*** 第七列已添加到processed_columns（数据有变化）***")
                        print_flush(f"  新值: {value}")
                        print_flush(f"  旧值: {old_value}")
                    else:
                        print_flush(f"*** 第七列已添加到processed_columns（数据无变化）***")
                        print_flush(f"  新值: {value}")
                        print_flush(f"  旧值: {old_value}")
                        print_flush(f"  是否相等: {value == old_value}")
            # 如果是活跃账号科目，统计不同日期数量
            if '活跃账号' in str(subject):
                day_count = filtered['日期'].nunique() if not filtered.empty else 0
                day_count = int(day_count) if pd.notnull(day_count) else 0
                for r in range(5, ws.max_row + 1):
                    if str(ws.cell(r, 2).value).strip() == '活跃天数':  # 使用第二列检查
                        old_value = ws.cell(r, col_idx).value
                        ws.cell(r, col_idx).value = day_count
                        ws.cell(r, col_idx).data_type = 'n'
                        if day_count != old_value:
                            pass
                        break
            # 处理正式HC科目（新增日期统计）
            if '正式HC' in str(subject):
                day_count_hc = filtered['日期'].nunique() if not filtered.empty else 0
                day_count_hc = int(day_count_hc) if pd.notnull(day_count_hc) else 0
                for r in range(5, ws.max_row + 1):
                    if str(ws.cell(r, 2).value).strip() == 'HC天数':  # 使用第二列检查
                        old_value = ws.cell(r, col_idx).value
                        ws.cell(r, col_idx).value = day_count_hc
                        ws.cell(r, col_idx).data_type = 'n'
                        if day_count_hc != old_value:
                            pass
                        break

    # 处理基础计算字段
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 2).value  # 使用第二列
        if not subject:
            continue
    
        # 发行人力（实际）
        if subject == '发行人力（实际）':
            hc_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '发行人力':
                    hc_row = r
                    break
            if hc_row:
                for col_idx in processed_columns:  # 只处理之前处理过的列
                    try:
                        hc_value = ws.cell(hc_row, col_idx).value
                        hc_value = float(hc_value) if hc_value is not None else 0
                        ws.cell(row_idx, col_idx).value = hc_value
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 研发人力（实际）
        elif subject == '研发人力（实际）':
            hc_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '研发成本':
                    hc_row = r
                    break
            if hc_row:
                for col_idx in processed_columns:  # 只处理之前处理过的列
                    try:
                        hc_value = ws.cell(hc_row, col_idx).value
                        hc_value = float(hc_value) if hc_value is not None else 0
                        ws.cell(row_idx, col_idx).value = hc_value
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # DAU计算
        if subject == 'DAU':
            active_account_row = None
            day_count_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '活跃账号':
                    active_account_row = r
                if ws.cell(r, 2).value == '活跃天数':
                    day_count_row = r
            
            if active_account_row and day_count_row:
                for col_idx in processed_columns:
                    try:
                        active_value = ws.cell(active_account_row, col_idx).value
                        day_value = ws.cell(day_count_row, col_idx).value
                        
                        # 转换为浮点数
                        active_value = float(active_value) if active_value is not None else 0
                        day_value = float(day_value) if day_value is not None else 0
                        
                        if day_value == 0:
                            ws.cell(row_idx, col_idx).value = None
                        else:
                            result = active_value / day_value
                            ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 正式
        elif subject == '正式':
            hc_row = None
            hc_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '正式HC':
                    hc_row = r
                if ws.cell(r, 2).value == 'HC天数':
                    hc_days_row = r
            
            if hc_row and hc_days_row:
                for col_idx in processed_columns:
                    try:
                        hc_value = ws.cell(hc_row, col_idx).value
                        hc_days = ws.cell(hc_days_row, col_idx).value
                        
                        # 转换为浮点数
                        hc_value = float(hc_value) if hc_value is not None else 0
                        hc_days = float(hc_days) if hc_days is not None else 0
                        
                        if hc_days == 0:
                            ws.cell(row_idx, col_idx).value = None
                        else:
                            result = hc_value / hc_days
                            ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 外包
        elif subject == '外包':
            outsource_row = None
            outsource_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '外包HC':
                    outsource_row = r
                if ws.cell(r, 2).value == 'HC天数':
                    outsource_days_row = r
            
            if outsource_row and outsource_days_row:
                for col_idx in processed_columns:
                    try:
                        outsource_value = ws.cell(outsource_row, col_idx).value
                        outsource_days = ws.cell(outsource_days_row, col_idx).value
                        
                        # 转换为浮点数
                        outsource_value = float(outsource_value) if outsource_value is not None else 0
                        outsource_days = float(outsource_days) if outsource_days is not None else 0
                        
                        if outsource_days == 0:
                            ws.cell(row_idx, col_idx).value = None
                        else:
                            result = outsource_value / outsource_days
                            ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 客服
        elif subject == '客服':
            service_row = None
            service_days_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '客服HC':
                    service_row = r
                if ws.cell(r, 2).value == 'HC天数':
                    service_days_row = r
            
            if service_row and service_days_row:
                for col_idx in processed_columns:
                    try:
                        service_value = ws.cell(service_row, col_idx).value
                        service_days = ws.cell(service_days_row, col_idx).value
                        
                        # 转换为浮点数
                        service_value = float(service_value) if service_value is not None else 0
                        service_days = float(service_days) if service_days is not None else 0
                        
                        if service_days == 0:
                            ws.cell(row_idx, col_idx).value = None
                        else:
                            result = service_value / service_days
                            ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 渠道分成后收入
        elif subject == '渠道分成后收入':
            income_row = None
            channel_cost_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '收入':
                    income_row = r
                if ws.cell(r, 2).value == '渠道成本':
                    channel_cost_row = r
            
            if income_row and channel_cost_row:
                for col_idx in processed_columns:
                    try:
                        income = ws.cell(income_row, col_idx).value
                        cost = ws.cell(channel_cost_row, col_idx).value
                        
                        # 转换为浮点数
                        income = float(income) if income is not None else 0
                        cost = float(cost) if cost is not None else 0
                        
                        result = income + cost
                        ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None
        
        # 市场投入
        elif subject == '市场投入':
            marketing_row = None
            buy_cost_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '营销费用':
                    marketing_row = r
                if ws.cell(r, 2).value == '买量成本':
                    buy_cost_row = r
            
            if marketing_row and buy_cost_row:
                for col_idx in processed_columns:
                    try:
                        marketing = ws.cell(marketing_row, col_idx).value
                        buy_cost = ws.cell(buy_cost_row, col_idx).value
                        
                        # 转换为浮点数
                        marketing = float(marketing) if marketing is not None else 0
                        buy_cost = float(buy_cost) if buy_cost is not None else 0
                        
                        result = marketing + buy_cost
                        ws.cell(row_idx, col_idx).value = result
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None
        
        # 市场投入%
        elif subject == '市场投入%':
            market_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '市场投入':
                    market_row = r
                if ws.cell(r, 2).value == '流水':
                    revenue_row = r
            
            if market_row and revenue_row:
                for col_idx in processed_columns:
                    try:
                        market = ws.cell(market_row, col_idx).value
                        revenue = ws.cell(revenue_row, col_idx).value
                        
                        # 转换为浮点数
                        market = float(market) if market is not None else 0
                        revenue = float(revenue) if revenue is not None else 0
                        
                        if revenue != 0:
                            result = market / revenue
                            ws.cell(row_idx, col_idx).value = result
                            ws.cell(row_idx, col_idx).number_format = '0%'
                        else:
                            ws.cell(row_idx, col_idx).value = 0
                            ws.cell(row_idx, col_idx).number_format = '0%'
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None
                        ws.cell(row_idx, col_idx).number_format = '0%'
        # 税金
        elif subject == '税金':
            for col_idx in processed_columns:
                # 用第60行的列名决定查哪个字段（可能是二级或三级游戏名称）
                name_col = ws.cell(60, col_idx).value  # e.g. '二级游戏名称' 或 '三级游戏名称'
                game_name = ws.cell(61, col_idx).value
                if name_col and name_col in merged_df.columns:
                    game_info = merged_df[merged_df[name_col] == game_name]
                else:
                    game_info = merged_df[merged_df['二级游戏名称'] == game_name]
                is_domestic = game_info['是否国服'].iloc[0] == '是' if not game_info.empty else False

                if is_domestic:  # 只有国服游戏才计算税金
                    # 需要计算税基的科目
                    rows_to_find = ['收入', '渠道成本', 'IP成本','运维成本', '客服&信息处理', 
                                   '手续费', '其他费用', '营销费用', '买量成本', 'CP成本']
                    row_dict = {}
                    # 查找所有需要的行
                    for r in range(5, ws.max_row + 1):
                        current_subject = ws.cell(r, 2).value
                        if current_subject in rows_to_find:
                            row_dict[current_subject] = r
                    # 如果找到所有需要的科目，进行计算
                    if len(row_dict) == len(rows_to_find):
                        try:
                            # 获取所有科目的值并计算税基
                            values = {item: float(ws.cell(row_dict[item], col_idx).value or 0) 
                                    for item in rows_to_find}
                            tax_base = sum(values.values())
                            tax_value = -tax_base * 0.0072  # 税金为税基的0.72%
                            ws.cell(row_idx, col_idx).value = tax_value
                        except (ValueError, TypeError):
                            ws.cell(row_idx, col_idx).value = None
                    else:
                        ws.cell(row_idx, col_idx).value = 0
                else:  # 非国服游戏税金为0
                    ws.cell(row_idx, col_idx).value = 0

        # 发行毛利
        elif subject == '发行毛利':
            rows_to_find = ['收入', '渠道成本', 'IP成本', '运维成本', '客服&信息处理', 
                           '手续费', '其他费用', '营销费用', '买量成本', '税金']
            row_dict = {}
            
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value in rows_to_find:
                    row_dict[ws.cell(r, 2).value] = r
            
            if len(row_dict) == len(rows_to_find):
                for col_idx in processed_columns:
                    try:
                        values = {}
                        for item in rows_to_find:
                            value = ws.cell(row_dict[item], col_idx).value
                            values[item] = float(value) if value is not None else 0
                        
                        # 计算总和
                        profit_value = sum(values.values())
                        ws.cell(row_idx, col_idx).value = profit_value
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

        # 毛利%
        elif subject == '毛利%':
            profit_row = None
            revenue_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '发行毛利':
                    profit_row = r
                if ws.cell(r, 2).value == '流水':
                    revenue_row = r
            
            if profit_row and revenue_row:
                for col_idx in processed_columns:
                    try:
                        profit = ws.cell(profit_row, col_idx).value
                        revenue = ws.cell(revenue_row, col_idx).value
                        
                        # 转换为浮点数
                        profit = float(profit) if profit is not None else 0
                        revenue = float(revenue) if revenue is not None else 0
                        
                        if revenue != 0:
                            result = profit / revenue
                            ws.cell(row_idx, col_idx).value = result
                            ws.cell(row_idx, col_idx).number_format = '0%'
                        else:
                            ws.cell(row_idx, col_idx).value = None
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None
                        ws.cell(row_idx, col_idx).number_format = '0%'

        
        
        
        # 项目利润-实际（移动到税金计算之后）
        elif subject == '项目利润':
            profit_row = None
            cost_row = None
            hc_row = None
            cp_cost_row = None
            
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '发行毛利':
                    profit_row = r
                if ws.cell(r, 2).value == '研发人力（实际）':
                    cost_row = r
                if ws.cell(r, 2).value == '发行人力（实际）':
                    hc_row = r
                if ws.cell(r, 2).value == 'CP成本':
                    cp_cost_row = r
            
            print_flush(f'项目利润计算 - 找到的行: 发行毛利={profit_row}, 研发人力（实际）={cost_row}, 发行人力（实际）={hc_row}, CP成本={cp_cost_row}')
            
            # 处理所有列，不仅仅是processed_columns
            for col_idx in range(3, ws.max_column + 1):
                # 只处理第60行不为空的列
                if ws.cell(60, col_idx).value is None:
                    continue
                    
                try:
                    # 获取各行的值，如果行不存在则使用0
                    profit = ws.cell(profit_row, col_idx).value if profit_row else 0
                    cost = ws.cell(cost_row, col_idx).value if cost_row else 0
                    cp_cost = ws.cell(cp_cost_row, col_idx).value if cp_cost_row else 0
                    hc = ws.cell(hc_row, col_idx).value if hc_row else 0
                    
                    # 转换为浮点数
                    profit = float(profit) if profit is not None else 0
                    cost = float(cost) if cost is not None else 0
                    cp_cost = float(cp_cost) if cp_cost is not None else 0
                    hc = float(hc) if hc is not None else 0
                    
                    project_profit = profit + cost + cp_cost + hc
                    old_value = ws.cell(row_idx, col_idx).value
                    ws.cell(row_idx, col_idx).value = project_profit
                    
                    # 调试信息
                    if col_idx <= 10:  # 只打印前10列的调试信息
                        print_flush(f'列{col_idx}: 发行毛利={profit}, 研发人力（实际）={cost}, 发行人力（实际）={hc}, CP成本={cp_cost}, 项目利润={project_profit}')
                except (ValueError, TypeError) as e:
                    ws.cell(row_idx, col_idx).value = None
                    print_flush(f'列{col_idx} 项目利润计算错误: {e}')
            
            # 显示缺少的行信息
            missing_rows = []
            if not profit_row:
                missing_rows.append('发行毛利')
            if not cost_row:
                missing_rows.append('研发人力（实际）')
            if not hc_row:
                missing_rows.append('发行人力（实际）')
            if not cp_cost_row:
                missing_rows.append('CP成本')
            
            if missing_rows:
                print_flush(f'项目利润计算 - 缺少的行（已设为0）: {", ".join(missing_rows)}')

    # 单独处理发行HC（确保在正式、外包、客服计算完成后）
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 2).value
        if subject == '发行HC':
            formal_row = None
            outsource_row = None
            service_row = None
            for r in range(5, ws.max_row + 1):
                if ws.cell(r, 2).value == '正式':
                    formal_row = r
                if ws.cell(r, 2).value == '外包':
                    outsource_row = r 
                if ws.cell(r, 2).value == '客服':
                    service_row = r
            
            if formal_row and outsource_row and service_row:
                for col_idx in processed_columns:
                    try:
                        formal = ws.cell(formal_row, col_idx).value
                        outsource = ws.cell(outsource_row, col_idx).value
                        service = ws.cell(service_row, col_idx).value
                        
                        # 转换为浮点数
                        formal = float(formal) if formal is not None else 0
                        outsource = float(outsource) if outsource is not None else 0
                        service = float(service) if service is not None else 0
                        
                        sum_value = formal + outsource + service
                        ws.cell(row_idx, col_idx).value = sum_value
                    except (ValueError, TypeError) as e:
                        ws.cell(row_idx, col_idx).value = None

    print_flush(f'\n完成工作表: {ws.title}')

def main():
    try:
        print_flush('脚本开始执行')
        base_path = get_base_path()
        print_flush(f'基础路径: {base_path}')
        
        df = load_source_data()
        print_flush(f'数据源加载完成，共 {len(df)} 条记录')
        
        # 加载模板文件
        template_path = os.path.join(base_path, '输入', '报表模板', '经营月会大表.xlsx')
        template_path = os.path.normpath(template_path)
        print_flush(f'尝试加载模板文件: {template_path}')
        
        if not os.path.exists(template_path):
            raise FileNotFoundError(f'模板文件不存在: {template_path}')
            
        # 加载整个工作簿，保留格式
        template_wb = load_workbook(template_path, keep_vba=True, data_only=False)
        
        # 处理Star和M2大表
        sheet_mapping = {
            'Star': '大表 Star',  # 注意空格
            'M2': '大表M2',
            'UWM': '大表UWM',
            'SG1国服': '大表SG1',
            'ROR国服': '大表ROR'
        }
        
        for template_type, sheet_name in sheet_mapping.items():
            if sheet_name not in template_wb.sheetnames:
                print_flush(f'跳过 {template_type} 处理：未找到工作表 {sheet_name}')
                continue
            
            # 获取模板工作表并填充数据
            template_ws = template_wb[sheet_name]
            fill_sheet(template_ws, df)
        
        current_date = datetime.now().strftime('%Y%m%d')
        
        # 确保输出目录存在
        output_dir = os.path.join(base_path, '输出中间数据', '展示报表')
        os.makedirs(output_dir, exist_ok=True)
        
        # 仅输出“完整格式版”
        try:
            from copy import copy
            formatted_output_path = os.path.join(output_dir, '展示报表-第四步-经营月会大表_完整格式版.xlsx')
            formatted_output_path = os.path.normpath(formatted_output_path)
            formatted_desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop', f'经营月会大表_{current_date}_完整格式版.xlsx')
            formatted_desktop_path = os.path.normpath(formatted_desktop_path)
            print_flush(f'创建完整格式兼容版本（包含分组和隐藏）: {formatted_desktop_path}')

            # 加载模板（用于结构与隐藏/分组）；数据来源使用已填充的 template_wb（内存中）
            template_for_structure = load_workbook(template_path)
            data_wb = template_wb  # 直接使用已填充的数据工作簿

            # 方案：在模板副本上写入数据，最大程度保留模板的隐藏/分组/视图设置
            new_wb = template_for_structure

            for sheet_name in new_wb.sheetnames:
                if sheet_name in data_wb.sheetnames:
                    tpl_ws = new_wb[sheet_name]
                    src_ws = data_wb[sheet_name]

                    # 将数据工作簿的值写入模板副本对应单元格（仅赋值，不改样式/结构）
                    for row in src_ws.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                tpl_ws[cell.coordinate].value = cell.value

            # 分别保存到输出目录与桌面
            new_wb.save(formatted_output_path)
            new_wb.save(formatted_desktop_path)
            new_wb.close()
            
            # 清除扩展属性
            try:
                subprocess.run(['xattr', '-c', formatted_output_path], check=False, capture_output=True)
                subprocess.run(['xattr', '-c', formatted_desktop_path], check=False, capture_output=True)
                print_flush('已清除完整格式版文件的macOS扩展属性')
            except Exception as e:
                print_flush(f'清除完整格式版扩展属性失败（可忽略）: {e}')
            
            print_flush('完整格式兼容版本创建完成（仅输出此版本）')
            
        except Exception as e:
            print_flush(f'创建格式版本失败（可忽略）: {e}')
        
        print_flush('✅脚本执行完成')
        
    except Exception as e:
        print_flush(f'❌执行失败: {str(e)}')
        raise

if __name__ == '__main__':
    main()