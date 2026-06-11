import pandas as pd
import os
import xlwings as xw
from datetime import datetime

try:
    # 设置文件路径和密码
    file_path = '/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/项目损益汇总-毛利以上.xlsx'
    sheet_name = '港澳市场费汇总'
    password = 'cw'  # 文件密码
    
    # 设置汇率文件路径
    exchange_rate_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'

    print(f"正在读取文件：{file_path}")
    print(f"正在处理工作表：{sheet_name}")

    # 使用xlwings读取Excel文件
    app = xw.App(visible=False)
    wb = app.books.open(file_path, password=password, write_res_password=password)
    ws = wb.sheets[sheet_name]

    # 获取数据范围（跳过前两行）
    data_range = ws.used_range.offset(2, 0)
    df = data_range.options(pd.DataFrame, index=False, header=True).value
    
    # 读取后立刻删除源文件的第一列，使原第二列成为新的第一列
    if df.shape[1] > 0:
        df = df.iloc[:, 1:].copy()
        print("已删除源文件第一列，原第二列已成为新的第一列")

    # 修复 None 列头：对每个 None 列头，读取 row 63 的日期作为真实列名
    # 删除第一列后：df.columns[i] → Excel列号 = i + 2
    fixed_cols = []
    for i, col in enumerate(df.columns):
        if col is None:
            excel_col = i + 2
            v = ws.cells(63, excel_col).value
            fixed_cols.append(v if isinstance(v, datetime) else col)
        else:
            fixed_cols.append(col)
    df.columns = fixed_cols
    none_fixed = sum(1 for o, n in zip(df.columns, fixed_cols) if o != n)
    if none_fixed:
        print(f"已从 row 63 补全 {none_fixed} 个 None 列头")

    # 构建 日期列名 → Excel列号 的映射（供 原始单元格 使用）
    # df.columns[i] → Excel列号 = i + 2（已移除第一列）
    date_to_excel_col = {col: (i + 2) for i, col in enumerate(df.columns)}

    print("正在处理数据...")
    # 查找包含特定文本的行，并选择相应的行
    selected_rows = []
    
    # 打印前20行的第1列内容，帮助调试
    print("前20行的第1列内容：")
    for i in range(min(20, len(df))):
        print(f"行 {i}: {df.iloc[i, 0]}")
    
    # 使用更宽松的匹配条件
    # 查找包含"STAR"和"买量"和"青鸟"的行，只选择其后三行（不包括该行本身）
    for i in range(len(df)):
        if isinstance(df.iloc[i, 0], str) and "STAR" in df.iloc[i, 0].upper() and "买量" in df.iloc[i, 0] and "青鸟" in df.iloc[i, 0]:
            print(f"找到STAR买量行：{i}, 内容: {df.iloc[i, 0]}")
            selected_rows.extend([i+1, i+2, i+3])  # 只添加后三行，不包括找到的行本身

    # 查找包含"M2G"和"买量"和"青鸟"的行，只选择其后三行（不包括该行本身）
    for i in range(len(df)):
        if isinstance(df.iloc[i, 0], str) and "M2G" in df.iloc[i, 0].upper() and "买量" in df.iloc[i, 0] and "青鸟" in df.iloc[i, 0]:
            print(f"找到M2G买量行：{i}, 内容: {df.iloc[i, 0]}")
            selected_rows.extend([i+1, i+2, i+3])  # 只添加后三行，不包括找到的行本身

    # 确保索引不超出范围并去重
    selected_rows = sorted(list(set([idx for idx in selected_rows if idx < len(df)])))

    print(f"选择的行: {selected_rows}")
    # 选择找到的行；保留原始行号用于计算 原始单元格
    # df行索引 → Excel行号 = 行索引 + 4（used_range首行=1, offset=2, header占1行）
    original_excel_rows = [idx + 4 for idx in selected_rows]
    df = df.iloc[selected_rows].reset_index(drop=True)

    # 删除第一列和第二列
    df = df.iloc[:, 2:]

    print("正在添加新列...")
    # 添加新列
    game_names = ['StarG', 'StarG', 'StarG', 'M2G', 'M2G', 'M2G']
    project_names = ['StarG港台', 'StarG港台', 'StarG港台', 'M2G港台', 'M2G港台', 'M2G港台']
    cost_types = ['买量成本', '营销费用', '其他费用', '买量成本', '营销费用', '其他费用']
    remarks = ['青鸟'] * 6
    monthly_forecast_names = ['StarG台湾-还原', 'StarG台湾-还原', 'StarG台湾-还原', 'M2G台湾-还原', 'M2G台湾-还原', 'M2G台湾-还原']
    major_project_names = ['Star', 'Star', 'Star', 'M2', 'M2', 'M2']

    # 构建 Excel 列号转字母的辅助函数
    def col_num_to_letter(n):
        s = ''
        while n > 0:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        return s

    # 删除前两列（行标签列）后，日期列的 Excel列号偏移了 +2（第一列移除）+2（再移除两列）= +4
    # 即 df.iloc[:, 2:] 后 df.columns[j] → Excel列号 = date_to_excel_col[col_name]（映射已建好，列名不变）
    df.insert(0, '原始Excel行', original_excel_rows)
    df.insert(1, '二级游戏名称', game_names)
    df.insert(2, '三级游戏名称', project_names)
    df.insert(3, '考核科目', cost_types)
    df.insert(4, '备注', remarks)
    df.insert(5, '四级游戏名称', monthly_forecast_names)
    df.insert(6, '一级游戏名称', major_project_names)

    print("正在进行数据逆透视转换...")
    # 逆透视（将月份数据转换为行）
    id_vars = ['原始Excel行', '二级游戏名称', '三级游戏名称', '考核科目', '备注', '四级游戏名称', '一级游戏名称']
    df_melted = df.melt(id_vars=id_vars, var_name='月份', value_name='数值')

    # 计算原始单元格地址（在标准化月份之前，此时 月份 列还是原始列名）
    df_melted['原始单元格'] = df_melted.apply(
        lambda r: f"${col_num_to_letter(date_to_excel_col[r['月份']])}${int(r['原始Excel行'])}"
        if r['月份'] in date_to_excel_col else None,
        axis=1
    )
    df_melted = df_melted.drop(columns=['原始Excel行'])

    # 添加币种和是否国服列（原始单元格已计算，插入到后面）
    df_melted['币种'] = 'USD'
    df_melted['是否国服'] = '否'

    print("正在清理和标准化月份数据...")
    # 删除月份为空、总计或check的行
    df_melted = df_melted[
        (df_melted['月份'].notna()) & 
        (~df_melted['月份'].astype(str).str.contains('总计|check|Check|CHECK', na=False))
    ]

    # 标准化月份格式
    def standardize_date(date_str):
        try:
            if pd.isna(date_str):
                return None
            # 将字符串转换为datetime对象
            if isinstance(date_str, str):
                if '/' in date_str:
                    # 处理 "2020/08" 格式
                    date_parts = date_str.split('/')
                    year = int(date_parts[0])
                    month = int(date_parts[1])
                    return datetime(year, month, 1).strftime('%Y/%m/%d %H:%M:%S')
            elif isinstance(date_str, datetime):
                # 如果已经是datetime对象，直接格式化
                return date_str.strftime('%Y/%m/%d %H:%M:%S')
            return None
        except Exception:
            return None

    df_melted['月份'] = df_melted['月份'].apply(standardize_date)
    # 删除月份为空的行
    df_melted = df_melted.dropna(subset=['月份'])
    
    # 转换月份为datetime格式
    df_melted['月份'] = pd.to_datetime(df_melted['月份'])
    
    # 创建输出目录（如果不存在）
    output_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第二步-台湾市场投入.xlsx'
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    print("正在保存结果...")
    # 保存结果
    df_melted.to_excel(output_path, index=False)

    print(f"✅处理完成！")
    print(f"输出文件已保存至：{output_path}")

except FileNotFoundError:
    print(f"错误：找不到文件 {file_path}")
except Exception as e:
    print(f"处理过程中发生错误：{str(e)}")
finally:
    # 清理Excel应用程序
    if 'wb' in locals():
        wb.close()
    if 'app' in locals():
        app.quit()
