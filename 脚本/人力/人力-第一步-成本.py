import openpyxl
import os
import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows

# 在文件顶部添加datetime模块导入
import datetime

def process_human_cost(input_path):
    # 读取工作簿
    wb = openpyxl.load_workbook(input_path)
    all_data = []
    
    # 遍历每个sheet处理
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        
        # 设置第三行表头
        ws['A3'] = "人力代码"
        ws['B3'] = "人力科目"  # 新增B列表头
        header_row = 3
        
        # 处理USD行
        start_row = header_row + 1
        col_b = 2  # B列
        
        # 查找包含"usd"的行
        usd_row = None
        for row in range(start_row, ws.max_row + 1):
            cell_value = str(ws.cell(row=row, column=col_b).value).lower()
            if "usd" in cell_value:
                usd_row = row
                break
        
        # 删除"usd"行及之后的数据
        if usd_row:
            # 计算要删除的行数（包含usd行本身）
            rows_to_delete = ws.max_row - usd_row + 1
            ws.delete_rows(usd_row, rows_to_delete)
        
        # 新增步骤1：删除A列为空的行（从下往上删除避免索引错位）
        for row in reversed(range(header_row + 1, ws.max_row + 1)):
            if ws.cell(row=row, column=1).value is None:
                ws.delete_rows(row)
        
        # 收集当前sheet数据（保留表头）
        sheet_data = []
        for r in ws.iter_rows(min_row=header_row, values_only=True):
            sheet_data.append(r)
        
        # 添加来源sheet标识
        sheet_data[0] += ("来源sheet",)
        for i in range(1, len(sheet_data)):
            sheet_data[i] += (sheet_name,)
        
        # 逆透视处理（在每个sheet内进行）
        # 获取当前sheet的列名
        sheet_columns = [cell for cell in sheet_data[0][:-1]]  # 排除来源sheet列
        
        # 转换日期列名为标准格式（新增日期处理逻辑）
        def format_column_name(col):
            if isinstance(col, datetime.datetime):  # 现在可以正确引用datetime模块
                return col.strftime("%Y-%m")
            return str(col).strip()
        
        # 生成有效列名（新增格式转换）
        valid_columns = [format_column_name(col) for col in sheet_columns if format_column_name(col) != '']
        
        # 创建当前sheet的DataFrame（修正变量定义顺序）
        df_sheet = pd.DataFrame(
            [list(row) for row in sheet_data[1:]],
            columns=[str(col) for col in sheet_data[0]]  # 统一列名为字符串
        )
        
        # 更新列名（在已有DataFrame基础上操作）
        df_sheet.columns = valid_columns + ["来源sheet"]
        df_sheet = df_sheet.loc[:, ~df_sheet.columns.duplicated()]  # 去除重复列名
        
        # 更新逆透视参数（使用有效列名）
        id_vars = valid_columns[:2]  # 前两列作为固定列
        value_vars = valid_columns[2:]  # 过滤空列名后保留有效月份列
        
        # 当存在有效月份列时才进行逆透视
        if len(value_vars) > 0:
            # 创建当前sheet的DataFrame（修正变量定义顺序）
            df_sheet = pd.DataFrame(
                [list(row) for row in sheet_data[1:]],
                columns=[str(col) for col in sheet_data[0]]
            )
            
            # 更新列名（在已有DataFrame基础上操作）
            df_sheet.columns = valid_columns + ["来源sheet"]
            df_sheet = df_sheet.loc[:, ~df_sheet.columns.duplicated()]
            
            # 执行逆透视（修复列名引用）
            if len(value_vars) > 0:
                df_melt = df_sheet.melt(
                    id_vars=id_vars + ["来源sheet"],
                    var_name="月份",
                    value_name="数值",
                    value_vars=value_vars
                )
                all_data.append(df_melt)

    # 合并所有sheet数据后新增映射处理
    df = pd.concat(all_data, ignore_index=True)
    
    # 读取映射表（新增代码段）
    mapping_path = "/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-人力mapping表.xlsx"
    mapping_df = pd.read_excel(
        mapping_path, 
        sheet_name='Sheet1'
    )

    # 防御性去重：mapping若同一人力代码有多行，merge 会笛卡尔积导致行数翻倍
    before = len(mapping_df)
    mapping_df = mapping_df.drop_duplicates(subset=['人力代码'])
    if len(mapping_df) < before:
        print(f"⚠️  handle-人力mapping表[Sheet1] 检测到 {before - len(mapping_df)} 条人力代码重复行，已自动去重")

    # 执行列匹配（新增合并逻辑）
    final_df = df.merge(mapping_df, on='人力代码', how='left')
    
    # 执行列匹配后新增数据清洗（第175行附近）
    # 清洗规则（新增代码段）
    # 1. 删除二级游戏名称为空的行
    final_df = final_df.dropna(subset=['二级游戏名称'])
    
    # 2. 删除人力科目包含正式/外包/客服的行（不区分大小写）
    pattern = r'正式|外包|客服'
    final_df = final_df[~final_df['人力科目'].str.contains(pattern, case=False, na=False)]
    
    # 3. 删除月份格式不符合yyyy-mm的行
    final_df = final_df[final_df['月份'].str.match(r'^\d{4}-\d{2}$', na=False)]
    
    # 4. 删除人力科目列（新增步骤）
    final_df = final_df.drop(columns=['人力科目'], axis=1)
    
    # 新增清洗步骤（第5-8行）
    # 1. 删除来源sheet列
    final_df = final_df.drop(columns=['来源sheet'], axis=1)
    
    # 2. 删除人力代码列
    final_df = final_df.drop(columns=['人力代码'], axis=1)
    
    # 3. 转换月份格式为时间戳
    final_df['月份'] = pd.to_datetime(final_df['月份'], format='%Y-%m').dt.to_period('M').dt.start_time
    
    # 创建新工作簿
    output_wb = openpyxl.Workbook()
    output_ws = output_wb.active
    output_ws.title = "合并数据"
    
    # 保存文件（修改输出路径）前新增地区分摊处理
    output_dir = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/人力"
    os.makedirs(output_dir, exist_ok=True)  # 自动创建目录
    output_path = os.path.join(output_dir, "人力-第一步-成本.xlsx")
    
    # 创建地区分摊表（新增代码段）
    output_ws_allocation = output_wb.create_sheet("地区分摊")
    allocation_data = final_df[final_df['均摊地区数'] > 1].copy()
    
    # 新增单地区金额计算列（添加类型转换）
    # 新增单地区金额计算列（修改以避免弃用警告）
    # 原代码：allocation_data.loc[:, '数值'] = pd.to_numeric(allocation_data['数值'], errors='coerce').fillna(0)
    # 修改为：
    allocation_data['数值'] = pd.to_numeric(allocation_data['数值'], errors='coerce').fillna(0)
    allocation_data = allocation_data.assign(
        单地区金额=lambda x: x['数值'] / x['均摊地区数']
    )
    
    final_df = final_df[final_df['均摊地区数'] <= 1]
    
    # 写入地区分摊数据前新增逆透视处理
    # 逆透视均摊地区列（修改列名和结构）
    allocation_data = allocation_data.melt(
        id_vars=['一级游戏名称','二级游戏名称', '月份', '数值', '考核科目', '均摊地区数', '单地区金额'],
        value_vars=['均摊地区1', '均摊地区2', '均摊地区3', '均摊地区4'],
        var_name='地区代码',
        value_name='游戏名称'
    ).drop(columns=['地区代码'])  # 步骤1：删除地区代码列
    
    # 步骤2：筛选保留指定列
    allocation_data = allocation_data[['一级游戏名称','二级游戏名称', '月份', '单地区金额','考核科目', '游戏名称']]
    
    # 步骤3-4：重命名列
    allocation_data = allocation_data.rename(columns={
        '游戏名称': '三级游戏名称',
        '单地区金额': '数值'
    })
    
    # 新增清洗步骤：删除三级游戏名称为空的行
    allocation_data = allocation_data.dropna(subset=['三级游戏名称'])
    
    # 更新合并数据（修改4-6）
    final_df = final_df[final_df['均摊地区数'] <= 1]  # 修改4：过滤行
    final_df = final_df[['月份','数值','二级游戏名称','三级游戏名称','考核科目','一级游戏名称']]  # 修改5：筛选列
    
    # 合并数据
    final_combined = pd.concat([final_df, allocation_data], ignore_index=True)
    
    # 添加币种列
    final_combined['币种'] = 'CNY'
    
    # 在删除汇率列前添加是否国服匹配（新增代码段）
    # 读取handle-mapping表（新增代码）
    mapping_table_path = "/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx"
    mapping_table = pd.read_excel(mapping_table_path, sheet_name='日报表', usecols=['三级游戏名称', '是否国服'])

    # 防御性去重：日报表若同一三级游戏名称有多行，merge 会笛卡尔积导致行数翻倍
    before = len(mapping_table)
    mapping_table = mapping_table.drop_duplicates(subset=['三级游戏名称'])
    if len(mapping_table) < before:
        print(f"⚠️  handle-mapping表[日报表] 检测到 {before - len(mapping_table)} 条三级游戏名称重复行，已自动去重")

    # 执行列匹配（新增合并逻辑）
    final_combined = final_combined.merge(
        mapping_table,
        on='三级游戏名称',
        how='left'
    )
    
    # 删除三级游戏名称为空的行
    final_combined = final_combined.dropna(subset=['三级游戏名称'])
    
    final_combined['数据口径'] = ''

    # 清空原有数据并写入新数据
    output_ws.delete_rows(1, output_ws.max_row)
    for r in dataframe_to_rows(final_combined, index=False, header=True):
        output_ws.append(r)

    # 删除地区分摊sheet
    output_wb.remove(output_ws_allocation)
    for r in dataframe_to_rows(allocation_data, index=False, header=True):
        output_ws_allocation.append(r)
    
    # 保存文件（修改输出路径）
    output_dir = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/人力"
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, "人力-第一步-成本.xlsx")
    output_wb.save(output_path)
    return output_path

if __name__ == "__main__":
    input_file = "/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/项目损益汇总-人力数据.xlsx"
    if os.path.exists(input_file):
        result_file = process_human_cost(input_file)
        print(f"✅处理完成，结果已保存至：{result_file}")
    else:
        print(f"错误：输入文件不存在 {input_file}")
