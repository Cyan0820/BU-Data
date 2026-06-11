import pandas as pd
import os
import re
from datetime import datetime

def ensure_dir_exists(dir_path):
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)

def main():
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    input_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_dir = '/Users/yuqingchen/Desktop/LX系统化/输入/预测'  # 新输出目录
    ensure_dir_exists(output_dir)  # 确保新目录存在
    ensure_dir_exists(output_dir)

    # 定义输入文件路径
    step3_file = os.path.join(input_dir, '月度预测-不递延-第五步-固定成本比例结果.xlsx')
    step2_file = os.path.join(input_dir, '月度预测-不递延-第四步-计提比例刷新表.xlsx')  # 指向第二步实际输出路径

    try:
        # 检查文件是否存在
        if not os.path.exists(step3_file):
            raise FileNotFoundError(f'第三步结果文件不存在: {step3_file}')
        if not os.path.exists(step2_file):
            raise FileNotFoundError(f'第二步刷新表不存在: {step2_file}')

        # 读取第三步固定成本比例结果表
        step3_df = pd.read_excel(step3_file, sheet_name='固定成本比例结果')

        # 读取第二步计提比例刷新表的所有sheet
        with pd.ExcelFile(step2_file) as xls:
            if '占游戏流水比例' not in xls.sheet_names:
                raise ValueError('第二步刷新表缺少"占游戏流水比例"工作表')
            
            # 读取所有sheet并保存到字典
            step2_sheets = {sheet: pd.read_excel(xls, sheet_name=sheet) for sheet in xls.sheet_names}
            step2_df = step2_sheets['占游戏流水比例']

        # 定义明确的合并键
        merge_keys = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目']  # 将一级游戏名称放在第一位
        
        # 检查合并键是否存在
        missing_keys = [key for key in merge_keys if key not in step2_df.columns or key not in step3_df.columns]
        if missing_keys:
            raise ValueError(f'合并键{missing_keys}在数据表中不存在，请检查列名')
        
        # 创建月份列名映射字典，统一月份格式（确保带前导0）
        month_col_mapping = {}
        for col in step3_df.columns:
            # 使用正则表达式匹配年月格式
            match = re.match(r'(\d{4})年(\d{1,2})月', col)
            if match:
                year, month = match.groups()
                # 创建带前导0的月份列名
                formatted_col = f'{year}年{int(month):02d}月'
                if col != formatted_col:
                    month_col_mapping[col] = formatted_col
        
        # 重命名第三步数据中的月份列
        if month_col_mapping:
            step3_df.rename(columns=month_col_mapping, inplace=True)
            
        # 执行纵向合并（concat）两个表的所有列
        merged_df = pd.concat([step2_df, step3_df], axis=0, ignore_index=True)
        
        # 检查合并结果是否为空
        if merged_df.empty:
            raise ValueError('合并结果为空，请检查输入数据')

        # 定义排序规则
        sort_order = {
            '一级游戏名称': False,  # 降序，放在第一位
            '二级游戏名称': False,  # 降序
            '三级游戏名称': False,  # 降序
            '四级游戏名称': False,  # 降序
            '入账科目': True  # 升序
        }
        
        # 定义入账科目排序顺序
        account_order = ['流水', 'CP成本', 'IP成本', '运维成本', '客服&信息处理', '手续费', '其他费用']
        
        # 对合并后的数据进行排序
        merged_df['入账科目'] = pd.Categorical(merged_df['入账科目'], categories=account_order, ordered=True)
        merged_df = merged_df.sort_values(
            by=list(sort_order.keys()),
            ascending=[sort_order[col] for col in sort_order]
        )
        
        # 保存合并结果到新文件'月度预测比例-待刷新.xlsx'
        new_output_file = os.path.join(output_dir, '月度预测比例-待刷新.xlsx')
        with pd.ExcelWriter(new_output_file, engine='openpyxl') as writer:
            merged_df.to_excel(writer, sheet_name='占游戏流水比例', index=False)
            
            # 保留第二步文件的其他sheet
            for sheet_name, sheet_df in step2_sheets.items():
                if sheet_name != '占游戏流水比例':
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # 设置百分比格式（保留1位小数）
            for sheet_name in ['占游戏流水比例', '分地区流水占比', '占二级流水比例']:
                if sheet_name in writer.sheets:
                    worksheet = writer.sheets[sheet_name]
                    for col_idx in range(4, worksheet.max_column+1):  # 索引列后开始
                        for row_idx in range(2, worksheet.max_row+1):  # 跳过标题行
                            cell = worksheet.cell(row=row_idx, column=col_idx)
                            if isinstance(cell.value, (int, float)):
                                cell.number_format = '0.0%'

        print(f'✅ 数据合并完成，结果已保存至: {new_output_file}')

    except Exception as e:
        print(f'数据处理出错: {str(e)}')

if __name__ == '__main__':
    main()