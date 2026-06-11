import pandas as pd
import os
from tqdm import tqdm

# 输入配置
input_daily_data = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第六步-合并处理结果-全币种.parquet'
input_monthly_data = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第四步-固定成本筛选（考核）-全币种.parquet'

# 输出配置
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
os.makedirs(output_dir, exist_ok=True)
output_file = os.path.join(output_dir, '展示报表数据源-第四步-买量成本处理.parquet')
output_excel = os.path.join(output_dir, '展示报表数据源-第四步-买量成本处理.xlsx')
output_special_file = os.path.join(output_dir, '展示报表数据源-第四步-买量成本处理-特殊数据.parquet')
output_special_excel = os.path.join(output_dir, '展示报表数据源-第四步-买量成本处理-特殊数据.xlsx')
# 修改输出文件名
output_adjusted_file = os.path.join(output_dir, '展示报表数据源-第四步-日数据调整买量成本后-全币种.parquet')
# 将Excel输出改为CSV输出
output_adjusted_csv = os.path.join(output_dir, '展示报表数据源-第四步-日数据调整买量成本后-全币种.csv')
output_adjusted_excel = os.path.join(output_dir, '展示报表数据源-第四步-日数据调整买量成本后-全币种.xlsx')

print("开始处理买量成本数据...")

try:
    # 1. 读取日数据，筛选买量成本的行
    print("步骤1: 读取日数据并筛选买量成本...")
    df_daily = pd.read_parquet(input_daily_data)
    
    # 不再将日数据的指标改名为考核科目
    # 筛选买量成本行
    df_daily_cost = df_daily[df_daily['指标'] == '买量成本'].copy()
    # 删除筛选CNY币种的操作
    
    # 保留需要的列
    daily_columns = ['一级游戏名称','二级游戏名称','三级游戏名称', '币种', '月份', '财年', '是否国服', '数值']
    if set(daily_columns).issubset(df_daily_cost.columns):
        df_daily_cost = df_daily_cost[daily_columns]
    else:
        missing_cols = [col for col in daily_columns if col not in df_daily_cost.columns]
        raise ValueError(f"日数据中缺少必要的列: {missing_cols}")
    
    # 修改聚合方式，保留所有列
    # 按三级游戏名称、币种、月份聚合数值，但保留其他列的第一个值
    agg_dict = {'数值': 'sum'}
    for col in df_daily_cost.columns:
        if col not in ['三级游戏名称', '币种', '月份', '数值']:
            agg_dict[col] = 'first'
    
    df_daily_agg = df_daily_cost.groupby(['三级游戏名称', '币种', '月份'], as_index=False).agg(agg_dict)
    print(f"日数据买量成本行数: {len(df_daily_agg)}")
    
    # 2. 读取月数据，筛选买量成本的行
    print("步骤2: 读取月数据并筛选买量成本...")
    df_monthly = pd.read_parquet(input_monthly_data)
    
    # 将月数据的考核科目改名为指标
    if '考核科目' in df_monthly.columns and '指标' not in df_monthly.columns:
        df_monthly = df_monthly.rename(columns={'考核科目': '指标'})
    
    # 筛选买量成本行
    df_monthly_cost = df_monthly[df_monthly['指标'] == '买量成本'].copy()
    # 删除筛选CNY币种的操作
    
    # 保留需要的列
    monthly_columns = ['三级游戏名称', '币种', '月份', '数值']
    if set(monthly_columns).issubset(df_monthly_cost.columns):
        df_monthly_cost = df_monthly_cost[monthly_columns]
    else:
        missing_cols = [col for col in monthly_columns if col not in df_monthly_cost.columns]
        raise ValueError(f"月数据中缺少必要的列: {missing_cols}")
    
    # 按三级游戏名称、币种、月份聚合数值
    df_monthly_agg = df_monthly_cost.groupby(['三级游戏名称', '币种', '月份'], as_index=False)['数值'].sum()
    print(f"月数据买量成本行数: {len(df_monthly_agg)}")
    
    # 3. 以三级游戏名称、币种、月份为key，在日数据中匹配月数据的值
    print("步骤3: 合并数据并匹配值...")
    
    # 重命名列以区分来源
    df_daily_agg = df_daily_agg.rename(columns={'数值': '日数据数值'})
    df_monthly_agg = df_monthly_agg.rename(columns={'数值': '月数据数值'})
    
    # 合并数据
    merged_df = pd.merge(
        df_daily_agg,
        df_monthly_agg,
        on=['三级游戏名称', '币种', '月份'],
        how='left'
    )
    
    # 填充缺失值
    merged_df['月数据数值'] = merged_df['月数据数值'].fillna(0)
    
    # 分离特殊数据：月数据不为0（包括正数和负数），日数据为0的数据
    special_df = merged_df[(merged_df['月数据数值'] != 0) & (merged_df['日数据数值'] == 0)].copy()
    normal_df = merged_df[~((merged_df['月数据数值'] != 0) & (merged_df['日数据数值'] == 0))].copy()
    
    # 添加买量成本比例列 - 修复除以零的错误
    def calculate_ratio(row):
        # 当月数据为0或为空时，比例为1
        if pd.isna(row['月数据数值']) or row['月数据数值'] == 0:
            return 1
        # 当日数据为0时，这种情况应该已经被筛选到special_df中
        # 但为了安全起见，再次处理
        elif row['日数据数值'] == 0:
            return 0  # 这个值不会被使用，因为这类数据应该在special_df中
        else:
            return row['月数据数值'] / row['日数据数值']
    
    normal_df['买量成本比例'] = normal_df.apply(calculate_ratio, axis=1)
    
    # 为特殊数据添加标记
    if not special_df.empty:
        special_df['买量成本比例'] = None  # 不计算比例
        
        # 修改1：为特殊数据添加平台、地区、渠道列，列值为空
        special_df['平台'] = ''
        special_df['地区'] = ''
        special_df['渠道'] = ''
        
        # 修改2：将月数据数值改名为数值
        special_df = special_df.rename(columns={'月数据数值': '数值'})
        
        # 修改3：删除数据标记、数据源标识、日数据数值列
        # 不再添加数据标记列
        # special_df['数据标记'] = '月数据不为0但日数据为0'
        # 不再添加数据源标识列
        # special_df['数据源标识'] = '买量成本处理-特殊数据'
        if '日数据数值' in special_df.columns:
            special_df = special_df.drop(columns=['日数据数值'])
        
        # 修改4：新增日期列，列值等于月份
        special_df['日期'] = special_df['月份']
        
        special_df['指标'] = '买量成本'  # 使用指标而不是考核科目
    
    # 添加数据源标识
    normal_df['数据源标识'] = '买量成本处理'
    normal_df['指标'] = '买量成本'  # 使用指标而不是考核科目
    
    # 保存正常结果
    print(f"保存正常结果，共 {len(normal_df)} 行数据...")
    # normal_df.to_parquet(output_file)  # 注释掉这行，不再输出parquet文件
    normal_df.to_excel(output_excel, index=False)
    
    # 保存特殊数据
    if not special_df.empty:
        print(f"保存特殊数据，共 {len(special_df)} 行数据...")
        # special_df.to_parquet(output_special_file)  # 注释掉这行，不再输出parquet文件
        special_df.to_excel(output_special_excel, index=False)
    
    # 追加步骤：处理全部日数据并应用买量成本比例
    print("追加步骤1: 读取全部日数据并匹配买量成本比例...")
    # 读取完整的日数据
    df_all_daily = pd.read_parquet(input_daily_data)
    
    # 不再将日数据的指标改名为考核科目
    
    # 将数值列重命名为原始数值
    df_all_daily = df_all_daily.rename(columns={'数值': '原始数值'})
    
    # 创建买量成本比例的字典，用于快速查找
    ratio_dict = normal_df.set_index(['三级游戏名称', '币种', '月份'])['买量成本比例'].to_dict()
    
    # 定义函数计算新的数值
    def calculate_new_value(row):
        if row['指标'] == '买量成本':  # 使用指标而不是考核科目
            key = (row['三级游戏名称'], row['币种'], row['月份'])
            if key in ratio_dict:
                return row['原始数值'] * ratio_dict[key]
        return row['原始数值']
    
    # 添加新的数值列
    df_all_daily['数值'] = df_all_daily.apply(calculate_new_value, axis=1)
    
    # 添加买量成本比例列到df_all_daily
    def add_ratio_column(row):
        if row['指标'] == '买量成本':
            key = (row['三级游戏名称'], row['币种'], row['月份'])
            if key in ratio_dict:
                return ratio_dict[key]
        return None
    
    df_all_daily['买量成本比例'] = df_all_daily.apply(add_ratio_column, axis=1)
    
    # 将特殊数据添加到调整后的数据中
    if not special_df.empty:
        print(f"将特殊数据（{len(special_df)}行）添加到调整后的数据中...")
        # 确保特殊数据有与df_all_daily相同的必要列
        required_columns = set(df_all_daily.columns) - set(special_df.columns)
        for col in required_columns:
            special_df[col] = None
        
        # 合并数据
        df_all_daily = pd.concat([df_all_daily, special_df], ignore_index=True)
    
    # 保存调整后的结果（全部数据保存为parquet格式）
    print(f"保存调整后的结果，共 {len(df_all_daily)} 行数据...")
    df_all_daily.to_parquet(output_adjusted_file)  # 保留这行，继续输出调整后的parquet文件
    
    # 只为Excel输出最近31天的数据
    if '日期' in df_all_daily.columns:
        # 获取当前日期
        today = pd.Timestamp.now()
        # 计算31天前的日期
        days_31_ago = today - pd.Timedelta(days=31)
        
        # 筛选最近31天的数据
        recent_data = df_all_daily[df_all_daily['日期'] >= days_31_ago]
        
        if not recent_data.empty:
            # 保存最近31天的数据为CSV文件
            recent_data.to_csv(output_adjusted_csv, index=False)
            
            # 打印信息部分修改
            print(f"✅ 处理完成！结果已保存至:\n- {output_excel}")
            if not special_df.empty:
                print(f"特殊数据已保存至:\n- {output_special_excel}")
                print(f"特殊数据已添加到调整后的数据中")
            print(f"调整后的数据已保存至:\n- {output_adjusted_file}\n- {output_adjusted_csv}")
    else:
        print("警告：数据中没有日期列，无法筛选最近31天数据，保存全部数据到Excel")
        df_all_daily.to_excel(output_adjusted_excel, index=False)
    
    # 显示数据统计
    print("\n数据统计:")
    print(f"日数据买量成本记录数: {len(df_daily_agg)}")
    print(f"月数据买量成本记录数: {len(df_monthly_agg)}")
    print(f"合并后正常记录数: {len(normal_df)}")
    print(f"特殊数据记录数: {len(special_df)}")
    print(f"调整后的总记录数: {len(df_all_daily)}")
    
except Exception as e:
    print(f"❌ 处理失败: {str(e)}")
    raise