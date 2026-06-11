# 输入输出路径配置
import os
import shutil
import tempfile

import pandas as pd

monthly_input = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第四步-固定成本筛选（考核）-全币种.parquet'
output_forecast = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第一步-日数据固定成本预测数.xlsx'

try:
    # 读取月度数据
    df = pd.read_parquet(monthly_input)
    df['月份'] = pd.to_datetime(df['月份'])

    def build_forecast_scope(frame):
        """固定成本预测截止口径。

        优先使用上一步明确带出的来源字段；台湾市场投入的截止月份跟随D8固定成本。
        当前产物没有来源字段时，按科目作为口径，避免某个游戏/科目缺数时把已实际月份推成预测。
        """
        source_columns = ['固定成本来源', '来源标识', '源类型', '原始数据源', '数据源分类']
        for col in source_columns:
            if col in frame.columns and frame[col].notna().any():
                raw_source = frame[col].astype('string').fillna('未标记来源')
                cutoff_scope = raw_source.replace({'台湾市场投入': 'D8固定成本'})
                cutoff_base_mask = raw_source.ne('台湾市场投入')
                return cutoff_scope, cutoff_base_mask, f'来源列:{col}'
        return (
            frame['考核科目'].astype('string').fillna('未标记科目'),
            pd.Series(True, index=frame.index),
            '考核科目'
        )

    df['_预测截止口径'], df['_参与截止月份计算'], scope_label = build_forecast_scope(df)

    # 定义七项费用类型并筛选最新月份
    expense_types = ['营销费用','运维成本','其他费用','手续费','客服&信息处理','研发成本','发行人力']
    cutoff_base = df[df['_参与截止月份计算']].copy()
    forecast_cutoff = (
        cutoff_base.groupby('_预测截止口径', as_index=False)['月份']
        .max()
        .rename(columns={'月份': '口径最新实际月份'})
    )
    missing_scopes = df.loc[
        ~df['_预测截止口径'].isin(forecast_cutoff['_预测截止口径']),
        '_预测截止口径'
    ].drop_duplicates()
    if not missing_scopes.empty:
        fallback_cutoff = (
            df[df['_预测截止口径'].isin(missing_scopes)]
            .groupby('_预测截止口径', as_index=False)['月份']
            .max()
            .rename(columns={'月份': '口径最新实际月份'})
        )
        forecast_cutoff = pd.concat([forecast_cutoff, fallback_cutoff], ignore_index=True)
    fixed_cost = (
        df[df['考核科目'].isin(expense_types)]
        # 步骤1：按考核科目筛选
        # 步骤2：按指定维度聚合数值
        .groupby(['月份', '_预测截止口径', '考核科目', '币种', '三级游戏名称', '二级游戏名称','一级游戏名称', '是否国服', '数据来源', '数据类型'], as_index=False)['数值'].sum()
        # 步骤3：筛选最新月份
        .sort_values('月份', ascending=True)
        .groupby(['_预测截止口径', '考核科目', '币种', '三级游戏名称'], group_keys=False)
        .tail(1)
        # 步骤4：生成天数
        .assign(天数=lambda x: x['月份'].dt.daysinmonth)
    )
    # 修改预测数计算部分
    fixed_cost['预测数'] = fixed_cost['数值'].div(fixed_cost['天数'])
    fixed_cost = fixed_cost.drop(columns=['数值']).rename(columns={'预测数': '数值'})
    
    # 日期生成模块
    fixed_cost['日期'] = fixed_cost['月份'].apply(
        lambda m: pd.date_range(
            start=pd.to_datetime(m) + pd.offsets.MonthBegin(1),  # 次月首日
            periods=62
        )
    )

    # 添加日期格式统一验证
    fixed_cost['月份'] = pd.to_datetime(fixed_cost['月份']).dt.to_period('M').dt.to_timestamp()

    # 生成预测数并保存（先写临时文件再原子替换，避免 iCloud/Excel 锁导致 Errno 60）
    output_dir = os.path.dirname(output_forecast)
    os.makedirs(output_dir, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        prefix='固定成本日数据预测_', suffix='.xlsx', dir=output_dir, delete=False
    ) as _tmp:
        tmp_path = _tmp.name
    with pd.ExcelWriter(tmp_path, engine='openpyxl') as writer:
        # 读取财年参数文件
        fiscal_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-财年.xlsx'
        fiscal_df = pd.read_excel(fiscal_path, parse_dates=['起始日期'])

        # 生成最终预测数据结构
        predict_df = (
            fixed_cost.explode('日期')
            .assign(
                数据类型='预测',
                实际数月份=lambda x: x['月份'],
                月份=lambda x: x['日期'].dt.to_period('M').dt.to_timestamp()
            )
            # 合并财年信息
            .pipe(lambda df: pd.merge_asof(
                df.sort_values('日期'),
                fiscal_df.sort_values('起始日期'),
                left_on='日期',
                right_on='起始日期',
                direction='backward'
            ))
            .drop(columns=['起始日期'])
            .merge(forecast_cutoff, on='_预测截止口径', how='left')
            .pipe(lambda df: df[df['月份'] > df['口径最新实际月份']].copy())
            # 修改预测数据结构字段选择
            .pipe(lambda df: (
                df[['三级游戏名称', '二级游戏名称', '一级游戏名称','是否国服', '币种', '实际数月份', '月份', '日期', '考核科目', '数值', '数据类型', '数据来源', '财年']]
            ))
            .dropna(subset=['日期'])
        )

        predict_df['数据口径'] = ''

        # 单独保存预测数据
        predict_df.to_excel(writer, sheet_name='预测数据', index=False)

        print(f'✅ 处理完成：')
        print(f'   - 原始数据：{len(df):,} 条记录')
        print(f'   - 费用类型筛选：{len(df[df["考核科目"].isin(expense_types)]):,} 条记录')
        print(f'   - 预测截止口径：{scope_label}')
        print(f'   - 最新月份数据：{len(fixed_cost):,} 条记录')
        print(f'   - 生成预测数据：{len(predict_df):,} 条记录')
        print(f'✅ 处理完成，准备落盘...')

    # ExcelWriter 已成功关闭临时文件，原子替换到目标路径
    try:
        shutil.move(tmp_path, output_forecast)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    print(f'✅ 文件已保存：{output_forecast}')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    raise
