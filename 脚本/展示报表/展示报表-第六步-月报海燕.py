#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
处理月报数据：读取考核月报模板和可视化查询结果数据
"""

import pandas as pd
import numpy as np
from copy import copy
from pathlib import Path
from datetime import datetime
import shutil
import openpyxl
import subprocess
def read_template_data():
    """读取考核月报模板数据，并复制模板"""
    try:
        template_file = Path('/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核月报-海燕格式.xlsx')
        output_dir = Path('输出中间数据/展示报表')
        output_dir.mkdir(parents=True, exist_ok=True)
        
        timestamp = datetime.now().strftime('%Y%m%d')
        output_file = output_dir / f'展示报表-第六步-月报樱琪_{timestamp}.xlsx'
        
        # 同时创建桌面副本
        desktop_path = Path.home() / 'Desktop'
        desktop_file = desktop_path / f'项目损益汇总_{timestamp}.xlsx'
        
        shutil.copy2(template_file, output_file)
        shutil.copy2(template_file, desktop_file)
        
        # 读取模板中的所有 sheet（pandas 只读筛选条件，不写回模板）
        sheet_data = {}
        df_all_sheets = pd.read_excel(template_file, sheet_name=None, header=None, engine='openpyxl')
        sheet_data = df_all_sheets
        
        return output_file, sheet_data, desktop_file
        
    except Exception as e:
        print(f"读取模板文件时发生错误：{str(e)}")
        return None, None, None

DUCKDB_PATH = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
UNIT_FACTOR = 1  # 元

TAX_SUBJECTS = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本',
                '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本']
GROSS_SUBJECTS = TAX_SUBJECTS + ['税金']


def _clear_local_formula_v_cache(sheet_xml):
    """删除「本地公式」单元格的 <v> 缓存值，保留「外部链接公式」的缓存。

    本地公式（如 AVERAGE(D4:AM4), SUM(...), AM10/AM7）的 <v> 删除后，
    Excel 打开文件时会自动重算这些 cell —— 实现"打开即刷新"。

    外部链接公式（带 [1]/[2]/[3]/[4] 前缀，引用外部 xlsx）保留 <v>，
    避免 Excel 因为拉不到带密码的外部链接 而把单元格变成 0/#REF!。
    """
    import re

    # 1) 收集 shared formula 主单元格的 si → formula 映射
    shared_masters = {}
    shared_master_pat = re.compile(
        r'<f\b[^>/]*?t="shared"[^>/]*?si="(\d+)"[^>/]*?>([^<]*)</f>',
        re.DOTALL,
    )
    for m in shared_master_pat.finditer(sheet_xml):
        shared_masters[m.group(1)] = m.group(2)

    # 2) 匹配同时含 <f> 与 <v> 的单元格
    cell_pat = re.compile(
        r'(<c\b[^>]*>)'                                          # cell 开
        r'(\s*<f\b([^>/]*)(?:>([^<]*)</f>|/>))'                  # <f>，含 body 或自闭合
        r'(\s*<v>[^<]*</v>)'                                     # <v> 缓存值
        r'(\s*</c>)',                                            # cell 闭
        re.DOTALL,
    )

    def _sub(m):
        cell_open = m.group(1)
        f_full    = m.group(2)
        f_attrs   = m.group(3) or ''
        f_body    = m.group(4) or ''
        cell_close = m.group(6)

        # shared formula 的依赖单元格自身无公式文本，从 master 查
        if 't="shared"' in f_attrs and not f_body:
            si_m = re.search(r'si="(\d+)"', f_attrs)
            formula_text = shared_masters.get(si_m.group(1), '') if si_m else ''
        else:
            formula_text = f_body

        # 含外部链接 [N] → 保留 <v>，不改
        if re.search(r'\[\d+\]', formula_text):
            return m.group(0)

        # 本地公式 → 删 <v>，仅留 <c><f>...</f></c>
        return cell_open + f_full + cell_close

    return cell_pat.sub(_sub, sheet_xml)


def _apply_updates_to_xlsx(template_path, dest_path, updates):
    """
    复制模板到 dest_path，然后直接修改 XML 写入数值——完全不经过 openpyxl.save()。
    模板的时间轴、外部链接、图表、隐藏行列等全部原样保留。

    updates: {sheet_name: {coordinate_str: numeric_value}}
    """
    import zipfile, os, re, shutil

    shutil.copy2(str(template_path), str(dest_path))
    if not updates:
        return

    # workbook.xml + rels → sheet name 到 XML 文件路径的映射
    with zipfile.ZipFile(str(dest_path), 'r') as zf:
        wb_xml  = zf.read('xl/workbook.xml').decode('utf-8')
        wb_rels = zf.read('xl/_rels/workbook.xml.rels').decode('utf-8')

    sheet_to_file = {}
    for m in re.finditer(r'<sheet\b[^>]*\bname="([^"]+)"[^>]*\br:id="([^"]+)"', wb_xml):
        sname, rid = m.group(1), m.group(2)
        tm = re.search(rf'Id="{re.escape(rid)}"[^>]*Target="([^"]+)"', wb_rels)
        if tm:
            tgt = tm.group(1)
            if not tgt.startswith('xl/'):
                tgt = 'xl/' + tgt
            sheet_to_file[sname] = tgt

    modified = {}
    with zipfile.ZipFile(str(dest_path), 'r') as zf:
        zf_names = set(zf.namelist())
        for sname, cell_map in updates.items():
            fpath = sheet_to_file.get(sname)
            if not fpath or fpath not in zf_names:
                continue
            xml = zf.read(fpath).decode('utf-8')
            changed = False

            for coord, val in cell_map.items():
                if val is None:
                    continue
                if isinstance(val, float) and val != val:   # NaN
                    continue
                if not isinstance(val, (int, float)):
                    continue

                coord_uc = coord.upper()
                str_val  = repr(float(val)) if isinstance(val, float) else str(val)

                # 先处理自闭合标签 <c r="D5" s="1"/> → <c r="D5" s="1"><v>值</v></c>
                sc_pat = re.compile(
                    r'<c\b(?=[^>]*\br="' + re.escape(coord_uc) + r'")([^>]*)/>',
                )
                def _repl_sc(m, sv=str_val):
                    attrs = re.sub(r'\s*\bt="[^"]*"', '', m.group(1))
                    return f'<c{attrs}><v>{sv}</v></c>'

                new_xml, n = sc_pat.subn(_repl_sc, xml)
                if n:
                    xml = new_xml
                    changed = True
                else:
                    # 再处理普通标签，负向回看确保 > 前不是 /（排除自闭合）
                    pat = re.compile(
                        r'(<c\b(?=[^>]*\br="' + re.escape(coord_uc) + r'")[^>]*(?<!/)>)'
                        r'(.*?)(</c>)',
                        re.DOTALL
                    )
                    def _repl(m, sv=str_val):
                        tag = re.sub(r'\s*\bt="[^"]*"', '', m.group(1))
                        return f'{tag}<v>{sv}</v></c>'

                    new_xml, n = pat.subn(_repl, xml)
                    if n:
                        xml = new_xml
                        changed = True
                # 模板中不存在的单元格静默跳过

            if changed:
                modified[fpath] = xml.encode('utf-8')

    # 自动重算关键步骤：对所有 sheet 清"本地公式"的 <v> 缓存
    # 不能用 fullCalcOnLoad="1"，因为模板带 4 个外部链接（含带密码的
    # 项目损益汇总-毛利以上.xlsx 以及损坏的 RecoveredExternalLink1），
    # 强制全量重算会让外部链接公式全变 0/#REF!。
    # 折中：只清"无 [N] 外部链接前缀"的本地公式缓存，Excel 打开后会自动
    # 重算这些 cell（合计/毛利%/市场投入% 等），外部链接公式保留缓存值不变。
    print("\n清除本地公式 <v> 缓存以触发 Excel 自动重算...")
    cleared_count = 0
    with zipfile.ZipFile(str(dest_path), 'r') as zf:
        for fpath in sheet_to_file.values():
            if fpath not in zf.namelist():
                continue
            cur_xml = modified.get(fpath)
            cur_xml = cur_xml.decode('utf-8') if cur_xml else zf.read(fpath).decode('utf-8')
            new_xml = _clear_local_formula_v_cache(cur_xml)
            if new_xml != cur_xml:
                modified[fpath] = new_xml.encode('utf-8')
                cleared_count += 1
    print(f"  已处理 {cleared_count} 个 sheet")

    # 修正外部链接相对路径 → 绝对 file:// URI
    # 模板里的相对路径是相对于模板所在目录的，复制到其他目录后相对路径会失效
    # 统一转成绝对 file:// URI，确保输出到任意目录都能正确打开链接
    template_dir = os.path.dirname(os.path.abspath(str(template_path)))
    with zipfile.ZipFile(str(dest_path), 'r') as zf:
        for name in zf.namelist():
            if 'externalLinks/_rels/' not in name or not name.endswith('.rels'):
                continue
            xml = zf.read(name).decode('utf-8')
            def _fix_target(m, _tdir=template_dir):
                target = m.group(1)
                # 已是绝对路径或特殊值则跳过
                if target.startswith('file://') or target.startswith('http') or 'Recovered' in target:
                    return m.group(0)
                abs_path = os.path.normpath(os.path.join(_tdir, target))
                uri = 'file://' + abs_path.replace('\\', '/')
                return m.group(0).replace(f'"{target}"', f'"{uri}"')
            new_xml = re.sub(r'Target="([^"]+)"', _fix_target, xml)
            if new_xml != xml:
                modified[name] = new_xml.encode('utf-8')
                print(f'  外部链接已修正: {name}')

    if not modified:
        return

    tmp = str(dest_path) + '._upd'
    with zipfile.ZipFile(str(dest_path), 'r') as zf:
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as nz:
            for item in zf.infolist():
                if item.filename == 'xl/calcChain.xml':
                    continue  # 删除旧计算链，强制 Excel 重算所有公式
                data = modified.get(item.filename)
                nz.writestr(item, data if data is not None else zf.read(item.filename))
    os.replace(tmp, str(dest_path))
    total = sum(len(v) for v in updates.values())
    print(f'  直接写入完成，共更新 {total:,} 个单元格')


def write_cell_keep_hyperlink(cell, value):
    """写入数值，保留超链接。公式单元格也允许覆盖（值会在最终直接写入 XML 时生效）。"""
    h = cell.hyperlink
    cell.value = value
    if h is not None:
        nh = copy(h)
        nh.ref = cell.coordinate
        cell.hyperlink = nh


def load_and_build_source_data():
    """从 DuckDB 直接加载数据并构建与第一步输出相同的 source_data 结构"""
    import duckdb
    print("\n从 DuckDB 加载数据...")
    con = duckdb.connect(DUCKDB_PATH, read_only=True)
    df = con.execute("SELECT * FROM data").df()
    con.close()
    print(f"   共 {len(df):,} 行")

    # 保留数据口径为"管报调整"的行，参与后续汇总计算
    if '数据口径' in df.columns:
        adjust_count = (df['数据口径'] == '管报调整').sum()
        print(f"   保留'管报调整'数据 {adjust_count:,} 行")

    df['月份_dt'] = pd.to_datetime(df['月份'], errors='coerce')

    source_dict = {}

    for game in df['三级游戏名称'].dropna().unique():
        game_df = df[df['三级游戏名称'] == game].copy()
        if game_df.empty:
            continue

        is_domestic = False
        ds = game_df['是否国服'].dropna()
        if not ds.empty:
            is_domestic = (ds.iloc[0] == '是')

        # 按月份聚合直接科目
        months = sorted(game_df['月份_dt'].dropna().unique())
        month_strs = [str(m) for m in months]

        # pivot: index=考核科目, columns=月份_dt, values=数值（除以万）
        pivot = (
            game_df.groupby(['考核科目', '月份_dt'])['数值']
            .sum()
            .unstack(fill_value=0)
        ) / UNIT_FACTOR

        def get_vals(metric):
            if metric in pivot.index:
                row = pivot.loc[metric]
                return [float(row.get(m, 0)) for m in months]
            return [0.0] * len(months)

        metric_data = {m: get_vals(m) for m in pivot.index.tolist()}

        def mv(metric, i):
            return metric_data.get(metric, [0.0] * len(months))[i] if i < len(months) else 0.0

        # 活跃天数：按月统计不同日期数
        active_days = []
        for m in months:
            sub = game_df[(game_df['考核科目'] == '活跃账号') & (game_df['月份_dt'] == m)]
            active_days.append(int(sub['日期'].nunique()) if not sub.empty else 0)

        # HC天数：正式HC 不同日期数
        hc_days = []
        for m in months:
            sub = game_df[(game_df['考核科目'] == '正式HC') & (game_df['月份_dt'] == m)]
            hc_days.append(int(sub['日期'].nunique()) if not sub.empty else 0)

        # 衍生科目计算
        def ch_income(i):   return mv('收入', i) + mv('渠道成本', i)
        def cp_income(i):   return mv('收入', i) + mv('CP成本', i)
        def market(i):      return mv('营销费用', i) + mv('买量成本', i)
        def tax(i):
            if not is_domestic:
                return 0.0
            return -sum(mv(s, i) for s in TAX_SUBJECTS) * 0.0072
        def gross(i):       return sum(mv(s, i) for s in TAX_SUBJECTS) + tax(i)
        def dau(i):         return mv('活跃账号', i) / active_days[i] if active_days[i] else None
        def formal(i):      return mv('正式HC', i) / hc_days[i] if hc_days[i] else None
        def outsource(i):   return mv('外包HC', i) / hc_days[i] if hc_days[i] else None
        def service(i):     return mv('客服HC', i) / hc_days[i] if hc_days[i] else None
        def hc_total(i):
            f = formal(i) or 0; o = outsource(i) or 0; s = service(i) or 0
            return f + o + s
        def project_profit(i):
            return gross(i) + mv('研发成本', i) + mv('发行人力', i)

        rows = []
        # Row 0: 游戏名称标题行
        rows.append([game] + month_strs)
        # Row 1: 日期标题行（与 month_strs 相同，update_template_data 用于列匹配）
        rows.append([None] + month_strs)

        # 直接科目
        for metric, vals in metric_data.items():
            rows.append([metric] + list(vals))

        # 衍生科目
        n = len(months)
        rows += [
            ['渠道分成后收入'] + [ch_income(i) for i in range(n)],
            ['CP收入']        + [cp_income(i) for i in range(n)],
            ['市场投入']       + [market(i)    for i in range(n)],
            ['税金']           + [tax(i)       for i in range(n)],
            ['发行毛利']       + [gross(i)     for i in range(n)],
            ['毛利%']          + [
                gross(i) / mv('流水', i) if mv('流水', i) else None for i in range(n)],
            ['市场投入%']      + [
                market(i) / mv('流水', i) if mv('流水', i) else 0 for i in range(n)],
            ['活跃天数']       + active_days,
            ['DAU']            + [dau(i) for i in range(n)],
            ['HC天数']         + hc_days,
            ['正式']           + [formal(i)    for i in range(n)],
            ['外包']           + [outsource(i) for i in range(n)],
            ['客服']           + [service(i)   for i in range(n)],
            ['发行HC']         + [hc_total(i)  for i in range(n)],
            ['项目利润']       + [project_profit(i) for i in range(n)],
            ['项目利润%']      + [
                project_profit(i) / mv('流水', i) if mv('流水', i) else None for i in range(n)],
            # 汇总行（合计/项目累计/总计），作为回退匹配目标
            ['合计']           + [gross(i) for i in range(n)],
            ['项目累计']       + [gross(i) for i in range(n)],
            ['总计']           + [gross(i) for i in range(n)],
        ]

        source_dict[game] = pd.DataFrame(rows)
        print(f"   构建完成: {game}（{n} 个月份，{len(rows)} 行）")

    return source_dict

def update_template_data(output_file, template_data, source_data, desktop_file):
    """更新模板数据"""
    try:
        if any(x is None for x in [output_file, template_data, source_data]):
            return

        print("\n开始更新模板数据...")
        # 使用 data_only=False 确保保留公式
        template_file = Path('/Users/yuqingchen/Desktop/LX系统化/输入/报表模板/考核月报-海燕格式.xlsx')
        # 加载模板（不加载 output_file 副本），只用于内存计算，不会 save
        wb = openpyxl.load_workbook(str(template_file), data_only=False)
        
        for sheet_name, df_template in template_data.items():
            print(f"\n处理sheet: {sheet_name}")
            ws = wb[sheet_name]
            
            # 获取第一列和第二列的值（筛选条件）
            sheet_filter = df_template.iloc[:, 0]  # 第一列对应数据源sheet名
            col_filter = df_template.iloc[:, 1]    # 第二列对应数据源第一列

            row_filter = df_template.iloc[0, :]
            
            # 遍历每个单元格
            for row_idx in range(2, len(df_template)):  # 从第三行开始，因为第一二行是标题
                sheet_name_filter = str(sheet_filter.iloc[row_idx]).strip()
                col_value_filter = str(col_filter.iloc[row_idx]).strip()
                
                if sheet_name_filter == 'nan' or col_value_filter == 'nan':
                    continue
                
                if sheet_name_filter not in source_data:
                    continue
                    
                df_source = source_data[sheet_name_filter]

                # （已移除调试打印）
                
                for col_idx in range(2, len(df_template.columns)):  # 从第三列开始
                    header_raw = row_filter.iloc[col_idx]
                    if header_raw is None or str(header_raw).strip() == 'nan':
                        continue
                    # 统一转成 YYYY-MM 做年月匹配
                    # row0 的日期存为 Excel 序列整数（如 45748=2025-04-01），需先转换
                    try:
                        if isinstance(header_raw, (int, float)) and 40000 < header_raw < 60000:
                            header_ym = (pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(header_raw))).strftime('%Y-%m')
                        else:
                            header_ym = pd.to_datetime(header_raw).strftime('%Y-%m')
                    except Exception:
                        header_ym = str(header_raw).strip()

                    # 在数据源中查找匹配的列（source row1 也归一化为 YYYY-MM）
                    matching_cols = []
                    for source_col in range(df_source.shape[1]):
                        src_val = df_source.iloc[1, source_col]
                        try:
                            src_ym = pd.to_datetime(src_val).strftime('%Y-%m')
                        except Exception:
                            src_ym = str(src_val).strip()
                        if src_ym == header_ym:
                            matching_cols.append(source_col)
                    
                    # （已移除调试打印）

                    if not matching_cols:
                        continue
                        
                    # 在匹配的列中查找对应的行
                    for matching_col in matching_cols:
                        matching_rows = []
                        for source_row in range(df_source.shape[0]):
                            if str(df_source.iloc[source_row, 0]).strip() == col_value_filter:
                                matching_rows.append(source_row)
                        
                        # 回退逻辑：如果模板第二列等于来源sheet名（如“StarG韩国”）但未找到同名行，尝试匹配汇总行
                        if not matching_rows and col_value_filter == sheet_name_filter:
                            fallback_keys = ['合计', '项目累计', '总计']
                            try:
                                first_col_series = df_source.iloc[:, 0].astype(str).str.strip()
                                for key in fallback_keys:
                                    cand_rows = list(first_col_series[first_col_series == key].index)
                                    if cand_rows:
                                        matching_rows = cand_rows
                                        break
                            except Exception as _:
                                pass

                        if matching_rows:
                            # 获取最后一个匹配行的值
                            value = df_source.iloc[matching_rows[-1], matching_col]
                            if pd.notna(value):
                                # 检查目标单元格是否有公式，如果有则不覆盖
                                target_cell = ws.cell(row=row_idx + 1, column=col_idx + 1)
                                write_cell_keep_hyperlink(target_cell, value)
                                break
                        else:
                            # 二次回退：当模板第二列等于sheet名（如StarG韩国）且没有找到行时，直接取该列最后一个非空值
                            if col_value_filter == sheet_name_filter:
                                try:
                                    col_series = df_source.iloc[:, matching_col]
                                    # 跳过前两行（通常为标题行），从下往上找第一个非空
                                    for idx in range(len(col_series) - 1, 1, -1):
                                        val = col_series.iloc[idx]
                                        if pd.notna(val):
                                            target_cell = ws.cell(row=row_idx + 1, column=col_idx + 1)
                                            write_cell_keep_hyperlink(target_cell, val)
                                            break
                                except Exception as _:
                                    pass
                        
        # 从内存工作簿收集所有数字更新（排除公式字符串和 None）
        print("\n收集单元格更新...")
        cell_updates = {}
        for sname in wb.sheetnames:
            ws_iter = wb[sname]
            sheet_upd = {}
            for row in ws_iter.iter_rows():
                for cell in row:
                    v = cell.value
                    if isinstance(v, (int, float)) and not (isinstance(v, float) and v != v):
                        sheet_upd[cell.coordinate] = v
            if sheet_upd:
                cell_updates[sname] = sheet_upd
        wb.close()

        # 直接写入模板副本（不经过 openpyxl.save，完整保留时间轴/外部链接/图表）
        print(f"\n写入到输出文件: {output_file}")
        _apply_updates_to_xlsx(template_file, output_file, cell_updates)

        print(f"\n写入到桌面文件: {desktop_file}")
        _apply_updates_to_xlsx(template_file, desktop_file, cell_updates)

        # 清除macOS扩展属性
        try:
            subprocess.run(['xattr', '-c', str(output_file)], check=False, capture_output=True)
            subprocess.run(['xattr', '-c', str(desktop_file)], check=False, capture_output=True)
            print("已清除macOS扩展属性（包括quarantine）")
        except Exception as e:
            print(f"清除扩展属性失败（可忽略）：{e}")
        
        print("\n模板数据更新完成")
        
    except Exception as e:
        print(f"更新模板数据时发生错误：{str(e)}")
        import traceback
        print(traceback.format_exc())

def main():
    print("开始处理月报数据...")
    
    # 读取模板
    output_file, template_data, desktop_file = read_template_data()
    
    # 读取数据源
    source_data = load_and_build_source_data()
    
    # 更新数据
    if all(x is not None for x in [output_file, template_data, source_data]):
        update_template_data(output_file, template_data, source_data, desktop_file)
        print("\n✅ 数据已保存到：")
        print(f"1. {output_file}")
        print(f"2. {desktop_file}")
    else:
        print("\n❌ 处理失败：部分数据读取失败")

if __name__ == "__main__":
    main()
