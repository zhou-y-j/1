import numpy as np
import pandas as pd
from pathlib import Path
from python_calamine import CalamineWorkbook


def summarize_accounts_by_month(df):
    """
    统计科目名称种类并计算借贷方按月汇总，补齐12个月数据，保留项目列，并按项目和金额排序

    参数:
        df (DataFrame): 包含['日期', '科目名称', '项目', '借方', '贷方']列的DataFrame

    返回:
        DataFrame: 透视后的汇总表（科目和项目为行，补齐的12个月为列），按项目和金额排序
    """
    # 数据预处理
    if df.empty:
        raise ValueError("输入DataFrame为空，请检查数据源")

    df = df.dropna(how='all')
    df = df[df['日期'].astype(str).str.strip().ne('')]

    if df.empty:
        raise ValueError("清洗后DataFrame为空，没有有效数据")

    df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
    df = df.dropna(subset=['日期'])

    if df.empty:
        raise ValueError("日期转换后没有有效数据")

    try:
        year = df['日期'].dt.year.iloc[0]
    except IndexError:
        raise ValueError("无法获取有效年份，请检查日期列")

    df['借方'] = pd.to_numeric(df['借方'], errors='coerce').fillna(0)
    df['贷方'] = pd.to_numeric(df['贷方'], errors='coerce').fillna(0)

    # 生成完整月份列表
    all_months = [pd.Period(f'{year}-{m:02d}', freq='M') for m in range(1, 13)]

    # 合并借贷方（借方转为负数）
    df['金额'] = df.apply(lambda x: -x['借方'] if x['借方'] != 0 else x['贷方'], axis=1)
    df['年月'] = df['日期'].dt.to_period('M')

    # 处理项目列
    if '项目' not in df.columns:
        df['项目'] = ''
    df['项目'] = df['项目'].fillna('')

    # 创建透视表
    pivot_df = df.pivot_table(
        index=['项目', '科目名称'],  # 改为项目在前，便于后续排序
        columns='年月',
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 补齐12个月
    for month in all_months:
        if month not in pivot_df.columns:
            pivot_df[month] = 0

    # 重新排序列（项目+科目名称 + 1-12月）
    month_columns = [col for col in pivot_df.columns if isinstance(col, pd.Period)]
    other_columns = [col for col in pivot_df.columns if not isinstance(col, pd.Period)]
    pivot_df = pivot_df[other_columns + sorted(month_columns, key=lambda x: x.month)]

    # 计算总计列（绝对值总和，用于排序）
    numeric_cols = [col for col in pivot_df.columns if isinstance(col, pd.Period)]
    pivot_df['总金额'] = pivot_df[numeric_cols].abs().sum(axis=1)

    # 按项目和金额大小排序
    pivot_df = pivot_df.sort_values(by=['项目', '总金额'], ascending=[True, False])

    # 删除临时排序用的总金额列
    pivot_df = pivot_df.drop(columns=['总金额'])

    # 重新计算实际总计列（考虑正负值）
    pivot_df['总计'] = pivot_df[numeric_cols].sum(axis=1)

    return pivot_df


if __name__ == '__main__':
    pd.set_option('display.max_rows', None)  # 显示所有行

    p = r'C:\Users\zyj\Downloads\核算项目明细账_项目_202501-202510_湖北启煋物业管理有限公司_20251201.xls'

    sheet_names = CalamineWorkbook.from_path(p).sheet_names

    all_sheet_df = [
        pd.read_excel(
            p, engine='calamine', header=2, sheet_name=sheet_name,
        ).assign(项目=sheet_name)  # 添加Sheet名称列
        for sheet_name in sheet_names
        if sheet_name not in ['项目核算项目明细账汇总', '封面', '横向封面']
    ]

    df_all = []
    for _df in all_sheet_df:
        _df = _df[
            _df['凭证字号'].notna()
            & ~_df['摘要'].str.contains('月  结转损益', na=False)
        ]
        if _df.empty:
            continue
        df_all.append(summarize_accounts_by_month(_df))

    df_all = pd.concat(df_all)
    df_all.to_excel(r'./1.xlsx')

