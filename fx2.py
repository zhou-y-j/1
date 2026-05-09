import pd
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl import Workbook
from openpyxl.styles import Alignment


def summarize_and_export_to_excel(df, output_file):
    """
    汇总数据并导出到Excel，合并相同项目单元格

    参数:
        df (DataFrame): 包含['日期', '科目名称', '项目', '借方', '贷方']列的DataFrame
        output_file (str): 输出Excel文件路径
    """
    # 1. 执行汇总计算
    summary_df = summarize_accounts_by_month(df)

    # 2. 创建Excel工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "月度汇总"

    # 3. 写入数据
    for r in dataframe_to_rows(summary_df, index=False, header=True):
        ws.append(r)

    # 4. 合并相同项目单元格
    start_row = 2  # 数据从第2行开始（第1行是标题）
    current_value = None
    merge_start = start_row

    for i, row in enumerate(ws.iter_rows(min_row=start_row, max_row=ws.max_row, min_col=2, max_col=2), start_row):
        cell_value = row[0].value  # 项目列是第2列(B列)

        if cell_value == current_value:
            continue
        else:
            if i > merge_start:
                ws.merge_cells(f"B{merge_start}:B{i - 1}")
                # 设置垂直居中
                for row in ws.iter_rows(min_row=merge_start, max_row=i - 1, min_col=2, max_col=2):
                    for cell in row:
                        cell.alignment = Alignment(vertical='center')
            current_value = cell_value
            merge_start = i

    # 处理最后一组相同值
    if ws.max_row >= merge_start:
        ws.merge_cells(f"B{merge_start}:B{ws.max_row}")
        for row in ws.iter_rows(min_row=merge_start, max_row=ws.max_row, min_col=2, max_col=2):
            for cell in row:
                cell.alignment = Alignment(vertical='center')

    # 5. 设置列宽和标题样式
    ws.column_dimensions['A'].width = 15  # 科目名称列宽
    ws.column_dimensions['B'].width = 20  # 项目列宽
    for col in range(3, ws.max_column + 1):
        ws.column_dimensions[chr(64 + col)].width = 12  # 月份列宽

    # 标题行加粗
    for cell in ws[1]:
        cell.font = cell.font.copy(bold=True)

    # 6. 保存Excel文件
    wb.save(output_file)
    print(f"结果已保存到: {output_file}")


# 使用示例
if __name__ == "__main__":
    # 示例数据
    data = {
        '日期': ['2025-04-30', '2025-04-30', '2025-05-15', '2025-05-20', '2025-06-10', '2025-06-15'],
        '科目名称': ['办公费', '差旅费', '办公费', '招待费', '差旅费', '办公费'],
        '项目': ['项目A', '项目B', '项目A', '项目C', '项目B', '项目A'],
        '借方': [1000, 1500, 800, 2000, 1200, 500],
        '贷方': [0, 0, 500, 0, 300, 200]
    }
    df = pd.DataFrame(data)

    # 调用函数导出Excel
    summarize_and_export_to_excel(df, "财务月度汇总.xlsx")
