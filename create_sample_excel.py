#!/usr/bin/env python3
"""创建示例Excel文件，包含10名新员工数据"""

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


def create_sample_excel():
    """创建包含10名新员工数据的Excel文件"""
    wb = Workbook()
    ws = wb.active
    ws.title = "新员工名单"
    
    # 设置表头
    headers = ["姓名", "部门", "职位", "证件照路径"]
    header_font = Font(bold=True, size=12)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font_white = Font(bold=True, size=12, color="FFFFFF")
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # 设置列宽
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 30
    
    # 10名新员工数据
    employees = [
        {"姓名": "张伟", "部门": "技术部", "职位": "高级工程师", "照片": ""},
        {"姓名": "李娜", "部门": "市场部", "职位": "市场经理", "照片": ""},
        {"姓名": "王强", "部门": "人事部", "职位": "人事专员", "照片": ""},
        {"姓名": "刘芳", "部门": "财务部", "职位": "财务主管", "照片": ""},
        {"姓名": "陈明", "部门": "技术部", "职位": "前端工程师", "照片": ""},
        {"姓名": "赵丽", "部门": "市场部", "职位": "品牌专员", "照片": ""},
        {"姓名": "孙鹏", "部门": "运营部", "职位": "运营经理", "照片": ""},
        {"姓名": "周婷", "部门": "设计部", "职位": "UI设计师", "照片": ""},
        {"姓名": "吴刚", "部门": "技术部", "职位": "后端工程师", "照片": ""},
        {"姓名": "郑雪", "部门": "客服部", "职位": "客服主管", "照片": ""}
    ]
    
    # 填充员工数据
    for row_idx, employee in enumerate(employees, 2):
        ws.cell(row=row_idx, column=1, value=employee["姓名"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=2, value=employee["部门"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=3, value=employee["职位"]).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=4, value=employee["照片"]).alignment = Alignment(horizontal="center")
    
    # 添加边框
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for row in ws.iter_rows(min_row=1, max_row=len(employees)+1, min_col=1, max_col=len(headers)):
        for cell in row:
            cell.border = thin_border
    
    # 保存文件
    excel_path = "新员工名单.xlsx"
    wb.save(excel_path)
    print(f"示例Excel文件已创建: {excel_path}")
    print(f"包含 {len(employees)} 名新员工数据")
    
    # 打印数据预览
    print("\n数据预览:")
    print("-" * 80)
    print(f"{'姓名':<10} {'部门':<12} {'职位':<12}")
    print("-" * 80)
    for emp in employees:
        print(f"{emp['姓名']:<10} {emp['部门']:<12} {emp['职位']:<12}")
    print("-" * 80)
    
    return excel_path


if __name__ == "__main__":
    create_sample_excel()
