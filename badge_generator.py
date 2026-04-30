#!/usr/bin/env python3
"""桌牌和工牌自动生成器 - 从Excel读取员工数据，批量生成可打印的高清图片"""

import os
import sys
import openpyxl
from PIL import Image, ImageDraw, ImageFont
import click


class BadgeGenerator:
    """桌牌和工牌生成器类"""
    
    def __init__(self):
        """初始化生成器"""
        # 默认配置
        self.desk_plate_size = (2480, 3508)  # A4尺寸，300dpi
        self.id_card_size = (1240, 874)        # 标准工牌尺寸，300dpi
        
        # 默认字体路径
        self.font_paths = {
            'title': None,
            'name': None,
            'info': None
        }
        
        # 默认颜色配置
        self.colors = {
            'name': (51, 51, 51),
            'department': (102, 102, 102),
            'position': (102, 102, 102)
        }
    
    def load_font(self, font_path, size):
        """加载字体文件"""
        try:
            if font_path and os.path.exists(font_path):
                return ImageFont.truetype(font_path, size)
            else:
                # 尝试使用系统默认字体
                default_fonts = [
                    "/System/Library/Fonts/PingFang.ttc",
                    "/System/Library/Fonts/STHeiti Light.ttc",
                    "/System/Library/Fonts/Arial.ttf",
                    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
                ]
                for default_path in default_fonts:
                    if os.path.exists(default_path):
                        return ImageFont.truetype(default_path, size)
                # 如果都找不到，使用默认字体
                return ImageFont.load_default()
        except Exception as e:
            print(f"字体加载失败: {e}，使用默认字体")
            return ImageFont.load_default()
    
    def read_excel(self, excel_path):
        """
        读取Excel文件，返回员工数据列表
        
        期望的Excel格式：
        - 第一行为表头：姓名、部门、职位、证件照路径（可选）
        - 后续行为员工数据
        """
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"Excel文件不存在: {excel_path}")
        
        wb = openpyxl.load_workbook(excel_path)
        sheet = wb.active
        
        # 读取表头
        headers = []
        for cell in sheet[1]:
            if cell.value:
                headers.append(cell.value.strip())
            else:
                headers.append("")
        
        # 确定列映射
        col_map = {}
        for idx, header in enumerate(headers):
            header_lower = header.lower() if header else ""
            if "姓名" in header_lower or "name" in header_lower:
                col_map["name"] = idx
            elif "部门" in header_lower or "department" in header_lower:
                col_map["department"] = idx
            elif "职位" in header_lower or "position" in header_lower:
                col_map["position"] = idx
            elif "照片" in header_lower or "证件照" in header_lower or "photo" in header_lower:
                col_map["photo"] = idx
        
        if "name" not in col_map:
            raise ValueError("Excel中未找到'姓名'列，请检查表头格式")
        
        # 读取员工数据
        employees = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            employee = {}
            for key, idx in col_map.items():
                if idx < len(row) and row[idx] is not None:
                    employee[key] = str(row[idx]).strip()
                else:
                    employee[key] = ""
            
            # 至少需要姓名
            if employee.get("name"):
                employees.append(employee)
        
        return employees
    
    def create_desk_plate(self, employee, template_path=None):
        """
        创建桌牌
        
        Args:
            employee: 员工数据字典，包含name, department, position等
            template_path: 背景模板图片路径（可选）
        
        Returns:
            PIL.Image对象
        """
        if template_path and os.path.exists(template_path):
            # 使用自定义模板
            img = Image.open(template_path).convert("RGB")
            # 调整到标准尺寸
            img = img.resize(self.desk_plate_size, Image.Resampling.LANCZOS)
        else:
            # 创建默认白色背景
            img = Image.new("RGB", self.desk_plate_size, (255, 255, 255))
        
        draw = ImageDraw.Draw(img)
        
        # 计算中心位置
        width, height = self.desk_plate_size
        center_x = width // 2
        
        # 绘制姓名（大号字体）
        name_font = self.load_font(self.font_paths.get('name'), 300)
        name_text = employee.get("name", "")
        name_bbox = draw.textbbox((0, 0), name_text, font=name_font)
        name_width = name_bbox[2] - name_bbox[0]
        name_height = name_bbox[3] - name_bbox[1]
        
        name_x = center_x - name_width // 2
        name_y = height // 2 - name_height // 2 - 100
        
        draw.text((name_x, name_y), name_text, font=name_font, fill=self.colors['name'])
        
        # 绘制部门和职位
        info_font = self.load_font(self.font_paths.get('info'), 100)
        
        # 部门
        dept_text = employee.get("department", "")
        if dept_text:
            dept_bbox = draw.textbbox((0, 0), dept_text, font=info_font)
            dept_width = dept_bbox[2] - dept_bbox[0]
            dept_x = center_x - dept_width // 2
            dept_y = name_y + name_height + 100
            draw.text((dept_x, dept_y), dept_text, font=info_font, fill=self.colors['department'])
        
        # 职位
        pos_text = employee.get("position", "")
        if pos_text:
            pos_bbox = draw.textbbox((0, 0), pos_text, font=info_font)
            pos_width = pos_bbox[2] - pos_bbox[0]
            pos_x = center_x - pos_width // 2
            pos_y = dept_y + 150 if dept_text else name_y + name_height + 100
            draw.text((pos_x, pos_y), pos_text, font=info_font, fill=self.colors['position'])
        
        return img
    
    def create_id_card(self, employee, template_path=None):
        """
        创建工牌
        
        Args:
            employee: 员工数据字典，包含name, department, position, photo等
            template_path: 背景模板图片路径（可选）
        
        Returns:
            PIL.Image对象
        """
        if template_path and os.path.exists(template_path):
            # 使用自定义模板
            img = Image.open(template_path).convert("RGB")
            # 调整到标准尺寸
            img = img.resize(self.id_card_size, Image.Resampling.LANCZOS)
        else:
            # 创建默认白色背景
            img = Image.new("RGB", self.id_card_size, (255, 255, 255))
            # 添加简单边框
            draw = ImageDraw.Draw(img)
            draw.rectangle([(20, 20), (self.id_card_size[0]-20, self.id_card_size[1]-20)], 
                           outline=(200, 200, 200), width=5)
        
        draw = ImageDraw.Draw(img)
        width, height = self.id_card_size
        
        # 处理照片
        photo_x = width // 4
        photo_y = height // 4
        photo_size = (height // 2, height // 2)
        
        photo_path = employee.get("photo", "")
        if photo_path and os.path.exists(photo_path):
            try:
                photo = Image.open(photo_path).convert("RGB")
                # 裁剪并调整大小
                photo = photo.resize(photo_size, Image.Resampling.LANCZOS)
                # 粘贴照片
                img.paste(photo, (photo_x, photo_y))
            except Exception as e:
                print(f"照片加载失败: {e}")
        
        # 绘制文字信息（在照片右侧）
        info_start_x = width // 2
        info_start_y = height // 4
        
        # 姓名
        name_font = self.load_font(self.font_paths.get('name'), 80)
        name_text = employee.get("name", "")
        draw.text((info_start_x, info_start_y), name_text, font=name_font, fill=self.colors['name'])
        
        # 部门
        dept_font = self.load_font(self.font_paths.get('info'), 50)
        dept_text = employee.get("department", "")
        draw.text((info_start_x, info_start_y + 120), dept_text, font=dept_font, fill=self.colors['department'])
        
        # 职位
        pos_text = employee.get("position", "")
        draw.text((info_start_x, info_start_y + 200), pos_text, font=dept_font, fill=self.colors['position'])
        
        return img
    
    def generate_all(self, excel_path, output_dir, template_path=None, card_type="both"):
        """
        批量生成所有员工的桌牌和/或工牌
        
        Args:
            excel_path: Excel文件路径
            output_dir: 输出目录
            template_path: 模板图片路径（可选）
            card_type: 生成类型，可选值：desk, id, both
        """
        # 读取员工数据
        print(f"正在读取Excel文件: {excel_path}")
        employees = self.read_excel(excel_path)
        print(f"成功读取 {len(employees)} 名员工数据")
        
        # 创建输出目录
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 批量生成
        for idx, employee in enumerate(employees, 1):
            name = employee.get("name", f"员工{idx}")
            print(f"正在生成: {name} ({idx}/{len(employees)})")
            
            try:
                if card_type in ["desk", "both"]:
                    # 生成桌牌
                    desk_plate = self.create_desk_plate(employee, template_path)
                    desk_output_path = os.path.join(output_dir, f"{name}_桌牌.jpg")
                    desk_plate.save(desk_output_path, "JPEG", quality=95, dpi=(300, 300))
                
                if card_type in ["id", "both"]:
                    # 生成工牌
                    id_card = self.create_id_card(employee, template_path)
                    id_output_path = os.path.join(output_dir, f"{name}_工牌.jpg")
                    id_card.save(id_output_path, "JPEG", quality=95, dpi=(300, 300))
                
            except Exception as e:
                print(f"生成 {name} 时出错: {e}")
        
        print(f"\n生成完成！所有图片已保存到: {output_dir}")
        print(f"共生成 {len(employees)} 名员工的{'桌牌和工牌' if card_type == 'both' else card_type}")


@click.command()
@click.option('--excel', '-e', required=True, help='Excel文件路径，包含员工数据')
@click.option('--output', '-o', default='output', help='输出目录（默认: output）')
@click.option('--template', '-t', help='背景模板图片路径（可选）')
@click.option('--type', '-c', type=click.Choice(['desk', 'id', 'both']), default='both',
              help='生成类型: desk（桌牌）, id（工牌）, both（两者都生成，默认）')
def main(excel, output, template, type):
    """桌牌和工牌自动生成器 - 从Excel读取员工数据，批量生成可打印的高清图片
    
    使用示例:
      python badge_generator.py -e 员工名单.xlsx
      python badge_generator.py -e 员工名单.xlsx -o my_output -t template.jpg
      python badge_generator.py -e 员工名单.xlsx -c desk
    """
    try:
        generator = BadgeGenerator()
        generator.generate_all(excel, output, template, type)
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
