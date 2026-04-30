#!/usr/bin/env python3
"""桌牌和工牌自动生成器 - 从Excel读取员工数据，批量生成可打印的高清图片"""

import os
import sys
import re
from pathlib import Path
import openpyxl
from PIL import Image, ImageDraw, ImageFont
import click


class BadgeGenerator:
    """桌牌和工牌生成器类"""
    
    def __init__(self):
        """初始化生成器"""
        # 默认配置
        self.desk_plate_default_size = (2480, 3508)  # A4尺寸，300dpi
        self.id_card_default_size = (1240, 874)        # 标准工牌尺寸，300dpi
        
        # 定位配置（使用相对比例 0.0 - 1.0）
        self.desk_plate_positions = {
            'name': {'x': 0.5, 'y': 0.40, 'font_size': 300},
            'department': {'x': 0.5, 'y': 0.55, 'font_size': 100},
            'position': {'x': 0.5, 'y': 0.65, 'font_size': 100}
        }
        
        self.id_card_positions = {
            'photo': {'x': 0.25, 'y': 0.5, 'size_ratio': 0.4},
            'name': {'x': 0.6, 'y': 0.35, 'font_size': 80},
            'department': {'x': 0.6, 'y': 0.50, 'font_size': 50},
            'position': {'x': 0.6, 'y': 0.60, 'font_size': 50},
            'name_no_photo': {'x': 0.5, 'y': 0.35, 'font_size': 80},
            'department_no_photo': {'x': 0.5, 'y': 0.50, 'font_size': 50},
            'position_no_photo': {'x': 0.5, 'y': 0.60, 'font_size': 50}
        }
        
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
    
    def sanitize_filename(self, filename):
        """过滤文件名中的非法字符"""
        if not filename:
            return "unknown"
        # 移除或替换非法字符
        invalid_chars = r'[\\/:*?"<>|]'
        sanitized = re.sub(invalid_chars, '_', filename)
        # 移除控制字符
        sanitized = re.sub(r'[\x00-\x1f\x7f-\x9f]', '', sanitized)
        # 确保文件名不为空
        if not sanitized.strip():
            return "unknown"
        return sanitized.strip()
    
    def resolve_path(self, path_str, base_dir=None):
        """解析文件路径，支持相对路径"""
        if not path_str:
            return None
        
        path = Path(path_str)
        
        # 如果是绝对路径，直接返回
        if path.is_absolute():
            return path if path.exists() else None
        
        # 处理相对路径
        if base_dir:
            base_path = Path(base_dir)
            # 首先尝试相对于base_dir
            full_path = base_path / path
            if full_path.exists():
                return full_path
        
        # 尝试相对于当前工作目录
        if path.exists():
            return path
        
        # 尝试相对于脚本所在目录
        script_dir = Path(__file__).parent
        full_path = script_dir / path
        if full_path.exists():
            return full_path
        
        return None
    
    def load_font(self, font_path, size):
        """加载字体文件"""
        try:
            if font_path and os.path.exists(font_path):
                return ImageFont.truetype(font_path, size)
            else:
                default_fonts = [
                    "/System/Library/Fonts/PingFang.ttc",
                    "/System/Library/Fonts/STHeiti Light.ttc",
                    "/System/Library/Fonts/Arial.ttf",
                    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
                ]
                for default_path in default_fonts:
                    if os.path.exists(default_path):
                        return ImageFont.truetype(default_path, size)
                return ImageFont.load_default()
        except Exception as e:
            print(f"字体加载失败: {e}，使用默认字体")
            return ImageFont.load_default()
    
    def read_excel(self, excel_path):
        """读取Excel文件，返回员工数据列表"""
        resolved_path = self.resolve_path(excel_path)
        if not resolved_path:
            raise FileNotFoundError(f"Excel文件不存在: {excel_path}")
        
        wb = openpyxl.load_workbook(str(resolved_path))
        sheet = wb.active
        
        headers = []
        for cell in sheet[1]:
            if cell.value:
                headers.append(cell.value.strip())
            else:
                headers.append("")
        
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
        
        employees = []
        excel_dir = Path(resolved_path).parent
        
        for row in sheet.iter_rows(min_row=2, values_only=True):
            employee = {}
            for key, idx in col_map.items():
                if idx < len(row) and row[idx] is not None:
                    value = str(row[idx]).strip()
                    if key == "photo":
                        photo_path = self.resolve_path(value, str(excel_dir))
                        employee[key] = str(photo_path) if photo_path else ""
                    else:
                        employee[key] = value
                else:
                    employee[key] = ""
            
            if employee.get("name"):
                employees.append(employee)
        
        return employees
    
    def scale_and_center_photo(self, photo, target_width, target_height):
        """
        按比例缩放照片并居中放置
        """
        original_width, original_height = photo.size
        
        # 计算缩放比例
        width_ratio = target_width / original_width
        height_ratio = target_height / original_height
        scale_ratio = min(width_ratio, height_ratio)
        
        # 计算新尺寸
        new_width = int(original_width * scale_ratio)
        new_height = int(original_height * scale_ratio)
        
        # 缩放图片（保持比例）
        scaled_photo = photo.resize((new_width, new_height), Image.Resampling.LANCZOS)
        
        # 计算居中位置
        x_offset = (target_width - new_width) // 2
        y_offset = (target_height - new_height) // 2
        
        return scaled_photo, x_offset, y_offset
    
    def create_default_template(self, card_type):
        """
        创建内置模板
        """
        if card_type == "desk":
            # 桌牌模板 - 简洁商务风格
            width, height = self.desk_plate_default_size
            img = Image.new("RGB", (width, height), (255, 255, 255))
            draw = ImageDraw.Draw(img)
            
            # 添加顶部装饰条
            bar_height = int(height * 0.15)
            draw.rectangle([(0, 0), (width, bar_height)], fill=(41, 98, 164))
            
            # 添加底部装饰条
            bottom_bar_y = int(height * 0.85)
            draw.rectangle([(0, bottom_bar_y), (width, height)], fill=(230, 230, 230))
            
            # 添加边框
            border_width = 20
            draw.rectangle(
                [(border_width, border_width), (width-border_width, height-border_width)],
                outline=(200, 200, 200),
                width=border_width//2
            )
            
            return img
            
        elif card_type == "id":
            # 工牌模板 - 简洁风格
            width, height = self.id_card_default_size
            img = Image.new("RGB", (width, height), (255, 255, 255))
            draw = ImageDraw.Draw(img)
            
            # 添加顶部装饰条
            bar_height = int(height * 0.12)
            draw.rectangle([(0, 0), (width, bar_height)], fill=(41, 98, 164))
            
            # 添加边框
            border_width = 10
            draw.rectangle(
                [(border_width, border_width), (width-border_width, height-border_width)],
                outline=(200, 200, 200),
                width=border_width
            )
            
            return img
        
        return None
    
    def draw_text_centered(self, draw, text, font, fill, center_x, center_y):
        """
        在指定位置居中绘制文字
        """
        if not text:
            return None
        
        bbox = draw.textbbox((0, 0), text, font=font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]
        
        x = center_x - text_width // 2
        y = center_y - text_height // 2
        
        draw.text((x, y), text, font=font, fill=fill)
        
        return (x, y, text_width, text_height)
    
    def create_desk_plate(self, employee, template_path=None, use_builtin_template=True):
        """
        创建桌牌
        
        Args:
            employee: 员工数据字典
            template_path: 背景模板图片路径
            use_builtin_template: 是否使用内置模板
        
        Returns:
            PIL.Image对象
        """
        # 确定使用哪个模板
        resolved_template = None
        if template_path:
            resolved_template = self.resolve_path(template_path)
        
        if resolved_template:
            # 使用用户提供的模板
            img = Image.open(str(resolved_template)).convert("RGB")
        elif use_builtin_template:
            # 使用内置模板
            img = self.create_default_template("desk")
        else:
            # 使用默认白色背景
            img = Image.new("RGB", self.desk_plate_default_size, (255, 255, 255))
        
        width, height = img.size
        draw = ImageDraw.Draw(img)
        
        # 获取定位配置（基于图片尺寸）
        positions = self.desk_plate_positions
        
        # 计算实际定位坐标
        name_x = int(width * positions['name']['x'])
        name_y = int(height * positions['name']['y'])
        name_font_size = int(height * positions['name']['font_size'] / self.desk_plate_default_size[1])
        
        dept_x = int(width * positions['department']['x'])
        dept_y = int(height * positions['department']['y'])
        dept_font_size = int(height * positions['department']['font_size'] / self.desk_plate_default_size[1])
        
        pos_x = int(width * positions['position']['x'])
        pos_y = int(height * positions['position']['y'])
        pos_font_size = int(height * positions['position']['font_size'] / self.desk_plate_default_size[1])
        
        # 绘制姓名
        name_text = employee.get("name", "")
        if name_text:
            name_font = self.load_font(self.font_paths.get('name'), name_font_size)
            self.draw_text_centered(draw, name_text, name_font, self.colors['name'], name_x, name_y)
        
        # 绘制部门
        dept_text = employee.get("department", "")
        if dept_text:
            dept_font = self.load_font(self.font_paths.get('info'), dept_font_size)
            self.draw_text_centered(draw, dept_text, dept_font, self.colors['department'], dept_x, dept_y)
        
        # 绘制职位
        pos_text = employee.get("position", "")
        if pos_text:
            pos_font = self.load_font(self.font_paths.get('info'), pos_font_size)
            self.draw_text_centered(draw, pos_text, pos_font, self.colors['position'], pos_x, pos_y)
        
        return img
    
    def create_id_card(self, employee, template_path=None, use_builtin_template=True):
        """
        创建工牌
        
        Args:
            employee: 员工数据字典
            template_path: 背景模板图片路径
            use_builtin_template: 是否使用内置模板
        
        Returns:
            PIL.Image对象
        """
        # 确定使用哪个模板
        resolved_template = None
        if template_path:
            resolved_template = self.resolve_path(template_path)
        
        if resolved_template:
            # 使用用户提供的模板
            img = Image.open(str(resolved_template)).convert("RGB")
        elif use_builtin_template:
            # 使用内置模板
            img = self.create_default_template("id")
        else:
            # 使用默认白色背景
            img = Image.new("RGB", self.id_card_default_size, (255, 255, 255))
            # 添加简单边框
            draw = ImageDraw.Draw(img)
            draw.rectangle([(20, 20), (img.size[0]-20, img.size[1]-20)], 
                           outline=(200, 200, 200), width=5)
        
        width, height = img.size
        draw = ImageDraw.Draw(img)
        
        # 检查是否有照片
        has_photo = False
        photo_path = employee.get("photo", "")
        if photo_path:
            resolved_photo = self.resolve_path(photo_path)
            if resolved_photo:
                has_photo = True
        
        # 获取定位配置
        positions = self.id_card_positions
        
        if has_photo:
            # 有照片时的定位
            photo_x = int(width * positions['photo']['x'])
            photo_y = int(height * positions['photo']['y'])
            photo_size = int(min(width, height) * positions['photo']['size_ratio'])
            
            # 粘贴照片
            try:
                photo = Image.open(str(resolved_photo)).convert("RGB")
                # 按比例缩放并居中
                scaled_photo, x_offset, y_offset = self.scale_and_center_photo(
                    photo, photo_size, photo_size
                )
                
                # 创建临时图片用于粘贴（保持居中）
                temp_photo = Image.new("RGB", (photo_size, photo_size), (255, 255, 255))
                temp_photo.paste(scaled_photo, (x_offset, y_offset))
                
                # 计算居中位置
                paste_x = photo_x - photo_size // 2
                paste_y = photo_y - photo_size // 2
                
                img.paste(temp_photo, (paste_x, paste_y))
            except Exception as e:
                print(f"照片处理失败: {e}")
                has_photo = False
        
        # 确定文字定位
        if has_photo:
            # 有照片时，文字在右侧
            name_x = int(width * positions['name']['x'])
            name_y = int(height * positions['name']['y'])
            name_font_size = int(height * positions['name']['font_size'] / self.id_card_default_size[1])
            
            dept_x = int(width * positions['department']['x'])
            dept_y = int(height * positions['department']['y'])
            dept_font_size = int(height * positions['department']['font_size'] / self.id_card_default_size[1])
            
            pos_x = int(width * positions['position']['x'])
            pos_y = int(height * positions['position']['y'])
            pos_font_size = int(height * positions['position']['font_size'] / self.id_card_default_size[1])
        else:
            # 无照片时，文字居中
            name_x = int(width * positions['name_no_photo']['x'])
            name_y = int(height * positions['name_no_photo']['y'])
            name_font_size = int(height * positions['name_no_photo']['font_size'] / self.id_card_default_size[1])
            
            dept_x = int(width * positions['department_no_photo']['x'])
            dept_y = int(height * positions['department_no_photo']['y'])
            dept_font_size = int(height * positions['department_no_photo']['font_size'] / self.id_card_default_size[1])
            
            pos_x = int(width * positions['position_no_photo']['x'])
            pos_y = int(height * positions['position_no_photo']['y'])
            pos_font_size = int(height * positions['position_no_photo']['font_size'] / self.id_card_default_size[1])
        
        # 绘制姓名
        name_text = employee.get("name", "")
        if name_text:
            name_font = self.load_font(self.font_paths.get('name'), name_font_size)
            self.draw_text_centered(draw, name_text, name_font, self.colors['name'], name_x, name_y)
        
        # 绘制部门
        dept_text = employee.get("department", "")
        if dept_text:
            dept_font = self.load_font(self.font_paths.get('info'), dept_font_size)
            self.draw_text_centered(draw, dept_text, dept_font, self.colors['department'], dept_x, dept_y)
        
        # 绘制职位
        pos_text = employee.get("position", "")
        if pos_text:
            pos_font = self.load_font(self.font_paths.get('info'), pos_font_size)
            self.draw_text_centered(draw, pos_text, pos_font, self.colors['position'], pos_x, pos_y)
        
        return img
    
    def generate_all(self, excel_path, output_dir, template_path=None, card_type="both", use_builtin_template=True):
        """
        批量生成所有员工的桌牌和/或工牌
        """
        print(f"正在读取Excel文件: {excel_path}")
        employees = self.read_excel(excel_path)
        print(f"成功读取 {len(employees)} 名员工数据")
        
        # 解析输出目录路径
        output_path = self.resolve_path(output_dir)
        if not output_path:
            # 如果路径不存在，创建它
            output_path = Path(output_dir)
        elif not output_path.is_dir():
            # 如果是文件，使用父目录
            output_path = output_path.parent
        
        # 创建输出目录
        output_path.mkdir(parents=True, exist_ok=True)
        
        for idx, employee in enumerate(employees, 1):
            name = employee.get("name", f"员工{idx}")
            print(f"正在生成: {name} ({idx}/{len(employees)})")
            
            try:
                if card_type in ["desk", "both"]:
                    desk_plate = self.create_desk_plate(employee, template_path, use_builtin_template)
                    safe_name = self.sanitize_filename(name)
                    desk_output_path = output_path / f"{safe_name}_桌牌.jpg"
                    desk_plate.save(str(desk_output_path), "JPEG", quality=95, dpi=(300, 300))
                
                if card_type in ["id", "both"]:
                    id_card = self.create_id_card(employee, template_path, use_builtin_template)
                    safe_name = self.sanitize_filename(name)
                    id_output_path = output_path / f"{safe_name}_工牌.jpg"
                    id_card.save(str(id_output_path), "JPEG", quality=95, dpi=(300, 300))
                
            except Exception as e:
                print(f"生成 {name} 时出错: {e}")
                import traceback
                traceback.print_exc()
        
        print(f"\n生成完成！所有图片已保存到: {output_path}")
        print(f"共生成 {len(employees)} 名员工的{'桌牌和工牌' if card_type == 'both' else card_type}")


@click.command()
@click.option('--excel', '-e', required=True, help='Excel文件路径，包含员工数据')
@click.option('--output', '-o', default='output', help='输出目录（默认: output）')
@click.option('--template', '-t', help='背景模板图片路径（可选，不指定则使用内置模板）')
@click.option('--type', '-c', type=click.Choice(['desk', 'id', 'both']), default='both',
              help='生成类型: desk（桌牌）, id（工牌）, both（两者都生成，默认）')
@click.option('--no-builtin-template', is_flag=True, help='不使用内置模板，使用纯白色背景')
def main(excel, output, template, type, no_builtin_template):
    """桌牌和工牌自动生成器 - 从Excel读取员工数据，批量生成可打印的高清图片
    
    功能特点:
    - 自动从Excel读取员工数据（姓名、部门、职位、证件照）
    - 内置精美商务风格模板，无需额外准备模板
    - 证件照按比例缩放后居中放置，不变形
    - 工牌无照片时文字自动居中，充分利用空间
    - 支持相对路径，文件路径更加灵活
    - 模板保留原尺寸，文字按比例定位
    - 文件名自动过滤非法字符，避免保存错误
    - 导出高清300dpi图片，可直接打印
    
    使用示例:
      # 使用内置模板生成（推荐）
      python badge_generator.py -e 员工名单.xlsx
      
      # 使用自定义模板
      python badge_generator.py -e 员工名单.xlsx -t 我的模板.jpg
      
      # 只生成桌牌
      python badge_generator.py -e 员工名单.xlsx -c desk
      
      # 指定输出目录
      python badge_generator.py -e 员工名单.xlsx -o 我的输出
      
      # 使用纯白色背景（不使用内置模板）
      python badge_generator.py -e 员工名单.xlsx --no-builtin-template
    """
    try:
        use_builtin = not no_builtin_template
        generator = BadgeGenerator()
        generator.generate_all(excel, output, template, type, use_builtin)
    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
