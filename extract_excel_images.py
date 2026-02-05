"""
从Excel文件中提取指定sheet指定列的图片，并按"列_行"格式保存
"""

import os
import sys
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter, column_index_from_string
from io import BytesIO
from PIL import Image as PILImage


def clean_input(text):
    """清理输入，去除各种引号（包括中英文引号）"""
    # 去除首尾空格和各种引号
    result = text.strip()
    # 循环去除各种引号，直到没有变化
    quotes = ['"', "'", '"', '"', ''', ''', '「', '」']
    changed = True
    while changed:
        changed = False
        for q in quotes:
            if result.startswith(q) or result.endswith(q):
                result = result.strip(q)
                changed = True
    return result


def get_image_position(img):
    """获取图片的位置（列号和行号）"""
    anchor = img.anchor
    
    # 处理不同类型的锚点
    if hasattr(anchor, '_from'):
        # TwoCellAnchor 或 OneCellAnchor
        col = anchor._from.col + 1  # openpyxl中列从0开始
        row = anchor._from.row + 1  # openpyxl中行从0开始
        return col, row
    elif hasattr(anchor, 'col'):
        col = anchor.col + 1
        row = anchor.row + 1
        return col, row
    else:
        # 尝试解析字符串格式的锚点（如 'A1'）
        try:
            from openpyxl.utils.cell import coordinate_from_string
            col_letter, row = coordinate_from_string(str(anchor))
            col = column_index_from_string(col_letter)
            return col, row
        except:
            return None, None


def parse_column_input(column_input):
    """
    解析列输入，支持多种格式：
    - 单列: A, K, 11
    - 多列: A,B,C 或 A B C 或 A-C (范围)
    - 全部: ALL, *, 全部
    
    返回: (是否全部, 列字母集合)
    """
    column_input = clean_input(column_input).upper()
    
    if column_input in ['ALL', '*', '全部']:
        return True, set()
    
    columns = set()
    
    # 按逗号、空格分割
    parts = column_input.replace(',', ' ').replace('，', ' ').split()
    
    for part in parts:
        part = part.strip()
        if not part:
            continue
            
        # 检查是否是范围格式 (如 A-C)
        if '-' in part:
            try:
                start, end = part.split('-')
                start = start.strip()
                end = end.strip()
                
                # 转换为列索引
                try:
                    start_idx = int(start)
                    start_letter = get_column_letter(start_idx)
                except ValueError:
                    start_letter = start
                    start_idx = column_index_from_string(start)
                
                try:
                    end_idx = int(end)
                    end_letter = get_column_letter(end_idx)
                except ValueError:
                    end_letter = end
                    end_idx = column_index_from_string(end)
                
                # 添加范围内所有列
                for i in range(start_idx, end_idx + 1):
                    columns.add(get_column_letter(i))
            except:
                # 解析失败，尝试作为单列处理
                try:
                    col_idx = int(part)
                    columns.add(get_column_letter(col_idx))
                except ValueError:
                    columns.add(part)
        else:
            # 单列
            try:
                col_idx = int(part)
                columns.add(get_column_letter(col_idx))
            except ValueError:
                columns.add(part)
    
    return False, columns


def list_all_images(xlsx_path, sheet_name):
    """列出工作表中所有图片的位置，返回列统计"""
    if not os.path.exists(xlsx_path):
        print(f"错误: 文件 '{xlsx_path}' 不存在")
        return None
    
    try:
        wb = load_workbook(xlsx_path)
    except Exception as e:
        print(f"错误: 无法加载Excel文件 - {e}")
        return None
    
    if sheet_name not in wb.sheetnames:
        print(f"错误: 工作表 '{sheet_name}' 不存在")
        print(f"可用的工作表: {wb.sheetnames}")
        return None
    
    ws = wb[sheet_name]
    images = ws._images
    
    if not images:
        print(f"工作表 '{sheet_name}' 中没有找到图片")
        return None
    
    print(f"\n在工作表 '{sheet_name}' 中找到 {len(images)} 张图片:")
    print("-" * 40)
    
    # 统计每列的图片数量和位置
    column_info = {}  # {列字母: [(行号, 图片索引), ...]}
    
    for idx, img in enumerate(images):
        col, row = get_image_position(img)
        if col and row:
            col_letter = get_column_letter(col)
            if col_letter not in column_info:
                column_info[col_letter] = []
            column_info[col_letter].append((row, idx))
            print(f"  图片 {idx + 1}: 位置 {col_letter}{row}")
        else:
            print(f"  图片 {idx + 1}: 无法确定位置")
    
    print("-" * 40)
    print("各列图片统计:")
    for col_letter in sorted(column_info.keys(), key=lambda x: column_index_from_string(x)):
        rows = [str(r[0]) for r in column_info[col_letter]]
        print(f"  {col_letter}列: {len(column_info[col_letter])} 张 (行: {', '.join(rows)})")
    
    wb.close()
    return column_info


def extract_images(xlsx_path, sheet_name, extract_all, target_columns, output_dir="extracted_images"):
    """
    从Excel文件中提取图片
    
    参数:
        xlsx_path: Excel文件路径
        sheet_name: 工作表名称
        extract_all: 是否提取所有图片
        target_columns: 目标列字母集合
        output_dir: 输出目录
    """
    # 检查文件是否存在
    if not os.path.exists(xlsx_path):
        print(f"错误: 文件 '{xlsx_path}' 不存在")
        return
    
    # 创建输出目录
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"已创建输出目录: {output_dir}")
    
    # 加载工作簿
    try:
        wb = load_workbook(xlsx_path)
    except Exception as e:
        print(f"错误: 无法加载Excel文件 - {e}")
        return
    
    # 检查sheet是否存在
    if sheet_name not in wb.sheetnames:
        print(f"错误: 工作表 '{sheet_name}' 不存在")
        return
    
    ws = wb[sheet_name]
    images = ws._images
    
    if not images:
        print(f"工作表 '{sheet_name}' 中没有找到图片")
        return
    
    print(f"\n开始提取图片...")
    if extract_all:
        print("模式: 提取所有图片")
    else:
        print(f"模式: 提取 {', '.join(sorted(target_columns))} 列的图片")
    
    # 先收集所有符合条件的图片信息
    images_to_extract = []  # [(col_letter, row, img), ...]
    
    for idx, img in enumerate(images):
        try:
            col, row = get_image_position(img)
            
            if col is None or row is None:
                print(f"  图片 {idx + 1}: 无法解析位置，跳过")
                continue
            
            col_letter = get_column_letter(col)
            
            # 检查是否是目标列
            if not extract_all and col_letter not in target_columns:
                continue
            
            images_to_extract.append((col_letter, row, img))
            
        except Exception as e:
            print(f"  图片 {idx + 1}: 获取位置失败 - {e}")
            continue
    
    # 按列字母和行号排序（保持原表格顺序）
    images_to_extract.sort(key=lambda x: (column_index_from_string(x[0]), x[1]))
    
    # 按列分组统计序号
    column_counters = {}  # {列字母: 当前序号}
    extracted_count = 0
    
    for col_letter, row, img in images_to_extract:
        try:
            # 获取图片数据
            image_data = img._data()
            
            # 确定图片格式
            pil_img = PILImage.open(BytesIO(image_data))
            img_format = pil_img.format.lower() if pil_img.format else 'png'
            
            # 获取该列的序号（从1开始）
            if col_letter not in column_counters:
                column_counters[col_letter] = 1
            seq_num = column_counters[col_letter]
            column_counters[col_letter] += 1
            
            # 生成文件名：列_序号.扩展名（序号从1开始）
            filename = f"{col_letter}_{seq_num}.{img_format}"
            filepath = os.path.join(output_dir, filename)
            
            # 保存图片
            with open(filepath, 'wb') as f:
                f.write(image_data)
            
            print(f"  已保存: {filename} (原位置: {col_letter}{row})")
            extracted_count += 1
            
        except Exception as e:
            print(f"  图片提取失败 (位置 {col_letter}{row}) - {e}")
            continue
    
    print(f"\n完成! 共提取 {extracted_count} 张图片到 '{output_dir}' 目录")
    wb.close()


def main():
    """主函数"""
    
    print("=" * 50)
    print("Excel图片提取工具")
    print("=" * 50)
    
    # 输入文件路径
    xlsx_path = clean_input(input("请输入Excel文件路径: "))
    
    # 显示可用的sheet
    if os.path.exists(xlsx_path):
        try:
            wb = load_workbook(xlsx_path, read_only=True)
            print(f"可用的工作表: {wb.sheetnames}")
            wb.close()
        except Exception as e:
            print(f"警告: 无法预览工作表 - {e}")
    
    sheet_name = clean_input(input("请输入工作表名称: "))
    
    # 扫描并显示所有图片位置
    print("\n正在扫描图片位置...")
    column_info = list_all_images(xlsx_path, sheet_name)
    
    if not column_info:
        return
    
    # 让用户选择要提取的列
    print("\n" + "=" * 50)
    print("选择要提取的列:")
    print("  - 输入单列: K 或 11")
    print("  - 输入多列: K,L,M 或 K L M")
    print("  - 输入范围: K-M (K到M列)")
    print("  - 输入 ALL 提取所有图片")
    print("=" * 50)
    
    column_input = clean_input(input("请选择: "))
    extract_all, target_columns = parse_column_input(column_input)
    
    # 验证选择的列是否有图片
    if not extract_all:
        valid_columns = set()
        for col in target_columns:
            if col in column_info:
                valid_columns.add(col)
            else:
                print(f"警告: {col}列没有图片")
        
        if not valid_columns:
            print("错误: 选择的列都没有图片")
            return
        
        target_columns = valid_columns
    
    # 输入输出目录
    output_dir = clean_input(input("请输入输出目录 (默认 extracted_images): "))
    if not output_dir:
        output_dir = "extracted_images"
    
    # 提取图片
    extract_images(xlsx_path, sheet_name, extract_all, target_columns, output_dir)


if __name__ == "__main__":
    main()
