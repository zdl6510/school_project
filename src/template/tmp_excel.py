import openpyxl
import copy
import os
import time
import warnings 

from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

# 🛑 大师级消音：忽略 WMF 图片不兼容引发的 UserWarning
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

def safe_save(wb, target_path):
    if not os.path.exists(target_path):
        wb.save(target_path)
        return target_path
    try:
        wb.save(target_path)
        return target_path
    except PermissionError:
        timestamp = time.strftime("%H%M%S")
        folder, filename = os.path.split(target_path)
        name, ext = os.path.splitext(filename)
        new_path = os.path.join(folder, f"{name}_NEW_{timestamp}{ext}")
        wb.save(new_path)
        return new_path

def append_image_summary(ws, start_row, orig_img_dir, mark_img_dir):
    """
    核心追加函数：生成 6 行 1 组的复杂数据网格并插入对应图片
    """
    font_title = Font(name='微软雅黑', size=14, bold=True)
    font_header = Font(name='微软雅黑', size=9, bold=True)
    font_normal = Font(name='微软雅黑', size=9)
    font_small = Font(name='微软雅黑', size=8)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    thin = Side(border_style="thin", color="000000")
    border_all = Border(top=thin, left=thin, right=thin, bottom=thin)
    
    fill_blue = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
    fill_grey = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_light_green = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_dark_green = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")

    # --- 1. 调整列宽以完美适应排版 ---
    col_widths = {
        'A': 5, 'B': 16, 'C': 12, 'D': 12, 'E': 16, 'F': 8,
        'G': 11, 'H': 7, 'I': 5, 'J': 11, 'K': 7, 'L': 5,
        'M': 9, 'N': 7, 'O': 5, 'P': 16, 'Q': 7, 'R': 5,
        'S': 11, 'T': 11, 'U': 8, 'V': 8, 'W': 20
    }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # --- 2. 绘制总标题 ---
    title_range = f"A{start_row}:W{start_row}"
    ws.merge_cells(title_range)
    ws.row_dimensions[start_row].height = 25
    title_cell = ws[f"A{start_row}"]
    title_cell.value = "测试数据汇总"
    title_cell.font = font_title
    title_cell.alignment = align_center
    title_cell.fill = fill_blue
    for row in ws[title_range]:
        for cell in row: cell.border = border_all

    # --- 3. 绘制次级表头 ---
    header_row = start_row + 1
    ws.row_dimensions[header_row].height = 30
    
    # 建立合并关系和文本
    headers = [
        ("A", "A", "序号"), 
        ("B", "B", "焊道位置\n数据图示"), 
        ("C", "D", "焊接接头类型"),  # C和D合并
        ("E", "E", "金相图示"), 
        ("F", "F", "焊道确认"), 
        ("G", "W", "综合判定")       # G到W合并
    ]
    
    for start_col, end_col, text in headers:
        merge_range = f"{start_col}{header_row}:{end_col}{header_row}"
        if start_col != end_col:
            ws.merge_cells(merge_range)
        cell = ws[f"{start_col}{header_row}"]
        cell.value = text
        cell.font = font_header
        cell.alignment = align_center
        cell.fill = fill_blue
    
    for row in ws[f"A{header_row}:W{header_row}"]:
        for cell in row: cell.border = border_all

    # --- 4. 读取并匹配图片文件 ---
    valid_exts = ('.png', '.jpg', '.jpeg', '.bmp')
    orig_imgs = sorted([f for f in os.listdir(orig_img_dir) if f.lower().endswith(valid_exts)])
    mark_imgs = sorted([f for f in os.listdir(mark_img_dir) if f.lower().endswith(valid_exts)])

    if not orig_imgs or not mark_imgs:
        raise ValueError("图片文件夹中未找到有效图片！")

    data_start_row = header_row + 1

    # --- 5. 循环生成数据行并插入图片 (每组 6 行) ---
    for i, (o_img, m_img) in enumerate(zip(orig_imgs, mark_imgs)):
        r0 = data_start_row + i * 6
        r1, r2, r3, r4, r5 = r0 + 1, r0 + 2, r0 + 3, r0 + 4, r0 + 5

        # 统一设置这 6 行的行高为 20，总高度 120 完美容纳图片
        for r in range(r0, r5 + 1):
            ws.row_dimensions[r].height = 20

        # ==========================================
        # 左侧区：结构合并与数据写入
        # ==========================================
        ws.merge_cells(f"A{r0}:A{r5}"); ws[f"A{r0}"] = i + 1
        ws.merge_cells(f"B{r0}:B{r5}")
        ws.merge_cells(f"C{r0}:C{r5}"); ws[f"C{r0}"] = "对接焊\n\n焊道中间" # 预设文本
        ws.merge_cells(f"D{r0}:D{r5}"); ws[f"D{r0}"] = "" # 图例列留空
        ws.merge_cells(f"E{r0}:E{r5}")
        ws.merge_cells(f"F{r0}:F{r5}"); ws[f"F{r0}"] = "已确认"

        # 插入图片
        try:
            img_o = XLImage(os.path.join(orig_img_dir, o_img))
            img_o.width, img_o.height = 105, 105
            ws.add_image(img_o, f"B{r0}")
        except: pass

        try:
            img_m = XLImage(os.path.join(mark_img_dir, m_img))
            img_m.width, img_m.height = 105, 105
            ws.add_image(img_m, f"E{r0}")
        except: pass

        # ==========================================
        # 右侧区：极度复杂的网格构建
        # ==========================================
        
        # --- Row 1: 灰色表头区 ---
        ws.merge_cells(f"G{r0}:I{r0}"); ws[f"G{r0}"] = "熔深1"
        ws.merge_cells(f"J{r0}:L{r0}"); ws[f"J{r0}"] = "熔深2"
        ws.merge_cells(f"M{r0}:O{r0}"); ws[f"M{r0}"] = "a焊喉长度"
        ws[f"P{r0}"] = "型材"
        ws.merge_cells(f"Q{r0}:R{r0}"); ws[f"Q{r0}"] = "气孔率≤2%"
        ws[f"S{r0}"] = "是否存在开裂"
        ws[f"T{r0}"] = "焊缝熔合状态"
        ws[f"U{r0}"] = "其他缺陷"
        ws[f"V{r0}"] = "综合判定"
        # W列 r0 留空
        
        for col in ["G", "J", "M", "P", "Q", "S", "T", "U", "V"]:
            ws[f"{col}{r0}"].fill = fill_grey
            ws[f"{col}{r0}"].font = font_normal

        # --- Row 2 ---
        ws[f"G{r1}"] = "板 厚t1="; ws[f"H{r1}"].fill = fill_light_green; ws[f"I{r1}"] = "mm"
        ws[f"J{r1}"] = "板 厚t2="; ws[f"K{r1}"].fill = fill_light_green; ws[f"L{r1}"] = "mm"
        ws[f"M{r1}"] = "/";        ws[f"N{r1}"].fill = fill_light_green; ws[f"O{r1}"] = "mm"
        ws[f"P{r1}"] = "最大气孔直径"; ws[f"Q{r1}"].fill = fill_light_green; ws[f"R{r1}"] = "mm"
        
        ws.merge_cells(f"S{r1}:S{r4}"); ws[f"S{r1}"] = "未开裂"
        ws.merge_cells(f"T{r1}:T{r4}"); ws[f"T{r1}"] = "熔合"
        ws.merge_cells(f"U{r1}:U{r4}"); ws[f"U{r1}"] = "无"
        
        # 大综合判定列 (严格留空，仅填色)
        ws.merge_cells(f"V{r1}:V{r5}"); ws[f"V{r1}"].fill = fill_dark_green
        
        # 备注列
        ws.merge_cells(f"W{r1}:W{r5}")
        ws[f"W{r1}"] = "《背部余高/背部凹陷/错边线位置密集气孔/根部剥离等》"
        ws[f"W{r1}"].font = font_small

        # --- Row 3 ---
        ws[f"G{r2}"] = "熔深测量S1="; ws[f"H{r2}"].fill = fill_light_green; ws[f"I{r2}"] = "mm"
        ws[f"J{r2}"] = "熔深测量S2="; ws[f"K{r2}"].fill = fill_light_green; ws[f"L{r2}"] = "mm"
        ws[f"M{r2}"] = "/";         ws[f"N{r2}"].fill = fill_light_green; ws[f"O{r2}"] = "mm"
        ws[f"P{r2}"] = "气孔面积";   ws[f"Q{r2}"].fill = fill_light_green; ws[f"R{r2}"] = "mm²"

        # --- Row 4 ---
        ws[f"G{r3}"] = "焊宽b="; ws[f"H{r3}"].fill = fill_light_green; ws[f"I{r3}"] = "mm"
        ws[f"J{r3}"] = "/";      ws[f"K{r3}"].fill = fill_light_green; ws[f"L{r3}"] = "mm"
        ws[f"M{r3}"] = "a";      ws[f"N{r3}"].fill = fill_light_green; ws[f"O{r3}"] = "mm"
        ws[f"P{r3}"] = "焊缝截面积"; ws[f"Q{r3}"].fill = fill_light_green; ws[f"R{r3}"] = "mm²"

        # --- Row 5 ---
        ws[f"G{r4}"] = "熔深率"; ws[f"H{r4}"].fill = fill_light_green; ws[f"I{r4}"] = "%"
        ws[f"J{r4}"] = "/";      ws[f"K{r4}"].fill = fill_light_green; ws[f"L{r4}"] = "%"
        ws[f"M{r4}"] = "/";      ws[f"N{r4}"].fill = fill_light_green; ws[f"O{r4}"] = "%"
        ws[f"P{r4}"] = "最大气孔直径≤1..."; ws[f"Q{r4}"].fill = fill_light_green; ws[f"R{r4}"] = "%"

        # --- Row 6: 深绿色判定区 (严格留空，仅填色) ---
        ws[f"G{r5}"] = "判  定"
        ws.merge_cells(f"H{r5}:I{r5}"); ws[f"H{r5}"].fill = fill_dark_green
        ws.merge_cells(f"J{r5}:L{r5}"); ws[f"J{r5}"].fill = fill_dark_green
        ws.merge_cells(f"M{r5}:O{r5}"); ws[f"M{r5}"].fill = fill_dark_green
        ws.merge_cells(f"P{r5}:R{r5}"); ws[f"P{r5}"].fill = fill_dark_green
        ws[f"S{r5}"].fill = fill_dark_green
        ws[f"T{r5}"].fill = fill_dark_green
        ws[f"U{r5}"].fill = fill_dark_green

        # ==========================================
        # 全局格式应用：应用边框、字体、居中对齐
        # ==========================================
        for r in range(r0, r5 + 1):
            for c in range(1, 24): # A 到 W
                cell = ws[f"{get_column_letter(c)}{r}"]
                cell.border = border_all
                cell.alignment = align_center
                # 不覆盖特别指定的字号
                if cell.font.size is None or cell.font.size == 11: 
                    cell.font = font_normal


def export_partial_excel(source_path, target_path, max_row, max_column, orig_img_dir, mark_img_dir):
    if not os.path.exists(source_path):
        raise FileNotFoundError(f"找不到源模板文件 : {source_path}")

    wb_source = openpyxl.load_workbook(source_path, data_only=False)
    ws_source = wb_source.active
    wb_target = openpyxl.Workbook()
    ws_target = wb_target.active
    ws_target.title = ws_source.title 

    # 1. 复制原模板的值和样式
    for row in range(1, max_row + 1):
        if ws_source.row_dimensions[row].height is not None:
            ws_target.row_dimensions[row].height = ws_source.row_dimensions[row].height
        for col in range(1, max_column + 1):
            source_cell = ws_source.cell(row=row, column=col)
            target_cell = ws_target.cell(row=row, column=col)
            target_cell.value = source_cell.value

            if source_cell.has_style:
                target_cell.font = copy.copy(source_cell.font)
                target_cell.border = copy.copy(source_cell.border)
                target_cell.fill = copy.copy(source_cell.fill)
                target_cell.number_format = copy.copy(source_cell.number_format)
                target_cell.alignment = copy.copy(source_cell.alignment)
            
            if row == 1:
                col_letter = get_column_letter(col)
                if ws_source.column_dimensions[col_letter].width is not None:
                    ws_target.column_dimensions[col_letter].width = ws_source.column_dimensions[col_letter].width

    for merged_range in ws_source.merged_cells.ranges:
        min_col, min_row, max_col, max_row_m = merged_range.bounds
        if max_row_m <= max_row and max_col <= max_column:
            ws_target.merge_cells(str(merged_range))

    # 3. 追加绘制新的数据汇总及插入图片
    append_image_summary(
        ws=ws_target, 
        start_row=max_row + 3,
        orig_img_dir=orig_img_dir, 
        mark_img_dir=mark_img_dir
    )

    return safe_save(wb_target, target_path)


def template_excel_exec(sourece_excel, target_path, file_name, orig_img_dir, mark_img_dir):
    SOURCE_EXCEL = sourece_excel
    file_name = "未命名测试汇总.xlsx" if file_name.strip() == "" else file_name.strip() + ".xlsx"
    TARGET_EXCEL = os.path.normpath(os.path.join(target_path, file_name))
         
    return export_partial_excel(
        source_path=SOURCE_EXCEL,
        target_path=TARGET_EXCEL,
        max_row=37,
        max_column=24,
        orig_img_dir=orig_img_dir,
        mark_img_dir=mark_img_dir
    )