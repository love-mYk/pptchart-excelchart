import sys
import os
import zipfile
import shutil
import re
from lxml import etree
import openpyxl
from openpyxl.chart import BarChart
from openpyxl.utils import coordinate_to_tuple

def clean_formula_to_local(formula_text):
    if not formula_text:
        return formula_text
    cleaned = re.sub(r'\[.*?\]', '', formula_text)
    if '!' not in cleaned:
        cleaned = f"Sheet1!{cleaned}"
    return cleaned

def parse_first_cell(formula_text):
    if not formula_text:
        return "Sheet1", 1, 1
    if '!' in formula_text:
        sheet_name, range_part = formula_text.split('!', 1)
        sheet_name = sheet_name.strip("'")
    else:
        sheet_name = "Sheet1"
        range_part = formula_text

    cell_match = re.search(r'\$?([A-Z]+)\$?(\d+)', range_part)
    if cell_match:
        col_letter = cell_match.group(1)
        row_num = int(cell_match.group(2))
        row, col = coordinate_to_tuple(f"{col_letter}{row_num}")
        return sheet_name, row, col
    return sheet_name, 1, 1

def make_ppt_chart_to_excel(pptx_path, output_excel_path):
    ppt_tmp = "ppt_extract_tmp"
    xl_tmp = "xl_build_tmp"
    for d in [ppt_tmp, xl_tmp]:
        if os.path.exists(d): shutil.rmtree(d)

    with zipfile.ZipFile(pptx_path, 'r') as z:
        z.extractall(ppt_tmp)

    charts_dir = os.path.join(ppt_tmp, "ppt", "charts")
    if not os.path.exists(charts_dir) or not os.listdir(charts_dir):
        print("错误：未在 PPT 中找到任何图表组件。")
        shutil.rmtree(ppt_tmp)
        return

    target_chart_file = None
    for f in sorted(os.listdir(charts_dir)):
        if f.endswith(".xml") and not f.startswith("._"):
            target_chart_file = f
            break

    if not target_chart_file:
        print("未找到有效的图表 XML。")
        return

    chart_xml_path = os.path.join(charts_dir, target_chart_file)
    tree = etree.parse(chart_xml_path)
    root = tree.getroot()
    ns = {
        'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
    }

    ppt_width_emu = "17068800"
    ppt_height_emu = "9676800"
    ext_size_nodes = root.xpath('//c:chartSpace/c:extLst//a:ext', namespaces=ns)
    if ext_size_nodes:
        if ext_size_nodes[0].get('cx'): ppt_width_emu = ext_size_nodes[0].get('cx')
        if ext_size_nodes[0].get('cy'): ppt_height_emu = ext_size_nodes[0].get('cy')

    target_width_cm = (int(ppt_width_emu) / 914400) * 2.54
    target_height_cm = (int(ppt_height_emu) / 914400) * 2.54

    target_sheet_name = "Sheet1"
    formula_nodes = root.xpath('//c:f', namespaces=ns) or root.xpath('//*[local-name()="f"]')
    for f_node in formula_nodes:
        if f_node.text:
            cleaned_f = clean_formula_to_local(f_node.text)
            f_node.text = cleaned_f
            parsed_sheet, _, _ = parse_first_cell(cleaned_f)
            if parsed_sheet and parsed_sheet != "Sheet1":
                target_sheet_name = parsed_sheet

    cache_nodes = root.xpath('//c:numCache | //c:strCache', namespaces=ns) or \
                  root.xpath('//*[local-name()="numCache" or local-name()="strCache"]')

    ext_nodes = root.xpath('//c:externalData', namespaces=ns) or root.xpath('//*[local-name()="externalData"]')
    for node in ext_nodes:
        node.getparent().remove(node)

    print(f"正在构建 Excel，自动同步目标工作表 [{target_sheet_name}]...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = target_sheet_name
    ws.views.sheetView[0].showGridLines = True

    max_used_col = 1
    for col_idx, cache in enumerate(cache_nodes):
        parent_node = cache.getparent()
        f_node = parent_node.xpath('./c:f', namespaces=ns) or parent_node.xpath('./*[local-name()="f"]')
        
        start_row = 2
        start_col = col_idx + 1
        
        col_title = ""
        ser_node = parent_node.getparent()
        if ser_node is not None:
            tx_v_node = ser_node.xpath('.//c:tx//c:v', namespaces=ns)
            if tx_v_node and tx_v_node[0].text:
                col_title = tx_v_node[0].text
        
        if f_node and f_node[0].text:
            cleaned_formula = f_node[0].text
            _, f_row, f_col = parse_first_cell(cleaned_formula)
            start_row = f_row
            start_col = f_col
            if start_col > max_used_col:
                max_used_col = start_col
            if not col_title:
                col_title = cleaned_formula.split('!')[-1].replace('$', '').split(':')[0]
        
        if not col_title:
            col_title = f"Data_{col_idx+1}"
            
        ws.cell(row=max(1, start_row - 1), column=start_col, value=col_title)
        
        v_nodes = cache.xpath('.//c:v', namespaces=ns) or cache.xpath('.//*[local-name()="v"]')
        for offset, v_node in enumerate(v_nodes):
            text = v_node.text if v_node.text else ""
            target_row = start_row + offset
            if text.replace('.', '', 1).isdigit() and text.count('.') <= 1:
                if '.' in text:
                    ws.cell(row=target_row, column=start_col, value=float(text))
                else:
                    ws.cell(row=target_row, column=start_col, value=int(text))
            else:
                ws.cell(row=target_row, column=start_col, value=text)

    dummy_chart = BarChart()
    dummy_chart.width = target_width_cm
    dummy_chart.height = target_height_cm
    
    chart_placement_col = openpyxl.utils.get_column_letter(max_used_col + 2)
    ws.add_chart(dummy_chart, f"{chart_placement_col}2")
    
    base_xlsx = "base_container.xlsx"
    wb.save(base_xlsx)

    with zipfile.ZipFile(base_xlsx, 'r') as z:
        z.extractall(xl_tmp)
    os.remove(base_xlsx)

    xl_charts_dir = os.path.join(xl_tmp, "xl", "charts")
    excel_dummy_chart_name = None
    for f in os.listdir(xl_charts_dir):
        if f.endswith(".xml"):
            excel_dummy_chart_name = f
            break

    if excel_dummy_chart_name:
        target_replace_path = os.path.join(xl_charts_dir, excel_dummy_chart_name)
        with open(target_replace_path, 'wb') as f:
            f.write(etree.tostring(root, xml_declaration=True, encoding='UTF-8'))
        print("数据对接与画板融合成功。")
    else:
        print("错误：Excel 物理结构构建失败。")
        return

    with zipfile.ZipFile(output_excel_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for root_d, dirs_d, files_d in os.walk(xl_tmp):
            for file_d in files_d:
                f_p = os.path.join(root_d, file_d)
                r_p = os.path.relpath(f_p, xl_tmp)
                z.write(f_p, r_p)

    shutil.rmtree(ppt_tmp)
    shutil.rmtree(xl_tmp)
    
    print("\n" + "="*40)
    print("✅ 稳定版生成成功！")
    print(f"新文件位置: {output_excel_path}")
    print("="*40)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使用错误！请输入您的 PPTX 文件路径。")
        sys.exit(1)
        
    input_ppt = sys.argv[1]
    if not os.path.exists(input_ppt):
        print(f"错误：找不到文件 '{input_ppt}'")
        sys.exit(1)
        
    file_dir, file_name = os.path.split(input_ppt)
    name, _ = os.path.splitext(file_name)
    output_excel = os.path.join(file_dir, f"{name}_chart_with_data.xlsx")
    
    make_ppt_chart_to_excel(input_ppt, output_excel)