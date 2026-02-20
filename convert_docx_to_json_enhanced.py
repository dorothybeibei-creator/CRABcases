#!/usr/bin/env python3
import os
import json
import re
import base64
from pathlib import Path
from datetime import datetime
from io import BytesIO

try:
    from docx import Document
    from docx.table import Table
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.text.paragraph import Paragraph
    from docx.document import Document as _Document
except ImportError:
    print("错误: 未安装 python-docx 库")
    print("请运行: pip3 install python-docx")
    exit(1)


def iter_block_items(parent):
    """
    遍历文档中的所有块元素（段落和表格）
    """
    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    elif isinstance(parent, _Document):
        parent_elm = parent.element
    else:
        raise ValueError("something's not right")

    for element in parent_elm.iterchildren():
        if isinstance(element, CT_P):
            yield Paragraph(element, parent)
        elif isinstance(element, CT_Tbl):
            yield Table(element, parent)


def table_to_html(table):
    """
    将Word表格转换为HTML表格
    """
    html = '<table border="1" style="border-collapse: collapse; width: 100%;">'
    
    for row in table.rows:
        html += '<tr>'
        for cell in row.cells:
            cell_text = cell.text.strip().replace('\n', '<br>')
            html += f'<td style="border: 1px solid #ddd; padding: 8px;">{cell_text}</td>'
        html += '</tr>'
    
    html += '</table>'
    return html


def extract_images_from_docx(docx_path):
    """
    从docx文件中提取图片
    返回图片文件名列表
    """
    images = []
    try:
        doc = Document(docx_path)
        
        images_dir = Path(docx_path).parent / "images"
        images_dir.mkdir(exist_ok=True)
        
        image_index = 0
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                try:
                    image_data = rel.target_part.blob
                    image_ext = rel.target_ref.split('.')[-1]
                    image_filename = f"{Path(docx_path).stem}_image_{image_index}.{image_ext}"
                    image_path = images_dir / image_filename
                    
                    with open(image_path, 'wb') as f:
                        f.write(image_data)
                    
                    images.append(image_filename)
                    image_index += 1
                except Exception as e:
                    print(f"  警告: 无法提取图片 - {e}")
                    continue
    except Exception as e:
        print(f"  警告: 提取图片时出错 - {e}")
    
    return images


def parse_case_content(text, tables):
    """
    解析病例内容，尝试提取结构化信息
    """
    case_info = {
        'title': '',
        'department': '',
        'pathogen': '',
        'date': '',
        'content': text
    }
    
    lines = text.split('\n')
    if lines:
        first_line = lines[0].strip()
        if first_line and len(first_line) < 100:
            case_info['title'] = first_line
    
    department_patterns = [
        r'科室[：:]\s*([^\n]+)',
        r'所属科室[：:]\s*([^\n]+)',
        r'科室[：:]\s*([^\n]+)',
    ]
    for pattern in department_patterns:
        match = re.search(pattern, text)
        if match:
            case_info['department'] = match.group(1).strip()
            break
    
    pathogen_patterns = [
        r'病原菌[：:]\s*([^\n]+)',
        r'致病菌[：:]\s*([^\n]+)',
        r'细菌[：:]\s*([^\n]+)',
        r'感染菌[：:]\s*([^\n]+)',
    ]
    for pattern in pathogen_patterns:
        match = re.search(pattern, text)
        if match:
            case_info['pathogen'] = match.group(1).strip()
            break
    
    date_patterns = [
        r'(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})',
        r'(\d{4})-(\d{1,2})-(\d{1,2})',
    ]
    for pattern in date_patterns:
        match = re.search(pattern, text)
        if match:
            year, month, day = match.groups()
            case_info['date'] = f"{year}-{month.zfill(2)}-{day.zfill(2)}"
            break
    
    if not case_info['title']:
        case_info['title'] = "未命名病例"
    
    return case_info


def convert_docx_to_json(docx_path, output_json_path):
    """
    将单个docx文件转换为JSON格式
    """
    try:
        print(f"正在处理: {docx_path}")
        
        doc = Document(docx_path)
        
        text_content = []
        tables_html = []
        
        for block in iter_block_items(doc):
            if isinstance(block, Paragraph):
                if block.text.strip():
                    text_content.append(block.text.strip())
            elif isinstance(block, Table):
                table_html = table_to_html(block)
                tables_html.append(table_html)
        
        text = '\n'.join(text_content)
        
        images = extract_images_from_docx(docx_path)
        
        case_info = parse_case_content(text, tables_html)
        
        case_data = {
            'id': int(datetime.now().timestamp() * 1000),
            'title': case_info['title'],
            'department': case_info['department'],
            'pathogen': case_info['pathogen'],
            'date': case_info['date'],
            'content': text,
            'images': images,
            'tables': tables_html
        }
        
        print(f"  ✓ 标题: {case_data['title']}")
        print(f"  ✓ 科室: {case_data['department'] or '未指定'}")
        print(f"  ✓ 病原菌: {case_data['pathogen'] or '未指定'}")
        print(f"  ✓ 图片数量: {len(images)}")
        print(f"  ✓ 表格数量: {len(tables_html)}")
        
        return case_data
    
    except Exception as e:
        print(f"  ✗ 错误: {e}")
        import traceback
        traceback.print_exc()
        return None


def batch_convert_docx_to_json(input_folder, output_file):
    """
    批量转换文件夹中的所有docx文件
    """
    docx_files = list(Path(input_folder).glob('*.docx'))
    
    if not docx_files:
        print(f"在 {input_folder} 中未找到docx文件")
        return
    
    print(f"找到 {len(docx_files)} 个docx文件\n")
    
    all_cases = []
    for docx_file in docx_files:
        case_data = convert_docx_to_json(docx_file, output_file)
        if case_data:
            all_cases.append(case_data)
        print()
    
    if all_cases:
        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(all_cases, f, ensure_ascii=False, indent=2)
        
        print(f"✓ 成功转换 {len(all_cases)} 个病例")
        print(f"✓ JSON文件已保存到: {output_file}")
        
        print("\n统计信息:")
        departments = set([c['department'] for c in all_cases if c['department']])
        pathogens = set([c['pathogen'] for c in all_cases if c['pathogen']])
        with_images = len([c for c in all_cases if c['images']])
        with_tables = len([c for c in all_cases if c['tables']])
        
        print(f"  - 科室数量: {len(departments)}")
        print(f"  - 病原菌种类: {len(pathogens)}")
        print(f"  - 包含图片的病例: {with_images}")
        print(f"  - 包含表格的病例: {with_tables}")
        
        file_size = os.path.getsize(output_file) / 1024 / 1024
        print(f"  - JSON文件大小: {file_size:.2f} MB")
        
        if departments:
            print(f"\n科室列表: {', '.join(sorted(departments))}")
        if pathogens:
            print(f"病原菌列表: {', '.join(sorted(pathogens))}")
    else:
        print("✗ 没有成功转换任何文件")


def main():
    print("=" * 60)
    print("DOCX 到 JSON 批量转换工具（增强版）")
    print("支持：文字、图片、表格")
    print("=" * 60)
    print()
    
    current_dir = Path(__file__).parent
    input_folder = current_dir / "cases"
    
    if not input_folder.exists():
        print(f"请将所有docx文件放入以下文件夹:")
        print(f"  {input_folder}")
        print()
        input("按回车键创建文件夹并继续...")
        input_folder.mkdir(exist_ok=True)
        print(f"\n文件夹已创建: {input_folder}")
        print("请将docx文件放入该文件夹后重新运行此脚本")
        return
    
    output_file = current_dir / "converted_cases.json"
    
    batch_convert_docx_to_json(input_folder, output_file)
    
    print("\n" + "=" * 60)
    print("转换完成!")
    print("=" * 60)
    print("\n下一步:")
    print("1. 检查 converted_cases.json 文件内容")
    print("2. 如果有图片，上传到图床并更新JSON中的图片URL")
    print("3. 打开 index_large.html（支持大文件）")
    print("4. 导入JSON数据")


if __name__ == "__main__":
    main()