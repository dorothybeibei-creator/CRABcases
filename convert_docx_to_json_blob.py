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
    html = '<table border="1" style="border-collapse: collapse; width: 100%; margin: 10px 0;">'
    
    for row in table.rows:
        html += '<tr>'
        for cell in row.cells:
            cell_text = cell.text.strip().replace('\n', '<br>')
            html += f'<td style="border: 1px solid #ddd; padding: 8px;">{cell_text}</td>'
        html += '</tr>'
    
    html += '</table>'
    return html


def extract_images_as_base64(docx_path):
    """
    从docx文件中提取图片并转换为Base64
    按照文档中图片出现的顺序提取
    返回Base64编码的图片列表
    """
    images_base64 = []
    try:
        doc = Document(docx_path)
        
        # 按照文档中图片出现的顺序提取
        for block in iter_block_items(doc):
            if isinstance(block, Paragraph):
                # 检查段落是否包含图片
                pics = block._element.xpath('.//pic:pic')
                if pics:
                    for pic in pics:
                        try:
                            # 获取图片的blip
                            blip = pic.xpath('.//a:blip')[0]
                            embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                            
                            # 获取图片数据
                            image_part = doc.part.related_parts[embed]
                            image_data = image_part.blob
                            
                            # 获取图片扩展名
                            image_ext = image_part.content_type.split('/')[-1]
                            
                            image_base64 = base64.b64encode(image_data).decode('utf-8')
                            data_url = f"data:image/{image_ext};base64,{image_base64}"
                            
                            images_base64.append(data_url)
                        except Exception as e:
                            print(f"  警告: 无法提取图片 - {e}")
                            continue
    except Exception as e:
        print(f"  警告: 提取图片时出错 - {e}")
    
    return images_base64


def parse_case_info(text):
    """
    解析病例信息，提取标题、科室、病原菌、日期、医生信息
    """
    case_info = {
        'title': '',
        'department': '',
        'pathogen': '',
        'date': '',
        'doctor_name': '',
        'doctor_title': '',
        'hospital': ''
    }
    
    lines = text.split('\n')
    if lines:
        first_line = lines[0].strip()
        if first_line and len(first_line) < 100:
            case_info['title'] = first_line
    
    # 查找备选标题
    for line in lines:
        line = line.strip()
        if line.startswith('备选标题：') or line.startswith('备选标题:'):
            case_info['title'] = line.replace('备选标题：', '').replace('备选标题:', '').strip()
            break
    
    # 去掉标题中的"标题："或"原标题："前缀
    if case_info['title'].startswith('标题：') or case_info['title'].startswith('标题:'):
        case_info['title'] = case_info['title'].replace('标题：', '').replace('标题:', '').strip()
    elif case_info['title'].startswith('原标题：') or case_info['title'].startswith('原标题:'):
        case_info['title'] = case_info['title'].replace('原标题：', '').replace('原标题:', '').strip()
    
    doctor_patterns = [
        r'病例作者[：:]\s*([^-]+)-([^\n-]+)(?:-([^\n-]+))?',
        r'作者[：:]\s*([^-]+)-([^\n-]+)(?:-([^\n-]+))?',
    ]
    for pattern in doctor_patterns:
        match = re.search(pattern, text)
        if match:
            case_info['doctor_name'] = match.group(1).strip()
            case_info['hospital'] = match.group(2).strip()
            if match.group(3):
                case_info['department'] = match.group(3).strip()
            break
    
    department_patterns = [
        r'收治于[^科]*科',
        r'科室[：:]\s*([^\n]+)',
        r'所属科室[：:]\s*([^\n]+)',
    ]
    for pattern in department_patterns:
        match = re.search(pattern, text)
        if match:
            if '收治于' in match.group(0):
                department = match.group(0).split('于')[-1].strip()
                # 如果科室中包含医院名称，只保留科室部分
                if case_info['hospital'] and case_info['hospital'] in department:
                    department = department.replace(case_info['hospital'], '').strip()
                case_info['department'] = department
                break
            else:
                case_info['department'] = match.group(1).strip()
                break
    
    pathogen_patterns = [
        r'CRAB\s*\+\+{2,4}',
        r'CRAB\s*阳性',
        r'CRAB\s*感染',
        r'CRAB\s*致病',
        r'CRAB',
        r'培养\s*([A-Z]{2,10}\s*\+\+{2,4})',
        r'培养\s*([A-Z]{2,10}\s*阳性)',
        r'病原菌[：:]\s*([^\n]+)',
        r'致病菌[：:]\s*([^\n]+)',
        r'细菌[：:]\s*([^\n]+)',
    ]
    for pattern in pathogen_patterns:
        match = re.search(pattern, text)
        if match:
            if match.group(0).startswith('CRAB'):
                case_info['pathogen'] = 'CRAB'
                break
            else:
                case_info['pathogen'] = match.group(1).strip()
                break
    
    date_patterns = [
        r'（(\d{4})-(\d{1,2})-(\d{1,2})）',
        r'(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})',
        r'(\d{4})-(\d{1,2})-(\d{1,2})',
    ]
    for pattern in date_patterns:
        match = re.search(pattern, text)
        if match:
            if '(' in match.group(0):
                year, month, day = match.groups()
                case_info['date'] = f"{year}-{month.zfill(2)}-{day.zfill(2)}"
                break
            else:
                year, month, day = match.groups()
                case_info['date'] = f"{year}-{month.zfill(2)}-{day.zfill(2)}"
                break
    
    if not case_info['title']:
        case_info['title'] = "未命名病例"
    
    return case_info


def convert_docx_to_json_with_order(docx_path):
    """
    将单个docx文件转换为JSON格式
    保留图文混合顺序
    """
    try:
        print(f"正在处理: {docx_path}")
        
        doc = Document(docx_path)
        
        # 先提取所有图片
        images_base64 = extract_images_as_base64(docx_path)
        image_index = 0
        
        content_blocks = []
        
        for block in iter_block_items(doc):
            if isinstance(block, Paragraph):
                # 检查段落是否包含图片
                pics = block._element.xpath('.//pic:pic')
                if pics:
                    # 先添加文本（如果有）
                    if block.text.strip():
                        content_blocks.append({
                            'type': 'text',
                            'content': block.text.strip()
                        })
                    # 添加图片
                    for pic in pics:
                        if image_index < len(images_base64):
                            content_blocks.append({
                                'type': 'image',
                                'content': images_base64[image_index]
                            })
                            image_index += 1
                elif block.text.strip():
                    content_blocks.append({
                        'type': 'text',
                        'content': block.text.strip()
                    })
            elif isinstance(block, Table):
                table_html = table_to_html(block)
                content_blocks.append({
                    'type': 'table',
                    'content': table_html
                })
        
        full_text = '\n'.join([b['content'] for b in content_blocks if b['type'] == 'text'])
        case_info = parse_case_info(full_text)
        
        case_data = {
            'id': int(datetime.now().timestamp() * 1000),
            'title': case_info['title'],
            'department': case_info['department'],
            'pathogen': case_info['pathogen'],
            'date': case_info['date'],
            'doctor_name': case_info['doctor_name'],
            'doctor_title': case_info['doctor_title'],
            'hospital': case_info['hospital'],
            'content': content_blocks,
            'images': []
        }
        
        print(f"  ✓ 标题: {case_data['title']}")
        print(f"  ✓ 科室: {case_data['department'] or '未指定'}")
        print(f"  ✓ 病原菌: {case_data['pathogen'] or '未指定'}")
        print(f"  ✓ 医生: {case_data['doctor_name'] or '未指定'}")
        print(f"  ✓ 医院: {case_data['hospital'] or '未指定'}")
        print(f"  ✓ 内容块数量: {len(content_blocks)}")
        print(f"  ✓ 图片数量: {image_index}")
        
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
    
    # 过滤掉临时文件（以~$开头）
    docx_files = [f for f in docx_files if not f.name.startswith('~$')]
    
    if not docx_files:
        print(f"在 {input_folder} 中未找到docx文件")
        return
    
    print(f"找到 {len(docx_files)} 个docx文件\n")
    
    all_cases = []
    total_images = 0
    
    for docx_file in docx_files:
        case_data = convert_docx_to_json_with_order(docx_file)
        if case_data:
            all_cases.append(case_data)
            total_images += len(case_data['images'])
        print()
    
    if all_cases:
        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(all_cases, f, ensure_ascii=False, indent=2)
        
        file_size = os.path.getsize(output_file) / 1024 / 1024
        print(f"✓ 成功转换 {len(all_cases)} 个病例")
        print(f"✓ 总图片数量: {total_images}")
        print(f"✓ JSON文件大小: {file_size:.2f} MB")
        print(f"✓ JSON文件已保存到: {output_file}")
        
        print("\n统计信息:")
        departments = set([c['department'] for c in all_cases if c['department']])
        pathogens = set([c['pathogen'] for c in all_cases if c['pathogen']])
        with_images = len([c for c in all_cases if c['images']])
        
        print(f"  - 科室数量: {len(departments)}")
        print(f"  - 病原菌种类: {len(pathogens)}")
        print(f"  - 包含图片的病例: {with_images}")
        print(f"  - 平均每病例图片数: {total_images / len(all_cases):.1f}")
        
        if departments:
            print(f"\n科室列表: {', '.join(sorted(departments))}")
        if pathogens:
            print(f"病原菌列表: {', '.join(sorted(pathogens))}")
            
        if file_size > 50:
            print(f"\n⚠️  注意: JSON文件较大 ({file_size:.2f} MB)")
            print(f"   建议使用 index_blob.html (支持Blob存储)")
    else:
        print("✗ 没有成功转换任何文件")


def main():
    print("=" * 70)
    print("DOCX 到 JSON 批量转换工具（保留图文顺序版）")
    print("特点：图片不压缩，保持原始质量，保留图文混合顺序")
    print("=" * 70)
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
    
    output_file = current_dir / "converted_cases_with_images.json"
    
    batch_convert_docx_to_json(input_folder, output_file)
    
    print("\n" + "=" * 70)
    print("转换完成!")
    print("=" * 70)
    print("\n下一步:")
    print("1. 打开 index_blob.html（支持Blob存储，无大小限制）")
    print("2. 点击'导入数据'上传 converted_cases_with_images.json")
    print("3. 图片会自动转换为Blob格式存储，保持原始质量")


if __name__ == "__main__":
    main()