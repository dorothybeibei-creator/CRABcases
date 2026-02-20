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
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn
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
    else:
        parent_elm = parent.element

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
            html += f'<td style="padding: 8px; border: 1px solid #ddd;">{cell_text}</td>'
        html += '</tr>'
    
    html += '</table>'
    return html


def extract_images_from_docx(doc):
    """
    从DOCX文档中提取图片
    """
    images = []
    image_count = 0
    
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            try:
                image_data = rel.target_part.blob
                image_ext = rel.target_ref.split('.')[-1].lower()
                
                base64_data = base64.b64encode(image_data).decode('utf-8')
                images.append(f"data:image/{image_ext};base64,{base64_data}")
                image_count += 1
            except Exception as e:
                print(f"    警告: 图片提取失败 - {str(e)}")
    
    return images, image_count


def parse_case_info(text):
    """
    从文本中提取病例信息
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

    for line in lines:
        line = line.strip()

        department_patterns = [
            r'(重症医学科|呼吸科|急诊科|感染科|血液科|神经科|神经外科|器官移植科)',
            r'(\w+重症医学科|\w+呼吸科|\w+急诊科|\w+感染科|\w+血液科)',
        ]
        for pattern in department_patterns:
            match = re.search(pattern, line)
            if match and not case_info['department']:
                dept = match.group(1)
                if len(dept) >= 2 and '科' in dept:
                    case_info['department'] = dept
                    break

        pathogen_patterns = [
            r'(CRAB|CRKP|CRE|MRSA|VRE|PDR-AB|XDR-AB|MDR-AB)',
            r'(鲍曼不动杆菌|肺炎克雷伯菌|大肠埃希菌|金黄色葡萄球菌)',
        ]
        for pattern in pathogen_patterns:
            match = re.search(pattern, line, re.IGNORECASE)
            if match and not case_info['pathogen']:
                case_info['pathogen'] = match.group(1)
                break

        date_patterns = [
            r'(\d{4}年\d{1,2}月\d{1,2}日)',
            r'(\d{4}-\d{1,2}-\d{1,2})',
            r'(\d{1,2}/\d{1,2}/\d{4})',
        ]
        for pattern in date_patterns:
            match = re.search(pattern, line)
            if match and not case_info['date']:
                case_info['date'] = match.group(1)
                break

        hospital_patterns = [
            r'([^\s，。；：！？]+医院)',
            r'([^\s，。；：！？]+大学[^\s，。；：！？]+医院)',
            r'([^\s，。；：！？]+医学院[^\s，。；：！？]+医院)',
        ]
        for pattern in hospital_patterns:
            match = re.search(pattern, line)
            if match and not case_info['hospital']:
                hospital = match.group(1)
                if len(hospital) >= 3:
                    case_info['hospital'] = hospital
                    break

    return case_info


def extract_from_filename(filename):
    """
    从文件名中提取医生姓名和标题
    文件名格式：【状态】医生姓名-标题.docx 或 医生姓名-标题.docx
    """
    filename = filename.replace('.docx', '')
    
    title = ''
    doctor_name = ''
    
    match = re.match(r'^【.+?】(.+?)-(.+)$', filename)
    if match:
        before_dash = match.group(1).strip()
        title = match.group(2).strip()
        
        before_dash = re.sub(r'^【.+?】', '', before_dash)
        before_dash = re.sub(r'^【专家点评待补充】', '', before_dash)
        before_dash = re.sub(r'^【已修改】', '', before_dash)
        before_dash = re.sub(r'^【已交付】', '', before_dash)
        before_dash = re.sub(r'^【已审核】', '', before_dash)
        before_dash = re.sub(r'^【已校正】', '', before_dash)
        before_dash = before_dash.strip()
        
        doctor_match = re.search(r'([张王李赵刘陈杨黄周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田任姜范方石姚谭廖邹熊金陆郝孔白崔康毛邱秦江史顾侯邵孟龙万段漕钱汤尹黎易常武乔贺赖龚文庞樊兰殷施陶洪翟安颜倪严牛温芦季俞章鲁葛伍韦申尤毕聂丛焦向柳邢路岳齐沿梅莫庄辛管祝左涂谷祁时舒耿牟卜路詹关苗凌费纪靳盛童欧甄项曲成游阳裴席卫查屈鲍位覃霍翁隋植甘景薄单包司柏宁尚柯仲银山柴韦能乌孙]{2,4})', before_dash)
        if doctor_match:
            doctor_name = doctor_match.group(1)
    else:
        match = re.match(r'^(.+?)-(.+?)\.docx$', filename)
        if match:
            doctor_name = match.group(1).strip()
            title = match.group(2).strip()
        else:
            title = filename
    
    return doctor_name, title


def extract_content_blocks(doc):
    """
    提取文档内容块（文本、表格）
    """
    content_blocks = []
    
    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if text:
                content_blocks.append({
                    'type': 'text',
                    'content': text
                })
        elif isinstance(block, Table):
            table_html = table_to_html(block)
            content_blocks.append({
                'type': 'table',
                'content': table_html
            })
    
    return content_blocks


def convert_docx_to_json(docx_path):
    """
    将单个DOCX文件转换为JSON格式
    """
    try:
        print(f"正在处理: {os.path.basename(docx_path)}")
        
        doc = Document(docx_path)
        text = '\n'.join([para.text for para in doc.paragraphs])
        
        case_info = parse_case_info(text)
        
        doctor_from_filename, title_from_filename = extract_from_filename(os.path.basename(docx_path))
        
        if title_from_filename and not case_info['title']:
            case_info['title'] = title_from_filename
        
        if doctor_from_filename and not case_info['doctor_name']:
            case_info['doctor_name'] = doctor_from_filename
        
        content_blocks = extract_content_blocks(doc)
        images, image_count = extract_images_from_docx(doc)
        
        result = {
            'id': int(datetime.now().timestamp() * 1000000),
            'title': case_info['title'],
            'department': case_info['department'],
            'pathogen': case_info['pathogen'],
            'date': case_info['date'],
            'doctor_name': case_info['doctor_name'],
            'doctor_title': case_info['doctor_title'],
            'hospital': case_info['hospital'],
            'content': content_blocks,
            'images': images
        }
        
        print(f"  ✓ 成功: {result['title']}")
        print(f"    - 科室: {result['department']}")
        print(f"    - 病原菌: {result['pathogen']}")
        print(f"    - 医生: {result['doctor_name']}")
        print(f"    - 医院: {result['hospital']}")
        print(f"    - 图片: {image_count} 张")
        
        return result, None
        
    except Exception as e:
        print(f"  ✗ 失败: {os.path.basename(docx_path)}")
        print(f"    错误: {str(e)}")
        return None, os.path.basename(docx_path)


def batch_convert(input_folder, output_file):
    """
    批量转换文件夹中的所有DOCX文件
    """
    print("=" * 80)
    print("开始批量转换 DOCX 文件")
    print("=" * 80)
    
    docx_files = [f for f in os.listdir(input_folder) if f.endswith('.docx')]
    docx_files.sort()
    
    print(f"\n找到 {len(docx_files)} 个文件\n")
    
    all_cases = []
    failed_files = []
    total_images = 0
    
    for i, filename in enumerate(docx_files, 1):
        print(f"[{i}/{len(docx_files)}]", end=" ")
        
        docx_path = os.path.join(input_folder, filename)
        case, failed_file = convert_docx_to_json(docx_path)
        
        if case:
            all_cases.append(case)
            total_images += len(case['images'])
        if failed_file:
            failed_files.append(failed_file)
        
        print()
    
    print("=" * 80)
    print(f"转换完成！")
    print(f"  成功: {len(all_cases)} 个病例")
    print(f"  失败: {len(failed_files)} 个文件")
    print(f"  总图片: {total_images} 张")
    print("=" * 80)
    
    if failed_files:
        print("\n失败的文件:")
        for f in failed_files:
            print(f"  - {f}")
        print()
    
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(all_cases, f, ensure_ascii=False, indent=2)
    
    print(f"\nJSON 文件已保存到: {output_file}")
    file_size = os.path.getsize(output_file) / 1024 / 1024
    print(f"文件大小: {file_size:.2f} MB")
    
    return all_cases, failed_files


if __name__ == '__main__':
    input_folder = '/Users/dorothyshi/Desktop/TraeCRABcases'
    output_file = '/Users/dorothyshi/Documents/trae_projects/CRAB_ CASE/all_cases.json'
    
    all_cases, failed_files = batch_convert(input_folder, output_file)
