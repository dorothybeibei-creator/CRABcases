#!/usr/bin/env python3
from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
from docx import Document
import base64
import io
import re
import os
from PIL import Image

app = Flask(__name__)
CORS(app)

def parse_case_info(text):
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
    
    for line in lines:
        line = line.strip()
        if line.startswith('备选标题：') or line.startswith('备选标题:'):
            case_info['title'] = line.replace('备选标题：', '').replace('备选标题:', '').strip()
            break
    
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
        r'感染菌[：:]\s*([^\n]+)',
        r'检出病原菌[：:]\s*([^\n]+)',
        r'病原体[：:]\s*([^\n]+)',
    ]
    for pattern in pathogen_patterns:
        match = re.search(pattern, text)
        if match:
            if match.group(0).startswith('CRAB'):
                case_info['pathogen'] = 'CRAB'
                print(f"Found pathogen: {case_info['pathogen']}")
                break
            else:
                case_info['pathogen'] = match.group(1).strip()
                print(f"Found pathogen: {case_info['pathogen']}")
                break
    
    if not case_info['pathogen']:
        print("No pathogen found in text")
    
    date_patterns = [
        r'(\d{4})[年/](\d{1,2})[月/](\d{1,2})',
        r'(\d{4})-(\d{1,2})-(\d{1,2})',
    ]
    for pattern in date_patterns:
        match = re.search(pattern, text)
        if match:
            year = match.group(1)
            month = match.group(2).zfill(2)
            day = match.group(3).zfill(2)
            case_info['date'] = f"{year}-{month}-{day}"
            break
    
    return case_info

def extract_content_blocks(doc):
    content_blocks = []
    
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        
        for run in paragraph.runs:
            try:
                if hasattr(run, '_element') and run._element is not None:
                    drawing_elements = run._element.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/picture}pic')
                    for pic in drawing_elements:
                        blip_elements = pic.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
                        for blip in blip_elements:
                            embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                            if embed:
                                try:
                                    image_part = doc.part.related_parts[embed]
                                    image_data = image_part.blob
                                    image_ext = image_part.content_type.split('/')[-1]
                                    
                                    print(f"  Image found: {image_ext}, size: {len(image_data)} bytes")
                                    
                                    try:
                                        img = Image.open(io.BytesIO(image_data))
                                        
                                        if image_ext.lower() in ['tiff', 'tif', 'bmp', 'webp']:
                                            print(f"  Converting {image_ext} to JPEG")
                                            output = io.BytesIO()
                                            img.convert('RGB').save(output, format='JPEG', quality=95)
                                            image_data = output.getvalue()
                                            image_ext = 'jpeg'
                                        elif image_ext.lower() in ['png', 'gif']:
                                            print(f"  Converting {image_ext} to JPEG")
                                            output = io.BytesIO()
                                            if img.mode in ('RGBA', 'LA', 'P'):
                                                img = img.convert('RGB')
                                            img.save(output, format='JPEG', quality=95)
                                            image_data = output.getvalue()
                                            image_ext = 'jpeg'
                                        
                                        base64_data = base64.b64encode(image_data).decode('utf-8')
                                        content_blocks.append({
                                            'type': 'image',
                                            'content': f"data:image/{image_ext};base64,{base64_data}"
                                        })
                                        print(f"  Image processed successfully")
                                    except Exception as img_error:
                                        print(f"  Error processing image: {img_error}")
                                        try:
                                            base64_data = base64.b64encode(image_data).decode('utf-8')
                                            content_blocks.append({
                                                'type': 'image',
                                                'content': f"data:image/{image_ext};base64,{base64_data}"
                                            })
                                            print(f"  Using original image data")
                                        except Exception as e:
                                            print(f"  Error encoding image: {e}")
                                except Exception as e:
                                    print(f"Error extracting image: {e}")
            except Exception as e:
                print(f"Error processing run: {e}")
        
        if text:
            content_blocks.append({
                'type': 'text',
                'content': text
            })
    
    for table in doc.tables:
        table_html = '<table class="detail-table">'
        for row in table.rows:
            table_html += '<tr>'
            for cell in row.cells:
                table_html += f'<td>{cell.text}</td>'
            table_html += '</tr>'
        table_html += '</table>'
        content_blocks.append({
            'type': 'table',
            'content': table_html
        })
    
    return content_blocks

@app.route('/')
def index():
    return send_from_directory('.', 'index_mobile.html')

@app.route('/index_mobile.html')
def index_mobile():
    return send_from_directory('.', 'index_mobile.html')

@app.route('/index_readonly.html')
def index_readonly():
    return send_from_directory('.', 'index_readonly.html')

@app.route('/test_db.html')
def test_db():
    return send_from_directory('.', 'test_db.html')

@app.route('/upload-docx', methods=['POST'])
def upload_docx():
    print("Received upload request")
    
    if 'file' not in request.files:
        print("No file in request")
        return jsonify({'error': '没有文件'}), 400
    
    file = request.files['file']
    if file.filename == '':
        print("Empty filename")
        return jsonify({'error': '没有选择文件'}), 400
    
    if not file.filename.endswith('.docx'):
        print(f"Invalid file type: {file.filename}")
        return jsonify({'error': '只支持 .docx 文件'}), 400
    
    try:
        print(f"Processing file: {file.filename}")
        doc = Document(io.BytesIO(file.read()))
        
        full_text = '\n'.join([p.text for p in doc.paragraphs])
        case_info = parse_case_info(full_text)
        
        print(f"Extracted case info: {case_info}")
        
        content_blocks = extract_content_blocks(doc)
        print(f"Extracted {len(content_blocks)} content blocks")
        
        image_blocks = [block for block in content_blocks if block['type'] == 'image']
        print(f"Image blocks found: {len(image_blocks)}")
        for i, img_block in enumerate(image_blocks):
            print(f"  Image {i+1}: {img_block['content'][:50]}...")
        
        images = [block['content'] for block in content_blocks if block['type'] == 'image']
        print(f"Extracted {len(images)} images")
        
        result = {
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
        
        print("Successfully processed file")
        return jsonify(result)
    
    except Exception as e:
        print(f"Error processing file: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5001, debug=True)