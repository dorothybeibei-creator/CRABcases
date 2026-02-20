#!/usr/bin/env python3
import json

data = json.load(open('all_cases.json'))

print('前3个病例的完整信息:')
for i in range(min(3, len(data))):
    case = data[i]
    print(f'\n=== 病例 {i+1} ===')
    print(f'标题: {case["title"]}')
    print(f'科室: {case["department"]}')
    print(f'病原菌: {case["pathogen"]}')
    print(f'医生: {case["doctor_name"]}')
    print(f'医院: {case["hospital"]}')
    print(f'图片数量: {len(case["images"])}')
    print(f'内容块数量: {len(case["content"])}')
    print(f'\n前3个内容块:')
    for j in range(min(3, len(case["content"]))):
        block = case["content"][j]
        print(f'  {j+1}. 类型: {block["type"]}')
        if block["type"] == "text":
            print(f'     内容: {block["content"][:100]}...')
        elif block["type"] == "image":
            print(f'     图片: {block["content"][:50]}...')
        elif block["type"] == "table":
            print(f'     表格: {block["content"][:100]}...')
