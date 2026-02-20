#!/usr/bin/env python3
import json

data = json.load(open('all_cases.json'))

print(f'总病例数: {len(data)}')
print(f'总图片数: {sum([len(c["images"]) for c in data])}')

print(f'\n科室列表:')
depts = set([c['department'] for c in data if c['department']])
for dept in sorted(depts):
    print(f'  - {dept}')

print(f'\n前3个病例的图片数:')
for i in range(min(3, len(data))):
    print(f'  {i+1}. {data[i]["title"][:50]}... -> {len(data[i]["images"])} 张图片')
