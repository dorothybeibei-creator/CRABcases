#!/usr/bin/env python3
import json

data = json.load(open('all_cases.json'))

print('科室列表:')
depts = set([c['department'] for c in data if c['department']])
for dept in sorted(depts):
    print(f'  - {dept}')

print(f'\n总病例数: {len(data)}')
print(f'有科室的病例数: {len([c for c in data if c["department"]])}')
print(f'无科室的病例数: {len([c for c in data if not c["department"]])}')

print('\n前3个病例的科室:')
for i in range(min(3, len(data))):
    print(f'  {i+1}. {data[i]["title"][:50]}... -> {data[i]["department"]}')
