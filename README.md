# X 临床病例集

一个用于管理和查看医疗病例的移动端网页应用。

## 功能特性

- 病例搜索和筛选
- 科室分类浏览
- 图片查看（支持全屏）
- 响应式设计（适配移动端）
- 支持DOCX文件批量导入
- 病例详情展示

## 文件说明

### 主要文件

- `index_mobile.html` - 管理员版本（支持上传和删除）
- `index_readonly.html` - 只读版本（仅查看）
- `server.py` - Flask服务器（处理文件上传）
- `batch_convert_final_v4.py` - 批量转换脚本（DOCX转JSON）

### 辅助文件

- `requirements.txt` - Python依赖
- `test_db.html` - 数据库测试页面
- `使用说明.md` - 详细使用说明

## 快速开始

### 安装依赖

```bash
pip install -r requirements.txt
```

### 启动服务器

```bash
python server.py
```

访问 `http://localhost:5000` 查看应用。

## 批量转换DOCX文件

```bash
python batch_convert_final_v4.py
```

## 项目结构

```
CRAB CASE/
├── cases/              # 病例DOCX文件
├── index_mobile.html   # 管理员版本
├── index_readonly.html # 只读版本
├── server.py           # Flask服务器
├── batch_convert_final_v4.py  # 批量转换脚本
└── requirements.txt    # Python依赖
```

## 技术栈

- 前端：HTML, CSS, JavaScript
- 后端：Python Flask
- 数据存储：IndexedDB（客户端）
- 图片处理：Base64编码

## 注意事项

- 病例数据存储在浏览器IndexedDB中
- 图片使用Base64编码，注意文件大小
- 建议定期备份病例数据

## 许可证

版权所有 © 2024
