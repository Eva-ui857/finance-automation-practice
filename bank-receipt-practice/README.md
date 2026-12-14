# 银行 PDF 电子回单自动识别

## 项目用途
本项目用于批量处理银行电子回单 PDF，将 PDF 页面转换为图片，再根据回单之间的横向空白区域自动分割单张回单，为后续 OCR 识别和 Excel 结构化整理做准备。

## 主要功能
- PDF 页面转换为图片
- 根据空白区域自动检测并分割回单
- 支持调整灰度阈值、最小空白高度和白色像素比例
- 后续接入 OCR，提取回单关键字段
- 将识别结果整理到 Excel

## 使用的库
- PyMuPDF
- NumPy
- Pillow
- openpyxl

## 运行方法
1. 安装依赖：`pip install -r requirements.txt`
2. 将待处理的 PDF 放入指定文件夹
3. 修改代码中的输入路径和输出路径
4. 运行 Python 文件

## 可调参数
- gray_threshold：灰度阈值
- min_gap_height：最小空白高度
- white_ratio_threshold：白色像素比例阈值

## 注意事项
- 本项目仅用于学习和练习
- 不上传真实银行回单和企业数据
- 示例图片均已脱敏
- API 密钥通过环境变量管理，不写入代码
