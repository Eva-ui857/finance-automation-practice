#**银行PDF电子回单的自动识别**
#本项目使用 Python 批量处理银行 PDF 电子回单。程序通过 PyMuPDF 将 PDF 页面转换为图片，再利用 NumPy 和 PIL 检测页面中的空白区域，根据空白位置自动裁剪并保存单张回单，最后汇总所有输出路径，方便后续查看和整理
#一、批量处理银行PDF电子回单
import pymupdf
import numpy as np
from PIL import Image
import os
输入位置="data"
输出位置="输出结果/银行回单分割结果"
pdf_files=[]
for file_name in os.listdir(输入位置):
    if file_name.lower().endswith(".pdf"):
        pdf_files.append(file_name)
for file_name in pdf_files:
    pdf路径=os.path.join(输入位置,file_name)
def pdf变成图像函数(pdf路径,zoom=2.5):
    file_name=os.path.basename(pdf路径)
    doc=pymupdf.open(pdf路径)
    缩放=pymupdf.Matrix(zoom,zoom)
    图像路径列表=[]
    for page in doc:
        渲染=page.get_pixmap(matrix=缩放)
        图像名称=f"{file_name}_页面：{page.number}.png"
        图像路径=os.path.join(输出位置,图像名称)
        渲染.save(图像路径)
        图像路径列表.append(图像路径)

        print(f"已生成的页面图片：{图像路径}")
    doc.close()
    return 图像路径列表
def 空白检测函数_只搜中间有效区域(
    图像路径,
    threshold=240,
    white_ratio_threshold=0.99,
    top_margin_ratio=0.15,
    bottom_margin_ratio=0.15,
    最小空白高度比例=0.02):
    
    图片 = Image.open(图像路径).convert("L")
    图片数组 = np.array(图片)
    总高度 = 图片数组.shape[0]

    最小空白高度 = int(总高度 * 最小空白高度比例)

    search_start = int(总高度 * top_margin_ratio)
    search_end = int(总高度 * (1 - bottom_margin_ratio))
    检测范围 = 图片数组[search_start:search_end, :]

    白色比例 = (检测范围 > threshold).mean(axis=1)
    空白行 = 白色比例 > white_ratio_threshold

    检测范围空白部分 = []
    空白起点 = None

    for 行号, 布尔判断 in enumerate(空白行):
        if 布尔判断 and 空白起点 is None:
            空白起点 = 行号

        elif not 布尔判断 and 空白起点 is not None:
            空白终点 = 行号
            检测范围空白部分.append((空白起点, 空白终点))
            空白起点 = None

    if 空白起点 is not None:
        空白终点 = len(空白行)
        检测范围空白部分.append((空白起点, 空白终点))

    原图空白区域 = []

    for 空白范围起点, 空白范围终点 in 检测范围空白部分:
        原图起点 = search_start + 空白范围起点
        原图终点 = search_start + 空白范围终点
        原图空白区域.append((原图起点, 原图终点))

    过滤后空白区域 = []

    print("所有空白区域及高度：")

    for 起点, 终点 in 原图空白区域:
        高度 = 终点 - 起点
        print(f"空白区域：{起点}～{终点}，高度：{高度}")

        if 高度 >= 最小空白高度:
            过滤后空白区域.append((起点, 终点))

    print(f"最小空白高度：{最小空白高度}")
    print(f"过滤后保留的空白区域：{过滤后空白区域}")

    return 过滤后空白区域, 总高度
def 自动分割图片(图像路径, 最大分割次数=5):
    图片 = Image.open(图像路径)
    宽度, 高度 = 图片.size
    print(f"\n图片尺寸：{宽度} × {高度}")

    原图空白区域, 图片总高度 = 空白检测函数_只搜中间有效区域(图像路径)
    print(f"检测到的空白区域：{原图空白区域}")

    if len(原图空白区域) == 0:
        print("没有检测到回单之间的空白，需要手动检查。")
        return []

    if len(原图空白区域) > 最大分割次数:
        print("检测到的空白区域仍然过多，需要调整参数。")
        return []

    分割线列表 = []

    for 空白起点, 空白终点 in 原图空白区域:
        分割位置 = (空白起点 + 空白终点) // 2
        分割线列表.append(分割位置)
        print(f"空白区域：{空白起点}～{空白终点}，分割线位置：{分割位置}")

    边界列表 = [0] + 分割线列表 + [高度]
    回单数量 = len(边界列表) - 1
    print(f"预计分割成 {回单数量} 张回单")

    分割图片路径列表 = []
    基础名称 = os.path.splitext(os.path.basename(图像路径))[0]

    for i in range(回单数量):
        顶部 = 边界列表[i]
        底部 = 边界列表[i + 1]

        裁剪区域 = (0, 顶部, 宽度, 底部)
        回单图片 = 图片.crop(裁剪区域)

        输出名称 = f"{基础名称}_回单_{i + 1}.png"
        输出路径 = os.path.join(输出位置, 输出名称)

        回单图片.save(输出路径)
        分割图片路径列表.append(输出路径)

        print(f"第 {i + 1} 张回单已经保存：{输出路径}")

    return 分割图片路径列表
全部分割结果 = []
for file_name in pdf_files:
    pdf路径 = os.path.join(输入位置, file_name)
    print(f"正在处理：{file_name}")

    try:
        页面图像列表 = pdf变成图像函数(pdf路径)

        for 图像路径 in 页面图像列表:
            print(f"\n正在分割：{图像路径}")

            分割图片路径列表 = 自动分割图片(图像路径)
            全部分割结果.extend(分割图片路径列表)

    except Exception as e:
        print(f"处理失败：{file_name}")
        print(f"错误信息：{e}")
## 二、银行回单内容提取
from aip import AipOcr
APP_ID="你的APP_ID"
API_KEY="你的API_KEY"
SECRET_KEY="你的SECRET_KEY"
ocr接口=AipOcr(APP_ID,API_KEY,SECRET_KEY)
图片路径="输出结果/银行回单分割结果/中国银行银行回单.pdf_页面：1_回单_1.png"
with open(图片路径,"rb") as f:
    图片数据=f.read()
options={"language_type":"CHN_ENG","detect_direction":"true"}
result=ocr接口.basicAccurate(图片数据,options)
#批量自动识别银行电子回单
import os
import pandas as pd
from aip import AipOcr
APP_ID="你的APP_ID"
API_KEY="你的API_KEY"
SECRET_KEY="你的SECRET_KEY"
client = AipOcr(APP_ID, API_KEY, SECRET_KEY)
图片文件夹 = "输出结果/银行回单分割结果"
结果列表 = []
for file_name in os.listdir(图片文件夹):
    if not file_name.lower().endswith(".png"):
        continue

    图片路径 = os.path.join(图片文件夹, file_name)

    with open(图片路径, "rb") as f:
        图片数据 = f.read()

    result = client.basicAccurate(图片数据, {"language_type": "CHN_ENG", "detect_direction": "true"})

    if "words_result" in result:
        全部文字 = "\n".join(item["words"] for item in result["words_result"])
    else:
        全部文字 = "识别失败：" + str(result)

    结果列表.append({"图片名称": file_name,"识别文字": 全部文字})
结果表 = pd.DataFrame(结果列表)
结果表.to_excel("输出结果/批量自动识别银行回单OCR结果.xlsx", index=False)
#  三、将文本信息导入EXCEL
import os
import re
import pandas as pd
import openpyxl
输出路径=os.path.join("输出结果","最终版银行回单OCR识别结果_.xlsx")
def 提取回单信息(全部文字):
    回单信息={"电子回单号码": "","金额": "","付款人名称": "","付款人账号": "","付款人开户行": "","收款人名称": "","收款人账号": "",
        "收款人开户行": ""}
    金额匹配 = re.search(r"(?:金额|小写金额|大写金额|CNY|RMB)[：:\s]*([0-9,]+\.\d+)",全部文字)
    if 金额匹配:
        回单信息["金额"] = 金额匹配.group(1).replace(",", "")
    号码匹配 = re.search(r"(?:电子回单号码|回单号码)[:：]?\s*([0-9A-Za-z-]+)",全部文字)
    if 号码匹配:
        回单信息["电子回单号码"] = 号码匹配.group(1)
    
    字段列表 = ["付款人名称","付款人账号","付款人开户行","收款人名称","收款人账号","收款人开户行"] 
    for 字段 in 字段列表:
        匹配结果 = re.search(rf"{字段}[:：]?\s*([^\n]+)",全部文字)
        if 匹配结果:
            回单信息[字段] = 匹配结果.group(1).strip()
    return 回单信息
整理后的数据列表 = []
for i in 结果列表:
    图片名称 = i["图片名称"]
    全部文字 = i["识别文字"]

    回单信息 = 提取回单信息(全部文字)

    一行数据 = {"图片名称": 图片名称,"识别文字": 全部文字,
            "电子回单号码": 回单信息["电子回单号码"],"金额": 回单信息["金额"],
            "付款人名称": 回单信息["付款人名称"],"付款人账号": 回单信息["付款人账号"],
            "付款人开户行": 回单信息["付款人开户行"],"收款人名称": 回单信息["收款人名称"],
            "收款人账号": 回单信息["收款人账号"],"收款人开户行": 回单信息["收款人开户行"],}

    整理后的数据列表.append(一行数据)
列表列名 = [
    "图片名称",
    "电子回单号码",
    "金额",
    "付款人名称",
    "付款人账号",
    "付款人开户行",
    "收款人名称",
    "收款人账号",
    "收款人开户行",
    "识别文字"]
最终结果表 = pd.DataFrame(整理后的数据列表,columns=列表列名)
最终结果表.to_excel(输出路径,sheet_name="回单识别结果",index=False)
工作簿 = openpyxl.load_workbook(输出路径)
工作表 = 工作簿["回单识别结果"]
for 当前行号 in range(2, 工作表.max_row + 1):
    工作表.cell(当前行号, 5).number_format = "@"
    工作表.cell(当前行号, 8).number_format = "@"
工作簿.save(输出路径)


