import os
import re
import pdfplumber
from pdf2image import convert_from_path
import pytesseract

# 设置 Tesseract OCR 路径（Windows 需要指定，Linux/Mac 通常不需要）
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

def extract_invoice_number_from_pdf(pdf_path):
    # 1. 尝试直接解析 PDF 文本
    with pdfplumber.open(pdf_path) as pdf:
        full_text = ""
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                full_text += text + "\n"

    # 2. 在文本中匹配发票号码（8~10位数字）
    if full_text.strip():
        match = re.search(r'发票号码[:：]?\s*(\d{8,30})', full_text)
        if match:
            print(f"直接解析文本找到发票号码: {match.group(1)}")
            return match.group(1)

    print("PDF 文本提取失败或未找到发票号码，尝试 OCR 识别...")
    return None
    # 3. 如果没匹配到，就转成图片再用 OCR
    pages = convert_from_path(pdf_path, dpi=300)
    ocr_text = ""
    for img in pages:
        ocr_text += pytesseract.image_to_string(img, lang='chi_sim') + "\n"

    match = re.search(r'发票号码[：:\uFE55\u02F8\u2236]?\s*(\d{8,10})', ocr_text)
    if match:
        return match.group(1)

    return None

def extract_company_name_from_pdf(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue  # 这一页可能没有文字层，跳过
            
            # 用正则匹配“名称: xxx” 或 “名称：xxx”
            matches = re.findall(r'名称[:：]([^\s]+)', text)
            if matches:
                if len(matches) > 1:
                    company_name = matches[1].strip()
                    # 有些 PDF 后面会有多余换行或空格，处理一下
                    company_name = company_name.split()[0]
                    return company_name
                else:
                    print(f"匹配到一个公司名称: {matches[0]}")
                    return None
                    
    return None

def extract_amount_from_pdf(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue  # 这一页可能没有文字层，跳过
            
            # 用正则匹配“（小写）”
            match = re.search(r"（小写）¥\s*(\d+\.\d{2})", text)
            if match:
                amount = match.group(1).strip()
                # 有些 PDF 后面会有多余换行或空格，处理一下
                amount = amount.split()[0]
                return amount
            
                    
    return None

def create_xlsx(file_path, content):
    from openpyxl import Workbook

    # 1. 创建一个新的 Excel 工作簿
    wb = Workbook()

    # 2. 选择默认的活动工作表
    ws = wb.active

    keys = list(content.keys())

    # 3. 设置表头
    ws.append(keys)

    for i in range(len(content[keys[0]])):
        row = []
        for key in keys:
            row.append(content[key][i])
        ws.append(row)

    # 4. 保存 Excel 文件
    wb.save(file_path)

    print(f"Excel 创建完成：{file_path}")

def extract_all_from_tickets(folder_path):
    save_dict = {
        '物品名称': [],
        '发票号码': [],
        '公司名称': [],
        '金额': []
    }
    unfinded_file = []
    for file in os.listdir(folder_path):
        if file.endswith('.pdf'):
            print(f"正在处理文件: {file}")
            pdf_file = os.path.join(folder_path, file)
            invoice_number = extract_invoice_number_from_pdf(pdf_file)
            if invoice_number:
                print(f"{pdf_file} -> 发票号码: {invoice_number}")
            else:
                print(f"{pdf_file} -> 未找到发票号码")
                unfinded_file.append(file)
                continue
            company_name = extract_company_name_from_pdf(pdf_file)
            if company_name:
                print(f"{pdf_file} -> 公司名称: {company_name}")
            else:
                print(f"{pdf_file} -> 未找到公司名称")
                unfinded_file.append(file)
                continue
            amount = extract_amount_from_pdf(pdf_file)
            if amount:
                print(f"{pdf_file} -> 金额: {amount}")
            else:
                print(f"{pdf_file} -> 未找到金额")
                unfinded_file.append(file)
                continue
            object_name = file.split('-')[0]
            save_dict['物品名称'].append(object_name)
            save_dict['发票号码'].append(invoice_number)
            save_dict['公司名称'].append(company_name)
            save_dict['金额'].append(amount)
    if unfinded_file:
        print("以下文件未能成功提取信息:")
        for file in unfinded_file:
            print(file)
    return save_dict
    

if __name__ == "__main__":
    # create_xlsx('./test.xlsx', save_dict)
    save_dict = extract_all_from_tickets('../水池区网络搭建/')
    create_xlsx('./test.xlsx', save_dict)
    print("所有发票信息已提取并保存到 test.xlsx")



