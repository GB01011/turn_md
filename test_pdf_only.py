import os
import fitz
import pdfplumber

print("开始测试 PDF 解析...", flush=True)

pdf_file = "test.pdf"
print(f"使用 pdfplumber 打开 {pdf_file}...", flush=True)
pdf_plum = pdfplumber.open(pdf_file)
print(f"PDF 页数: {len(pdf_plum.pages)}", flush=True)

for page_num in range(len(pdf_plum.pages)):
    print(f"\n处理第 {page_num + 1} 页...", flush=True)
    
    plum_page = pdf_plum.pages[page_num]
    print(f"  查找表格...", flush=True)
    tables = plum_page.find_tables()
    print(f"  找到 {len(tables)} 个表格", flush=True)
    
    print(f"  提取文本...", flush=True)
    text = plum_page.extract_text()
    if text:
        print(f"  文本长度: {len(text)}", flush=True)
    else:
        print(f"  无文本", flush=True)
    
    print(f"  提取表格内容...", flush=True)
    table_data = plum_page.extract_tables()
    print(f"  提取了 {len(table_data)} 个表格数据", flush=True)

print("\npdfplumber 处理完成", flush=True)
pdf_plum.close()

print("\n使用 PyMuPDF 打开...", flush=True)
pdf_fitz = fitz.open(pdf_file)
for page_num in range(len(pdf_fitz)):
    print(f"处理第 {page_num + 1} 页的图片...", flush=True)
    fitz_page = pdf_fitz[page_num]
    image_list = fitz_page.get_images(full=True)
    print(f"  找到 {len(image_list)} 张图片", flush=True)

pdf_fitz.close()
print("\n✅ PDF 解析测试完成！", flush=True)
