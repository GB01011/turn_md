import os
import sys

print("="*40, flush=True)
print("      文档解析测试程序启动      ", flush=True)
print("="*40, flush=True)

base_dir = os.path.dirname(os.path.abspath(__file__))
print(f"项目目录: {base_dir}", flush=True)

# 导入解析器
print("\n正在导入 DocumentParser...", flush=True)
from document_parser import DocumentParser

# 创建解析器实例
print("正在创建解析器实例...", flush=True)
parser = DocumentParser(output_dir="output")
print(f"输出目录: {parser.output_dir}", flush=True)
print(f"图片目录: {parser.img_dir}", flush=True)

# 检查测试文件
pdf_file = os.path.join(base_dir, "test.pdf")
docx_file = os.path.join(base_dir, "test.docx")

print(f"\n检查文件:")
print(f"  test.pdf 存在: {os.path.exists(pdf_file)}", flush=True)
print(f"  test.docx 存在: {os.path.exists(docx_file)}", flush=True)

# 解析 PDF
if os.path.exists(pdf_file):
    print("\n开始解析 test.pdf...", flush=True)
    try:
        parser.process_file("test.pdf")
        print("test.pdf 解析完成", flush=True)
    except Exception as e:
        print(f"test.pdf 解析失败: {e}", flush=True)
        import traceback
        traceback.print_exc()
else:
    print("test.pdf 不存在", flush=True)

# 解析 DOCX
if os.path.exists(docx_file):
    print("\n开始解析 test.docx...", flush=True)
    try:
        parser.process_file("test.docx")
        print("test.docx 解析完成", flush=True)
    except Exception as e:
        print(f"test.docx 解析失败: {e}", flush=True)
        import traceback
        traceback.print_exc()
else:
    print("test.docx 不存在", flush=True)

print("\n全部任务执行完毕！", flush=True)
