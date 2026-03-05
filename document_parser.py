import os
import re
import fitz
import pdfplumber
import docx
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from PIL import Image
import io

class DocumentParser:
    """
    文档解析器：支持将 Word 和 PDF 转换为带有图片和表格的 Markdown 文件
    """
    def __init__(self, output_dir="output"):
        # 获取当前脚本所在绝对路径，确保生成的文件夹就在项目根目录
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        self.output_dir = os.path.join(self.base_dir, output_dir)
        self.img_dir = os.path.join(self.output_dir, "images")
        
        # 初始化输出目录
        os.makedirs(self.output_dir, exist_ok=True)
        os.makedirs(self.img_dir, exist_ok=True)

    def _clean_text(self, text):
        """清洗文本：去除多余空白和换行符"""
        if not text:
            return ""
        # 替换多个连续换行为两个，保持Markdown段落间距
        text = re.sub(r'\n{3,}', '\n\n', text)
        return text.strip()

    def _table_to_markdown(self, table_data):
        """将二维数组格式的表格转换为 Markdown 格式字符串"""
        if not table_data or not table_data[0]:
            return ""
        
        md_table = "\n"
        for i, row in enumerate(table_data):
            # 处理单元格内的换行，防止破坏 Markdown 表格结构，用 <br> 替代换行
            clean_row = [str(cell).replace('\n', '<br>').strip() if cell else " " for cell in row]
            md_table += "| " + " | ".join(clean_row) + " |\n"
            
            # 第一行结束后，插入表头下方的分隔线
            if i == 0:
                md_table += "| " + " | ".join(["---"] * len(row)) + " |\n"
        
        return md_table + "\n"

    def parse_pdf(self, file_path):
        """解析 PDF 文件：提取文本、表格（坐标过滤去重）、图片"""
        filename = os.path.basename(file_path).replace('.pdf', '')
        md_content = f"# {filename}\n\n"
        
        print(f"  打开 PDF 文件: {filename}", flush=True)
        pdf_plum = pdfplumber.open(file_path)
        pdf_fitz = fitz.open(file_path)
        print(f"  PDF 总页数: {len(pdf_plum.pages)}", flush=True)

        for page_num in range(len(pdf_plum.pages)):
            print(f"    处理第 {page_num + 1} 页...", flush=True)
            plum_page = pdf_plum.pages[page_num]
            fitz_page = pdf_fitz[page_num]

            # 1. 获取当前页的所有表格及其边界框 (bounding box)
            tables = plum_page.find_tables()
            table_bboxes = [table.bbox for table in tables]

            # 2. 提取文本（高级技巧：过滤掉表格区域内的文本，防止数据在Markdown中重复出现两次）
            def not_within_bboxes(obj):
                if obj.get('object_type') == 'char':
                    obj_mid_y = (obj['top'] + obj['bottom']) / 2
                    obj_mid_x = (obj['x0'] + obj['x1']) / 2
                    for bbox in table_bboxes:
                        x0, top, x1, bottom = bbox
                        if (x0 <= obj_mid_x <= x1) and (top <= obj_mid_y <= bottom):
                            return False
                return True

            filtered_page = plum_page.filter(not_within_bboxes)
            text = filtered_page.extract_text()
            if text:
                md_content += self._clean_text(text) + "\n\n"

            # 3. 提取表格并转为 Markdown 语法
            for table in plum_page.extract_tables():
                md_content += self._table_to_markdown(table)

            # 4. 提取图片 (使用 PyMuPDF 获取底层图片流，PIL保存)
            image_list = fitz_page.get_images(full=True)
            for img_index, img in enumerate(image_list):
                xref = img[0]
                base_image = pdf_fitz.extract_image(xref)
                image_bytes = base_image["image"]
                image_ext = base_image["ext"]
                
                img_name = f"{filename}_p{page_num+1}_img{img_index+1}.{image_ext}"
                img_path = os.path.join(self.img_dir, img_name)
                
                # 使用 PIL 处理并保存图片 (满足技术选型要求)
                image = Image.open(io.BytesIO(image_bytes))
                image.save(img_path)
                
                # 在 Markdown 中插入相对路径的图片引用
                md_content += f"![Image](./images/{img_name})\n\n"

        pdf_plum.close()
        pdf_fitz.close()
        return md_content

    def parse_word(self, file_path):
        """解析 Word 文件：识别样式和格式（标题、列表、加粗、斜体等），转换为有格式的 Markdown"""
        filename = os.path.basename(file_path).replace('.docx', '')
        md_content = f"# {filename}\n\n"
        
        doc = docx.Document(file_path)

        # 1. 遍历底层 XML 元素，识别样式和格式
        for block in doc.element.body:
            if isinstance(block, CT_P):
                p = Paragraph(block, doc)
                
                # 识别段落样式
                style_name = p.style.name if p.style else ""
                text_content = ""
                
                # 处理段落内的格式化文本（加粗、斜体、下划线等）
                for run in p.runs:
                    if not run.text.strip():
                        text_content += run.text  # 保留空格
                        continue
                    
                    formatted_text = run.text
                    # 按优先级应用格式
                    if run.bold:
                        formatted_text = f"**{formatted_text}**"
                    if run.italic:
                        formatted_text = f"*{formatted_text}*"
                    if run.underline:
                        formatted_text = f"<u>{formatted_text}</u>"
                    
                    text_content += formatted_text
                
                if not text_content.strip():
                    continue
                
                # 根据样式名称转换为 Markdown 格式（Word 内置样式名称）
                if "Heading 1" in style_name:
                    md_content += f"# {text_content.strip()}\n\n"
                elif "Heading 2" in style_name:
                    md_content += f"## {text_content.strip()}\n\n"
                elif "Heading 3" in style_name:
                    md_content += f"### {text_content.strip()}\n\n"
                elif "Heading 4" in style_name:
                    md_content += f"#### {text_content.strip()}\n\n"
                elif "Heading 5" in style_name:
                    md_content += f"##### {text_content.strip()}\n\n"
                elif "Heading 6" in style_name:
                    md_content += f"###### {text_content.strip()}\n\n"
                elif "List" in style_name or "Bullet" in style_name:
                    # 列表项（无序列表）
                    md_content += f"- {text_content.strip()}\n"
                elif "Title" in style_name:
                    # 文档标题样式
                    md_content += f"# {text_content.strip()}\n\n"
                else:
                    # 普通文本段落
                    md_content += self._clean_text(text_content) + "\n\n"
            
            elif isinstance(block, CT_Tbl):
                table = Table(block, doc)
                table_data = []
                for row in table.rows:
                    row_data = [cell.text.strip() for cell in row.cells]
                    table_data.append(row_data)
                md_content += self._table_to_markdown(table_data)

        # 2. 提取 Word 中的图片资源
        img_index = 1
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                img_bytes = rel.target_part.blob
                img_ext = rel.target_ref.split('.')[-1]
                
                img_name = f"{filename}_word_img{img_index}.{img_ext}"
                img_path = os.path.join(self.img_dir, img_name)
                
                # 使用 PIL 保存图片
                image = Image.open(io.BytesIO(img_bytes))
                image.save(img_path)
                
                # 追加到 Markdown 文档中
                md_content += f"![Image](./images/{img_name})\n\n"
                img_index += 1

        return md_content

    def process_file(self, filename):
        """统一处理入口"""
        # 拼接文件的完整路径
        file_path = os.path.join(self.base_dir, filename)
        
        if not os.path.exists(file_path):
            print(f"❌ 找不到测试文件: {file_path}，请确保文件已放在项目根目录！")
            return

        ext = file_path.lower().split('.')[-1]
        name_without_ext = os.path.basename(file_path)
        md_filename = name_without_ext.rsplit('.', 1)[0] + f"_{ext}.md"
        md_filepath = os.path.join(self.output_dir, md_filename)

        print(f"⏳ 开始解析: [{name_without_ext}] ...")
        
        try:
            if ext == 'pdf':
                md_content = self.parse_pdf(file_path)
            elif ext == 'docx':
                md_content = self.parse_word(file_path)
            else:
                print(f"❌ 不支持的文件格式: {filename}")
                return

            # 写入 Markdown 文件
            with open(md_filepath, 'w', encoding='utf-8') as f:
                f.write(md_content)
                
            print(f"✅ 解析成功！结果保存在: {md_filepath}\n")
        except Exception as e:
            print(f"❌ 解析 [{name_without_ext}] 时发生错误: {str(e)}\n")

# ================= 运行入口 =================
if __name__ == "__main__":
    print("="*40, flush=True)
    print("      文档解析测试程序启动      ", flush=True)
    print("="*40, flush=True)
    
    # 实例化解析器，生成的文件会统一存放在 output 目录下
    print("正在创建解析器实例...", flush=True)
    parser = DocumentParser(output_dir="output")
    print(f"输出目录: {parser.output_dir}", flush=True)
    
    # 自动扫描目录中的所有 PDF 和 DOCX 文件
    base_dir = parser.base_dir
    files_to_process = []
    
    for file in os.listdir(base_dir):
        if file.endswith(('.pdf', '.docx')):
            files_to_process.append(file)
    
    if not files_to_process:
        print("❌ 未找到任何 PDF 或 DOCX 文件！", flush=True)
    else:
        print(f"\n找到 {len(files_to_process)} 个文件待处理: {files_to_process}\n", flush=True)
        for filename in files_to_process:
            parser.process_file(filename)
        print("全部任务执行完毕！", flush=True)