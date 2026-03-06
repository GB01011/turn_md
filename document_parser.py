import os
import re
import logging
from datetime import datetime
import fitz
import pdfplumber
import docx
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from PIL import Image
import io


def setup_logger(level=logging.INFO):
    """配置统一日志输出，便于生产环境排障。"""
    logger = logging.getLogger("document_parser")
    if logger.handlers:
        return logger

    logger.setLevel(level)
    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    handler = logging.StreamHandler()
    handler.setFormatter(formatter)
    logger.addHandler(handler)
    return logger


class DocumentParser:
    """
    文档解析器：支持将 Word 和 PDF 转换为带有图片和表格的 Markdown 文件
    """
    def __init__(self, output_dir=None, table_format="markdown", logger=None):
        # 获取当前脚本所在绝对路径，确保生成的文件夹就在项目根目录
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = output_dir or os.getenv("DOC_PARSER_OUTPUT_DIR", "output")
        self.output_dir = os.path.join(self.base_dir, output_dir)
        self.img_dir = os.path.join(self.output_dir, "images")
        self.table_format = table_format.lower().strip()
        self.logger = logger or setup_logger()
        
        # 初始化输出目录
        os.makedirs(self.output_dir, exist_ok=True)
        os.makedirs(self.img_dir, exist_ok=True)
        self.logger.info("输出目录: %s", self.output_dir)
        self.logger.info("图片目录: %s", self.img_dir)
        self.logger.info("表格输出格式: %s", self.table_format)

    def _clean_text(self, text):
        """清洗文本：去除多余空白和换行符"""
        if not text:
            return ""
        # 替换多个连续换行为两个，保持Markdown段落间距
        text = re.sub(r'\n{3,}', '\n\n', text)
        return text.strip()

    def _normalize_text_encoding(self, text):
        """尽量修复常见乱码场景，无法修复时返回原始文本。"""
        if not text:
            return ""

        garbled_tokens = ("ï", "Ã", "â", "�")
        if not any(token in text for token in garbled_tokens):
            return text

        candidates = [text]
        # 常见的 UTF-8 被按 latin1 解码导致乱码，尝试回转。
        for source_enc, target_enc in (("latin1", "utf-8"), ("latin1", "gbk"), ("cp1252", "utf-8")):
            try:
                candidates.append(text.encode(source_enc).decode(target_enc))
            except (UnicodeEncodeError, UnicodeDecodeError):
                continue

        def badness(s):
            return sum(s.count(token) for token in garbled_tokens)

        best = min(candidates, key=badness)
        return best

    def _escape_markdown_cell(self, cell):
        """转义 Markdown 表格单元格内的保留字符。"""
        if cell is None:
            return " "
        escaped = str(cell).replace("|", "\\|").replace("\n", "<br>").strip()
        return escaped if escaped else " "

    def _sanitize_filename(self, filename):
        """移除 Windows 非法文件名字符，避免写文件失败。"""
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", filename)
        return safe_name.strip() or "untitled"

    def _generate_unique_output_path(self, md_filepath):
        """同名文件存在时追加时间戳，避免覆盖历史结果。"""
        if not os.path.exists(md_filepath):
            return md_filepath

        base, ext = os.path.splitext(md_filepath)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"{base}_{timestamp}{ext}"

    def _table_to_html(self, table_data):
        """将二维数组格式表格转换为 HTML。"""
        if not table_data or not table_data[0]:
            return ""

        html_parts = ["<table>", "  <thead>", "    <tr>"]
        for head in table_data[0]:
            html_parts.append(f"      <th>{str(head).strip() if head else ''}</th>")
        html_parts.extend(["    </tr>", "  </thead>", "  <tbody>"])

        for row in table_data[1:]:
            html_parts.append("    <tr>")
            for cell in row:
                cell_text = str(cell).replace("\n", "<br>").strip() if cell else ""
                html_parts.append(f"      <td>{cell_text}</td>")
            html_parts.append("    </tr>")

        html_parts.extend(["  </tbody>", "</table>", ""])
        return "\n".join(html_parts)

    def _table_to_latex(self, table_data):
        """将二维数组格式表格转换为 LaTeX tabular。"""
        if not table_data or not table_data[0]:
            return ""

        columns = len(table_data[0])
        lines = ["\\begin{tabular}{" + "|".join(["l"] * columns) + "}", "\\hline"]
        for row in table_data:
            clean_row = []
            for cell in row:
                cell_text = str(cell).replace("&", "\\&").replace("\n", " ").strip() if cell else ""
                clean_row.append(cell_text)
            lines.append(" & ".join(clean_row) + r" \\")
            lines.append("\\hline")
        lines.append("\\end{tabular}")
        lines.append("")
        return "\n".join(lines)

    def _table_to_markdown(self, table_data):
        """将二维数组格式的表格转换为 Markdown 格式字符串"""
        if not table_data or not table_data[0]:
            return ""
        
        md_table = "\n"
        for i, row in enumerate(table_data):
            # 处理单元格内的换行，防止破坏 Markdown 表格结构，用 <br> 替代换行
            clean_row = [self._escape_markdown_cell(cell) for cell in row]
            md_table += "| " + " | ".join(clean_row) + " |\n"
            
            # 第一行结束后，插入表头下方的分隔线
            if i == 0:
                md_table += "| " + " | ".join(["---"] * len(row)) + " |\n"
        
        return md_table + "\n"

    def _table_to_output(self, table_data):
        """根据配置输出 Markdown/HTML/LaTeX 表格。"""
        if self.table_format == "html":
            return self._table_to_html(table_data)
        if self.table_format == "latex":
            return self._table_to_latex(table_data)
        return self._table_to_markdown(table_data)

    def parse_pdf(self, file_path):
        """解析 PDF 文件：提取文本、表格（坐标过滤去重）、图片"""
        filename = os.path.basename(file_path).replace('.pdf', '')
        md_content = f"# {filename}\n\n"

        self.logger.info("打开 PDF 文件: %s", filename)
        with pdfplumber.open(file_path) as pdf_plum, fitz.open(file_path) as pdf_fitz:
            self.logger.info("PDF 总页数: %s", len(pdf_plum.pages))

            for page_num in range(len(pdf_plum.pages)):
                try:
                    self.logger.info("处理第 %s 页", page_num + 1)
                    plum_page = pdf_plum.pages[page_num]
                    fitz_page = pdf_fitz[page_num]

                    # 1. 获取当前页的所有表格及其边界框 (bounding box)
                    tables = plum_page.find_tables()
                    table_bboxes = [table.bbox for table in tables]

                    # 2. 提取文本（过滤表格区域，避免重复）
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
                    text = self._normalize_text_encoding(text)
                    if text:
                        md_content += self._clean_text(text) + "\n\n"

                    # 3. 提取表格
                    for table in plum_page.extract_tables():
                        md_content += self._table_to_output(table)

                    # 4. 提取图片
                    image_list = fitz_page.get_images(full=True)
                    for img_index, img in enumerate(image_list):
                        try:
                            xref = img[0]
                            base_image = pdf_fitz.extract_image(xref)
                            image_bytes = base_image["image"]
                            image_ext = base_image.get("ext", "png")

                            img_name = f"{filename}_p{page_num+1}_img{img_index+1}.{image_ext}"
                            img_path = os.path.join(self.img_dir, img_name)

                            with Image.open(io.BytesIO(image_bytes)) as image:
                                image.save(img_path)

                            md_content += f"![Image](./images/{img_name})\n\n"
                        except Exception:
                            self.logger.exception("PDF 图片提取失败: page=%s image=%s", page_num + 1, img_index + 1)
                except Exception:
                    self.logger.exception("PDF 页面处理失败: page=%s，已跳过该页继续", page_num + 1)

        return md_content

    def parse_word(self, file_path):
        """解析 Word 文件：识别样式和格式（标题、列表、加粗、斜体等），转换为有格式的 Markdown"""
        filename = os.path.basename(file_path).replace('.docx', '')
        md_content = f"# {filename}\n\n"

        doc = docx.Document(file_path)

        # 1. 遍历底层 XML 元素，识别样式和格式
        for block in doc.element.body:
            try:
                if isinstance(block, CT_P):
                    p = Paragraph(block, doc)

                    # 识别段落样式
                    style_name = p.style.name if p.style else ""
                    text_content = ""

                    # 处理段落内的格式化文本（加粗、斜体、下划线等）
                    for run in p.runs:
                        if not run.text.strip():
                            text_content += run.text
                            continue

                        formatted_text = run.text
                        if run.bold and run.italic:
                            formatted_text = f"***{formatted_text}***"
                        elif run.bold:
                            formatted_text = f"**{formatted_text}**"
                        elif run.italic:
                            formatted_text = f"*{formatted_text}*"

                        if run.underline:
                            formatted_text = f"<u>{formatted_text}</u>"

                        text_content += formatted_text

                    text_content = self._normalize_text_encoding(text_content)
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
                        md_content += f"- {text_content.strip()}\n"
                    elif "Title" in style_name:
                        md_content += f"# {text_content.strip()}\n\n"
                    else:
                        md_content += self._clean_text(text_content) + "\n\n"

                elif isinstance(block, CT_Tbl):
                    table = Table(block, doc)
                    table_data = []
                    for row in table.rows:
                        row_data = [cell.text.strip() for cell in row.cells]
                        table_data.append(row_data)
                    md_content += self._table_to_output(table_data)
            except Exception:
                self.logger.exception("Word block 处理失败，已跳过继续")

        # 2. 提取 Word 中的图片资源
        img_index = 1
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                try:
                    img_bytes = rel.target_part.blob
                    img_ext = rel.target_ref.split('.')[-1]

                    img_name = f"{filename}_word_img{img_index}.{img_ext}"
                    img_path = os.path.join(self.img_dir, img_name)

                    with Image.open(io.BytesIO(img_bytes)) as image:
                        image.save(img_path)

                    md_content += f"![Image](./images/{img_name})\n\n"
                    img_index += 1
                except Exception:
                    self.logger.exception("Word 图片提取失败: index=%s", img_index)

        return md_content

    def process_file(self, filename):
        """统一处理入口"""
        # 拼接文件的完整路径
        file_path = os.path.join(self.base_dir, filename)
        
        if not os.path.exists(file_path):
            self.logger.error("找不到文件: %s", file_path)
            return

        ext = file_path.lower().split('.')[-1]
        name_without_ext = self._sanitize_filename(os.path.basename(file_path))
        md_filename = name_without_ext.rsplit('.', 1)[0] + f"_{ext}.md"
        md_filepath = os.path.join(self.output_dir, md_filename)
        md_filepath = self._generate_unique_output_path(md_filepath)

        self.logger.info("开始解析: [%s]", name_without_ext)
        
        try:
            if ext == 'pdf':
                md_content = self.parse_pdf(file_path)
            elif ext == 'docx':
                md_content = self.parse_word(file_path)
            else:
                self.logger.error("不支持的文件格式: %s", filename)
                return

            # 写入 Markdown 文件
            with open(md_filepath, 'w', encoding='utf-8') as f:
                f.write(md_content)

            self.logger.info("解析成功: %s", md_filepath)
        except Exception:
            self.logger.exception("解析 [%s] 时发生错误", name_without_ext)

# ================= 运行入口 =================
if __name__ == "__main__":
    logger = setup_logger()
    logger.info("%s", "=" * 40)
    logger.info("      文档解析测试程序启动      ")
    logger.info("%s", "=" * 40)
    
    # 支持环境变量配置，避免硬编码输出目录
    output_dir = os.getenv("DOC_PARSER_OUTPUT_DIR", "output")
    table_format = os.getenv("DOC_PARSER_TABLE_FORMAT", "markdown")

    logger.info("正在创建解析器实例...")
    parser = DocumentParser(output_dir=output_dir, table_format=table_format, logger=logger)
    
    # 自动扫描目录中的所有 PDF 和 DOCX 文件
    base_dir = parser.base_dir
    files_to_process = []
    
    for file in os.listdir(base_dir):
        if file.endswith(('.pdf', '.docx')):
            files_to_process.append(file)
    
    if not files_to_process:
        logger.error("未找到任何 PDF 或 DOCX 文件")
    else:
        logger.info("找到 %s 个文件待处理: %s", len(files_to_process), files_to_process)
        for filename in files_to_process:
            parser.process_file(filename)
        logger.info("全部任务执行完毕")