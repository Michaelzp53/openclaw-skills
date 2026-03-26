"""
📄 Pro Doc Engine v1.0 — 专业文档生成引擎
支持：封面/目录/章节/表格/高亮框/边栏/页眉页脚/多格式输出
"""

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os


class BrandColors:
    """Professional Color Palette"""
    DEEP_BLUE = RGBColor(0x0f, 0x17, 0x2a)
    STAR_GOLD = RGBColor(0xf5, 0x9e, 0x0b)
    ELEC_BLUE = RGBColor(0x3b, 0x82, 0xf6)
    DARK_BG = RGBColor(0x11, 0x18, 0x27)
    LIGHT_GRAY = RGBColor(0x94, 0xa3, 0xb8)
    MID_GRAY = RGBColor(0x64, 0x74, 0x8b)
    DARK_TEXT = RGBColor(0x1e, 0x29, 0x3b)
    WHITE = RGBColor(0xff, 0xff, 0xff)
    GREEN = RGBColor(0x05, 0x96, 0x69)
    RED = RGBColor(0xef, 0x44, 0x44)
    BG_LIGHT = "F8FAFC"
    BG_BLUE = "EFF6FF"
    BG_GOLD = "FFFBEB"
    BG_GREEN = "F0FDF4"
    BG_RED = "FEF2F2"


class DocEngine:
    """专业文档生成引擎"""

    def __init__(self, logo_path=None, company_name_cn="Your Company Name",
                 company_name_en="Marvel Bros Commercial Technology Co., Ltd.",
                 brand="ProDoc"):
        self.doc = Document()
        self.colors = BrandColors()
        self.logo_path = logo_path
        self.company_cn = company_name_cn
        self.company_en = company_name_en
        self.brand = brand
        self._setup_styles()
        self._setup_page()

    def _setup_styles(self):
        """全局样式初始化"""
        style = self.doc.styles['Normal']
        style.font.name = 'Microsoft YaHei'
        style.font.size = Pt(11)
        style.font.color.rgb = self.colors.DARK_TEXT
        style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.line_spacing = 1.35
        style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE

        # 优化 Heading 样式
        for i in range(1, 4):
            h_style = self.doc.styles[f'Heading {i}']
            h_style.font.name = 'Microsoft YaHei'
            h_style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            h_style.font.color.rgb = self.colors.DEEP_BLUE
            if i == 1:
                h_style.font.size = Pt(22)
                h_style.paragraph_format.space_before = Pt(24)
                h_style.paragraph_format.space_after = Pt(12)
            elif i == 2:
                h_style.font.size = Pt(16)
                h_style.paragraph_format.space_before = Pt(18)
                h_style.paragraph_format.space_after = Pt(8)
            else:
                h_style.font.size = Pt(13)
                h_style.paragraph_format.space_before = Pt(12)
                h_style.paragraph_format.space_after = Pt(6)

    def _setup_page(self, margin_top=2.0, margin_bottom=2.0,
                    margin_left=2.5, margin_right=2.5):
        """页面设置"""
        for section in self.doc.sections:
            section.top_margin = Cm(margin_top)
            section.bottom_margin = Cm(margin_bottom)
            section.left_margin = Cm(margin_left)
            section.right_margin = Cm(margin_right)

    def _rgb_hex(self, rgb):
        """RGBColor 转 hex 字符串"""
        return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 页面元素
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_header(self, show_logo=True, text=None, color=None):
        """添加页眉（Logo + 文字 + 金色分隔线）"""
        color = color or self.colors.STAR_GOLD
        header = self.doc.sections[0].header
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT

        if show_logo and self.logo_path and os.path.exists(self.logo_path):
            run = hp.add_run()
            run.add_picture(self.logo_path, width=Cm(2.0))
            hp.add_run('    ')

        if text:
            run = hp.add_run(text)
        else:
            run = hp.add_run(f'{self.brand} — {self.company_en.upper()}')
        run.font.size = Pt(8)
        run.font.color.rgb = color
        run.font.bold = True

        # 分隔线
        hp2 = header.add_paragraph()
        hp2.paragraph_format.space_before = Pt(2)
        hp2.paragraph_format.space_after = Pt(8)
        pPr = hp2._p.get_or_add_pPr()
        hex_color = self._rgb_hex(color)
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="4" w:space="1" w:color="{hex_color}"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

    def add_footer(self, text=None, confidential=True):
        """添加页脚（公司名 + 机密标识）"""
        footer = self.doc.sections[0].footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        footer_text = text or f'{self.company_cn}  |  {self.company_en}'
        run = fp.add_run(footer_text)
        run.font.size = Pt(7)
        run.font.color.rgb = self.colors.LIGHT_GRAY

        if confidential:
            fp2 = footer.add_paragraph()
            fp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = fp2.add_run('机密文件  ·  仅限授权传阅  ·  CONFIDENTIAL')
            run.font.size = Pt(7)
            run.font.color.rgb = self.colors.STAR_GOLD
            run.font.bold = True

    def add_page_break(self):
        """分页符"""
        self.doc.add_page_break()

    def add_section_break(self):
        """分节符（可设置不同页眉页脚）"""
        from docx.oxml import OxmlElement
        sectPr = OxmlElement('w:sectPr')
        self.doc.element.body.append(sectPr)

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 封面系统
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_cover_page(self, title, subtitle=None, version=None,
                       doc_number=None, date=None, classification=None):
        """专业封面页"""
        # 留白
        for _ in range(3):
            self.doc.add_paragraph('')

        # Logo
        if self.logo_path and os.path.exists(self.logo_path):
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()
            run.add_picture(self.logo_path, width=Cm(4.5))

        # 公司名称
        self._add_spacer(1)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(self.brand)
        run.font.size = Pt(32)
        run.font.bold = True
        run.font.color.rgb = self.colors.DEEP_BLUE
        run.font.name = 'Arial'

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(self.company_en.upper())
        run.font.size = Pt(11)
        run.font.color.rgb = self.colors.MID_GRAY
        run.font.name = 'Arial'
        run.font.bold = True

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(self.company_cn)
        run.font.size = Pt(13)
        run.font.color.rgb = self.colors.DEEP_BLUE

        # 金色分隔线
        self._add_spacer(1)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('━' * 36)
        run.font.color.rgb = self.colors.STAR_GOLD

        # 标题
        self._add_spacer(1)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(title)
        run.font.size = Pt(28)
        run.font.bold = True
        run.font.color.rgb = self.colors.DEEP_BLUE

        # 副标题
        if subtitle:
            self._add_spacer(0.5)
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(subtitle)
            run.font.size = Pt(16)
            run.font.color.rgb = self.colors.ELEC_BLUE

        # 版本号
        if version:
            self._add_spacer(0.5)
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(version)
            run.font.size = Pt(14)
            run.font.color.rgb = self.colors.STAR_GOLD
            run.font.bold = True

        # 底部信息表
        self._add_spacer(3)
        if any([doc_number, date, classification]):
            info_items = []
            if doc_number:
                info_items.append(('文档编号', doc_number))
            if version:
                info_items.append(('版　　本', version.replace('V', 'V') if version else ''))
            if date:
                info_items.append(('编制日期', date))
            if classification:
                info_items.append(('保密级别', classification))

            info_table = self.doc.add_table(rows=len(info_items), cols=2)
            info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, (label, value) in enumerate(info_items):
                cl = info_table.cell(i, 0)
                cr = info_table.cell(i, 1)
                cl.text = ''
                cr.text = ''
                pl = cl.paragraphs[0]
                pl.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                rl = pl.add_run(label)
                rl.font.bold = True
                rl.font.size = Pt(10)
                rl.font.color.rgb = self.colors.MID_GRAY
                pr = cr.paragraphs[0]
                rr = pr.add_run(value)
                rr.font.size = Pt(10)
                rr.font.color.rgb = self.colors.DARK_TEXT
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
                cl._tc.get_or_add_tcPr().append(shading)

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 内容元素
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_heading(self, text, level=1, color=None):
        """带颜色的标题"""
        h = self.doc.add_heading(text, level=level)
        for run in h.runs:
            run.font.color.rgb = color or self.colors.DEEP_BLUE
        return h

    def add_section_title(self, number, title, level=1):
        """带编号的章节标题（如：第一章 执行摘要）"""
        color_map = {
            1: self.colors.DEEP_BLUE,
            2: self.colors.ELEC_BLUE,
            3: self.colors.MID_GRAY,
        }
        p = self.doc.add_paragraph()
        run = p.add_run(f'{number}  ')
        run.font.bold = True
        run.font.size = Pt(14 if level == 1 else 12)
        run.font.color.rgb = self.colors.STAR_GOLD
        run = p.add_run(title)
        run.font.bold = True
        run.font.size = Pt(22 if level == 1 else 16)
        run.font.color.rgb = color_map.get(level, self.colors.DEEP_BLUE)
        return p

    def add_gold_divider(self):
        """金色分隔线"""
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(12)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="6" w:space="1" w:color="F59E0B"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

    def add_thin_divider(self, color_hex="E2E8F0"):
        """细分隔线"""
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(8)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="2" w:space="1" w:color="{color_hex}"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

    def add_paragraph(self, text, bold=False, italic=False, size=11,
                      color=None, align=None):
        """段落"""
        p = self.doc.add_paragraph()
        if align:
            p.alignment = align
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color or self.colors.DARK_TEXT
        return p

    def add_key_value(self, key, value, key_color=None):
        """键值对（加粗 key + 普通 value）"""
        p = self.doc.add_paragraph()
        run = p.add_run(f'【{key}】')
        run.font.bold = True
        run.font.color.rgb = key_color or self.colors.STAR_GOLD
        run = p.add_run(f' {value}')
        run.font.size = Pt(11)
        return p

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 高亮框/边栏
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_callout_box(self, text, bg_color=None, text_color=None,
                        bold=True, icon="▶"):
        """高亮信息框（带背景色）"""
        bg_color = bg_color or self.colors.BG_BLUE
        text_color = text_color or self.colors.DEEP_BLUE
        p = self.doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.right_indent = Cm(0.8)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(10)
        # 段落背景色
        pPr = p._p.get_or_add_pPr()
        shading = parse_xml(
            f'<w:shd {nsdecls("w")} w:fill="{bg_color}" w:val="clear"/>'
        )
        pPr.append(shading)
        # 左边框
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="24" w:space="8" w:color="3B82F6"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)
        run = p.add_run(f'  {icon}  {text}  ')
        run.font.size = Pt(12)
        run.font.bold = bold
        run.font.color.rgb = text_color
        return p

    def add_warning_box(self, text):
        """警告框（红色）"""
        return self.add_callout_box(text, bg_color=self.colors.BG_RED,
                                     text_color=self.colors.RED, icon="⚠️")

    def add_success_box(self, text):
        """成功框（绿色）"""
        return self.add_callout_box(text, bg_color=self.colors.BG_GREEN,
                                     text_color=self.colors.GREEN, icon="✅")

    def add_info_box(self, text):
        """信息框（蓝色）"""
        return self.add_callout_box(text, bg_color=self.colors.BG_BLUE,
                                     text_color=self.colors.ELEC_BLUE, icon="💡")

    def add_tip_box(self, text):
        """提示框（金色）"""
        return self.add_callout_box(text, bg_color=self.colors.BG_GOLD,
                                     text_color=self.colors.STAR_GOLD, icon="📌")

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 表格系统
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_table(self, headers, rows, header_bg=None, alt_row=True,
                  col_widths=None):
        """专业表格（深色表头 + 交替行色）"""
        header_bg = header_bg or self.colors.DEEP_BLUE
        table = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'

        # 表头
        for j, header in enumerate(headers):
            cell = table.cell(0, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(header)
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = self.colors.WHITE
            # 表头背景
            hex_bg = self._rgb_hex(header_bg)
            shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_bg}"/>')
            cell._tc.get_or_add_tcPr().append(shading)

        # 数据行
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                cell = table.cell(i + 1, j)
                cell.text = ''
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                run = p.add_run(str(val))
                run.font.size = Pt(10)
                # 交替行背景
                if alt_row and i % 2 == 0:
                    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
                    cell._tc.get_or_add_tcPr().append(shading)

        # 列宽
        if col_widths:
            for i, width in enumerate(col_widths):
                for row in table.rows:
                    row.cells[i].width = Cm(width)

        return table

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 列表系统
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_bullet_list(self, items, indent=1.0, bullet="•"):
        """项目符号列表"""
        for item in items:
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(indent)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(f'{bullet}  {item}')
            run.font.size = Pt(11)
        return p

    def add_numbered_list(self, items, indent=1.0):
        """编号列表"""
        for i, item in enumerate(items, 1):
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(indent)
            run = p.add_run(f'{i}. {item}')
            run.font.size = Pt(11)
        return p

    def add_checklist(self, items, indent=1.0):
        """检查清单"""
        for item in items:
            p = self.doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(indent)
            run = p.add_run(f'☐  {item}')
            run.font.size = Pt(11)
        return p

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 目录页
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_toc_page(self, items, title="目  录"):
        """目录页"""
        self.add_heading(title, level=1)
        self.add_gold_divider()
        for item in items:
            if isinstance(item, tuple):
                num, text = item
            else:
                num, text = '', item
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(10)
            if num:
                run = p.add_run(f'{num}  ')
                run.font.bold = True
                run.font.size = Pt(12)
                run.font.color.rgb = self.colors.STAR_GOLD
            run = p.add_run(text)
            run.font.size = Pt(12)
            run.font.color.rgb = self.colors.ELEC_BLUE

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 结尾/版权
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def add_end_page(self, tagline="AI驱动的商业智慧引擎"):
        """结尾页"""
        self.doc.add_paragraph('')
        self.doc.add_paragraph('')
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('— END —')
        run.font.size = Pt(16)
        run.font.color.rgb = self.colors.LIGHT_GRAY

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'{self.brand} {self.company_cn}  ·  {tagline}')
        run.font.size = Pt(10)
        run.font.color.rgb = self.colors.STAR_GOLD
        run.font.bold = True

    def add_copyright_page(self, email="strategy@marvelbros.com"):
        """版权声明页"""
        for _ in range(6):
            self.doc.add_paragraph('')
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run('版 权 声 明')
        run.font.size = Pt(18)
        run.font.bold = True
        run.font.color.rgb = self.colors.DEEP_BLUE

        self.doc.add_paragraph('')
        for text in [
            f'本文档为{self.company_cn}内部机密文件。',
            '未经授权，任何个人或组织不得复制、传播、披露本文档内容。',
            f'本文档版权归 {self.brand} 所有，保留一切法律权利。',
            f'如有疑问，请联系：{email}',
        ]:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(text)
            run.font.size = Pt(10)
            run.font.color.rgb = self.colors.MID_GRAY

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 辅助函数
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def _add_spacer(self, lines=1):
        """空行"""
        for _ in range(int(lines)):
            self.doc.add_paragraph('')

    def add_spacer(self, lines=1):
        """空行（公开接口）"""
        self._add_spacer(lines)

    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    # 保存/输出
    # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

    def save_docx(self, path):
        """保存 DOCX"""
        self.doc.save(path)
        size = os.path.getsize(path)
        print(f'✅ DOCX 已保存: {path} ({size/1024:.0f} KB)')
        return path

    def save_pdf(self, docx_path, pdf_path=None):
        """转换为 PDF"""
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        from webdriver_manager.chrome import ChromeDriverManager
        import subprocess, base64, tempfile

        if not pdf_path:
            pdf_path = docx_path.replace('.docx', '.pdf')

        # DOCX → HTML
        html_path = tempfile.mktemp(suffix='.html')
        subprocess.run(['textutil', '-convert', 'html', docx_path,
                       '-output', html_path], check=True)

        # HTML → PDF (Chrome headless)
        options = Options()
        options.add_argument('--headless')
        options.add_argument('--no-sandbox')
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.get(f'file://{html_path}')
        import time
        time.sleep(2)
        result = driver.execute_cdp_cmd('Page.printToPDF', {
            'printBackground': True,
            'marginTop': 0.4,
            'marginBottom': 0.4,
            'marginLeft': 0.4,
            'marginRight': 0.4,
        })
        with open(pdf_path, 'wb') as f:
            f.write(base64.b64decode(result['data']))
        driver.quit()
        os.unlink(html_path)

        size = os.path.getsize(pdf_path)
        print(f'✅ PDF 已保存: {pdf_path} ({size/1024:.0f} KB)')
        return pdf_path

    def save_both(self, path_without_ext):
        """同时保存 DOCX + PDF"""
        docx_path = f'{path_without_ext}.docx'
        self.save_docx(docx_path)
        self.save_pdf(docx_path)
        return docx_path


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# 使用示例
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

if __name__ == '__main__':
    # 创建引擎
    engine = DocEngine(
        logo_path="/Users/michaelzhou/Desktop/MIC'OC/ProDoc_final_gold.png"
    )

    # 页眉页脚
    engine.add_header()
    engine.add_footer()

    # 封面
    engine.add_cover_page(
        title="示例文档标题",
        subtitle="专业排版演示",
        version="V1.0",
        doc_number="ProDoc-DEMO-001",
        date="2026年3月23日",
        classification="公司内部"
    )
    engine.add_page_break()

    # 版权页
    engine.add_copyright_page()
    engine.add_page_break()

    # 目录
    engine.add_toc_page([
        ('第一章', '核心结论'),
        ('第二章', '详细分析'),
        ('第三章', '建议方案'),
    ])
    engine.add_page_break()

    # 内容
    engine.add_heading('第一章  核心结论')
    engine.add_gold_divider()
    engine.add_callout_box('这是一段高亮文本，用于展示信息框效果')
    engine.add_paragraph('这是一段普通正文，用于展示段落排版效果。字号11pt，行距1.35倍，段后6pt。')
    engine.add_key_value('结论', '这是一个重要的发现')

    # 表格
    engine.add_table(
        ['维度', '评分', '判断'],
        [['匹配度', '⭐⭐⭐', '弱相关'],
         ['市场', '⭐⭐⭐⭐', '真实市场'],
         ['竞争', '⭐⭐', '红海市场']],
    )

    engine.add_end_page()
    engine.save_docx('/Users/michaelzhou/Desktop/排版演示.docx')
