# -*- coding: utf-8 -*-
"""
Script tạo PDF Checklist Xây dựng Hệ thống Tài khoản Tập đoàn (Group CoA) & Ma trận Mapping
Dự án: Chuẩn hóa Group CoA Tập đoàn Hòa Phát (HPG) theo TT99/2025/TT-BTC & CFS
"""

import os
import sys
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# 1. Đăng ký Font Unicode tiếng Việt chuẩn Windows
font_regular = r'C:\Windows\Fonts\arial.ttf'
font_bold = r'C:\Windows\Fonts\arialbd.ttf'
pdfmetrics.registerFont(TTFont('Arial', font_regular))
pdfmetrics.registerFont(TTFont('Arial-Bold', font_bold))

class NumberedCanvas(canvas.Canvas):
    """Canvas 2-pass để tính chính xác tổng số trang và vẽ Header/Footer chuyên nghiệp."""
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_decorations(num_pages)
            super().showPage()
        super().save()

    def draw_page_decorations(self, page_count):
        self.saveState()
        self.setFont('Arial', 7.5)
        self.setFillColor(colors.HexColor('#555555'))

        # Header (từ trang 2 trở đi)
        if self._pageNumber > 1:
            self.drawString(36, 810, 'TẬP ĐOÀN HÒA PHÁT (HPG) — DỰ ÁN CHUẨN HÓA GROUP CoA & HỢP NHẤT BCTC (CFS)')
            self.drawRightString(559, 810, 'Thông tư 99/2025/TT-BTC')
            self.setStrokeColor(colors.HexColor('#0A3871'))
            self.setLineWidth(1)
            self.line(36, 804, 559, 804)

        # Footer (toàn bộ các trang)
        self.setStrokeColor(colors.HexColor('#D0D7DE'))
        self.setLineWidth(0.5)
        self.line(36, 32, 559, 32)
        
        self.drawString(36, 22, 'Tài liệu mật nội bộ — Ban Tài chính Kế toán Tập đoàn Hòa Phát | AI Agent - Trợ lý CFS')
        page_str = f'Trang {self._pageNumber} / {page_count}'
        self.drawRightString(559, 22, page_str)
        self.restoreState()

def create_hpg_checklist_pdf(output_path):
    # Printable width: 595.27 - 72 = 523.27 pt
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=36,
        rightMargin=36,
        topMargin=42,
        bottomMargin=42
    )

    styles = getSampleStyleSheet()

    # Custom typography styles
    style_cover_title = ParagraphStyle(
        'CoverTitle',
        fontName='Arial-Bold',
        fontSize=17,
        leading=22,
        textColor=colors.HexColor('#0A3871'),
        alignment=1, # Center
        spaceAfter=5
    )

    style_cover_sub = ParagraphStyle(
        'CoverSub',
        fontName='Arial-Bold',
        fontSize=11,
        leading=15,
        textColor=colors.HexColor('#D96B27'),
        alignment=1,
        spaceAfter=12
    )

    style_meta_label = ParagraphStyle(
        'MetaLabel',
        fontName='Arial-Bold',
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor('#0A3871')
    )

    style_meta_val = ParagraphStyle(
        'MetaVal',
        fontName='Arial',
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor('#222222')
    )

    style_h1 = ParagraphStyle(
        'H1',
        fontName='Arial-Bold',
        fontSize=10.5,
        leading=14.5,
        textColor=colors.white,
        spaceBefore=8,
        spaceAfter=6
    )

    style_body = ParagraphStyle(
        'Body',
        fontName='Arial',
        fontSize=8,
        leading=11.5,
        textColor=colors.HexColor('#24292F'),
        spaceAfter=4
    )

    style_th = ParagraphStyle(
        'TH',
        fontName='Arial-Bold',
        fontSize=7.5,
        leading=10,
        textColor=colors.white,
        alignment=1
    )

    style_td = ParagraphStyle(
        'TD',
        fontName='Arial',
        fontSize=7,
        leading=9.5,
        textColor=colors.HexColor('#24292F')
    )

    style_td_bold = ParagraphStyle(
        'TDBold',
        fontName='Arial-Bold',
        fontSize=7,
        leading=9.5,
        textColor=colors.HexColor('#0A3871')
    )

    style_td_center = ParagraphStyle(
        'TDCenter',
        fontName='Arial',
        fontSize=7,
        leading=9.5,
        textColor=colors.HexColor('#24292F'),
        alignment=1
    )

    style_badge_high = ParagraphStyle(
        'BadgeHigh',
        fontName='Arial-Bold',
        fontSize=6.5,
        leading=8.5,
        textColor=colors.HexColor('#CF222E'),
        alignment=1
    )

    style_badge_med = ParagraphStyle(
        'BadgeMed',
        fontName='Arial-Bold',
        fontSize=6.5,
        leading=8.5,
        textColor=colors.HexColor('#9A6700'),
        alignment=1
    )

    style_status_pending = ParagraphStyle(
        'StatusPending',
        fontName='Arial',
        fontSize=6.5,
        leading=8.5,
        textColor=colors.HexColor('#57606A'),
        alignment=1
    )

    story = []

    # =========================================================================
    # HEADER BANNER & TIÊU ĐỀ CHÍNH
    # =========================================================================
    header_data = [
        [
            Paragraph("<b>TẬP ĐOÀN HÒA PHÁT (HPG) — BAN TÀI CHÍNH KẾ TOÁN</b><br/>"
                      "<font size='7' color='#555555'>DỰ ÁN XÂY DỰNG GROUP CoA &amp; TỰ ĐỘNG HÓA HỢP NHẤT BÁO CÁO TÀI CHÍNH (CFS)</font>",
                      style_meta_label),
            Paragraph("<b>Mã Dự án:</b> HPG-CFS-COA-2026<br/>"
                      "<b>Ngày lập:</b> 18/11/2026<br/>"
                      "<b>Chuẩn mực:</b> TT 99/2025/TT-BTC",
                      style_meta_val)
        ]
    ]
    header_table = Table(header_data, colWidths=[340, 183])
    header_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(header_table)
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor('#0A3871'), spaceBefore=3, spaceAfter=8))

    story.append(Paragraph("KẾ HOẠCH &amp; CHECKLIST RÀ SOÁT XÂY DỰNG HỆ THỐNG TÀI KHOẢN TẬP ĐOÀN (GROUP CoA) &amp; MA TRẬN MAPPING HỢP NHẤT BCTC", style_cover_title))
    story.append(Paragraph("ÁP DỤNG CHO TOÀN BỘ CÔNG TY CON &amp; ĐƠN VỊ THÀNH VIÊN TẬP ĐOÀN HÒA PHÁT (HPG)", style_cover_sub))

    # Box tóm tắt thông tin dự án
    summary_box_data = [
        [
            Paragraph("<b>Cơ quan ban hành / Thẩm quyền:</b> Ban Lãnh đạo &amp; Kế toán trưởng Tập đoàn Hòa Phát", style_meta_val),
            Paragraph("<b>Quy mô triển khai:</b> ~34 bộ sổ / file PMKT công ty con đa ngành", style_meta_val)
        ],
        [
            Paragraph("<b>Căn cứ pháp lý cốt lõi:</b> Thông tư 99/2025/TT-BTC &amp; Chuẩn mực VAS/CFS", style_meta_val),
            Paragraph("<b>Hệ thống ERP:</b> SAP (10 số), Bravo (TCVN3 &amp; Unicode), Fast, Odoo", style_meta_val)
        ],
        [
            Paragraph("<b>Quy chuẩn cấu trúc:</b> Mã 8 số đồng nhất <b>XXXXYYYY</b> (Phân định Ngắn/Dài hạn)", style_meta_val),
            Paragraph("<b>Công cụ thực thi:</b> AI Agent Skill <code>group-coa-generator</code>", style_meta_val)
        ]
    ]
    summary_table = Table(summary_box_data, colWidths=[261, 262])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#F4F6F9')),
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('TOPPADDING', (0, 0), (-1, -1), 3.5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3.5),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ('RIGHTPADDING', (0, 0), (-1, -1), 8),
    ]))
    story.append(summary_table)
    story.append(Spacer(1, 8))

    # =========================================================================
    # PHẦN 1: MỤC TIÊU DỰ ÁN & HIỆN TRẠNG DỮ LIỆU NGUỒN TẬP ĐOÀN HÒA PHÁT
    # =========================================================================
    def create_section_header(title):
        t = Table([[Paragraph(f"<b>{title}</b>", style_h1)]], colWidths=[523])
        t.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#0A3871')),
            ('TOPPADDING', (0, 0), (-1, -1), 3.5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 3.5),
            ('LEFTPADDING', (0, 0), (-1, -1), 8),
            ('RIGHTPADDING', (0, 0), (-1, -1), 8),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ]))
        return t

    story.append(create_section_header("I. MỤC TIÊU CHIẾN LƯỢC &amp; HIỆN TRẠNG HỆ THỐNG KẾ TOÁN HPG"))
    story.append(Spacer(1, 4))

    story.append(Paragraph(
        "<b>1. Mục tiêu cốt lõi:</b> Xây dựng một Hệ thống Tài khoản Hợp nhất Tập đoàn (Group CoA) 8 chữ số chuẩn hóa, "
        "đáp ứng đầy đủ các yêu cầu khắt khe của <b>Thông tư 99/2025/TT-BTC</b> và vận hành trơn tru trên giải pháp <b>Hợp nhất BCTC (CFS)</b>. "
        "Bộ Group CoA này sẽ là 'ngôn ngữ tài chính chung' quy đổi toàn bộ danh mục tài khoản của các công ty con thuộc 4 khối sản xuất kinh doanh "
        "về một chuẩn duy nhất, phục vụ tự động hóa việc lập Bảng CĐKT hợp nhất (B01-DN), Báo cáo KQKD hợp nhất (B02-DN), Báo cáo LCTT hợp nhất (B03-DN), "
        "và hệ thống 32 Thuyết minh BCTC hợp nhất.",
        style_body
    ))

    story.append(Paragraph(
        "<b>2. Khảo sát hiện trạng 34 tệp dữ liệu nguồn trong thư mục <code>Danh muc TKKT</code>:</b>",
        style_body
    ))

    # Bảng phân tích hiện trạng các khối ngành
    unit_analysis_data = [
        [
            Paragraph("Khối Ngành / Đơn vị", style_th),
            Paragraph("Mã ĐVCS", style_th),
            Paragraph("PMKT / ERP", style_th),
            Paragraph("Đặc thù Cấu trúc &amp; Thách thức Nghiệp vụ", style_th),
            Paragraph("Ước tính TK", style_th),
            Paragraph("Tác động CFS", style_th)
        ],
        [
            Paragraph("<b>Công ty Mẹ Tập đoàn</b><br/>CP Tập đoàn Hòa Phát", style_td),
            Paragraph("<b>T0A</b>", style_td_center),
            Paragraph("Bravo / Custom", style_td),
            Paragraph("589 dòng. Quản lý vốn đầu tư cty con, cho vay nội bộ, phân chia cổ tức, chi phí quản lý tập đoàn.", style_td),
            Paragraph("~580 TK", style_td_center),
            Paragraph("<font color='#CF222E'><b>[Trọng yếu]</b></font> Khử trùng vốn &amp; cổ tức", style_td)
        ],
        [
            Paragraph("<b>Khối Gang Thép &amp; Khai khoáng</b><br/>Dung Quất, Hải Dương, Hưng Yên, Mitraco, An Thông, Cảng...", style_td),
            Paragraph("<b>G0A, G10, G20, G3A, G3C, G3F, G3K, G3L, G5A, G5C, G8D</b>", style_td),
            Paragraph("SAP (10 số), Bravo, Fast", style_td),
            Paragraph("G3A dùng <b>SAP G/L 10 số</b> (<code>1111010100</code>). G20 hơn 2.010 TK. Chuỗi giá trị khép kín từ quặng than &rarr; phôi &rarr; thép &rarr; cảng biển &rarr; ray thép.", style_td),
            Paragraph("~11.500 TK", style_td_center),
            Paragraph("<font color='#CF222E'><b>[Trọng yếu]</b></font> Bút toán mua bán nội bộ khủng", style_td)
        ],
        [
            Paragraph("<b>Khối Nông nghiệp</b><br/>Thức ăn chăn nuôi, Heo giống, Bò thịt, Gia cầm...", style_td),
            Paragraph("<b>N0A, N1A, N1B, N1C, N20, N30, N4B</b>", style_td),
            Paragraph("Bravo 6.0 (TCVN3), Fast", style_td),
            Paragraph("File <b>N0A dùng font TCVN3</b> (tiêu đề không dấu/lỗi font). Phải phân rã chi phí sinh học <b>TK 215</b> theo TT99, chi phí giống, thức ăn nội bộ.", style_td),
            Paragraph("~3.800 TK", style_td_center),
            Paragraph("<font color='#D96B27'><b>[Đáng chú ý]</b></font> Lợi nhuận nội bộ dở dang", style_td)
        ],
        [
            Paragraph("<b>Khối Điện máy &amp; Gia dụng</b><br/>Gia dụng Hà Nam, Ống thép, Tôn mạ kẽm...", style_td),
            Paragraph("<b>D10, D2A, O0A, O10, O2A, O6A, O30</b>", style_td),
            Paragraph("Fast, Bravo, Odoo", style_td),
            Paragraph("File <b>D2A đã có cột so sánh TT99 và TT200</b>. Quản lý mạng lưới đại lý phân phối, chiết khấu thương mại, dự phòng bảo hành.", style_td),
            Paragraph("~4.200 TK", style_td_center),
            Paragraph("<font color='#D96B27'><b>[Đáng chú ý]</b></font> Phải thu/trả thương mại", style_td)
        ],
        [
            Paragraph("<b>Khối Bất động sản &amp; Liên kết</b><br/>KCN Phố Nối, Hòa Mạc, BĐS Sài Gòn, Hà Nội, Cty LK...", style_td),
            Paragraph("<b>B00, B0A, B1A-G, B2A, B4A, B5A</b>", style_td),
            Paragraph("Excel, Fast, Bravo", style_td),
            Paragraph("Các file <code>.xls</code> cổ điển (B00, G8C, N1C, O0A). Quản lý BĐS Đầu tư (TK 217), Doanh thu nhận trước thuê hạ tầng KCN nhiều năm (TK 3387).", style_td),
            Paragraph("~1.500 TK", style_td_center),
            Paragraph("<font color='#0969DA'><b>[Theo dõi]</b></font> Hợp nhất tỷ lệ sở hữu &amp; LDLK", style_td)
        ]
    ]
    unit_table = Table(unit_analysis_data, colWidths=[105, 52, 70, 168, 50, 78])
    unit_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0A3871')),
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F8F9FA')])
    ]))
    story.append(unit_table)

    # NGẮT TRANG ĐỂ PHẦN II SANG ĐẦU TRANG 2 SẠCH ĐẸP
    story.append(PageBreak())

    # =========================================================================
    # PHẦN 2: BỐN NGUYÊN TẮC THIẾT KẾ CỐT LÕI GROUP CoA THEO TT99 & CFS
    # =========================================================================
    story.append(create_section_header("II. 4 NGUYÊN TẮC THIẾT KẾ GROUP CoA CHUẨN MỰC THEO TT99 &amp; CFS"))
    story.append(Spacer(1, 5))

    principles_data = [
        [
            Paragraph("<b>Nguyên tắc 1: Cấu trúc 8 số XXXXYYYY</b><br/>"
                      "• <b>XXXX (4 số đầu):</b> Nhóm TK cấp 1/2 chuẩn hóa 100% theo Thông tư 99/2025/TT-BTC (VD: 1111, 1121, 1311, 1312, 1381, 1388, 2111, 2151, 2171, 3311, 3411, 3412...).<br/>"
                      "• <b>YYYY (4 số đuôi):</b> Định danh chi tiết: <code>0010</code> (Bên thứ 3 / VND), <code>0020</code> (Nội bộ HPG / Dài hạn), <code>0011-0017</code> (Ngoại tệ), <code>0090</code> (Bút toán kỹ thuật CFS).", style_body),
            Paragraph("<b>Nguyên tắc 2: Phân định triệt để Ngắn hạn vs Dài hạn</b><br/>"
                      "• Triệt tiêu hoàn toàn rủi ro nhảy sai chỉ tiêu trên Bảng CĐKT B01-DN.<br/>"
                      "• Bắt buộc thiết lập đầy đủ cặp tài khoản đối ứng cho toàn bộ các nhóm công nợ, chi phí trả trước, cầm cố ký cược, vay nợ: 1311/1312, 1388, 2421/2422, 2441/2442, 3311/3312, 3387, 3388, 3411/3412, 3441/3442.", style_body)
        ],
        [
            Paragraph("<b>Nguyên tắc 3: Phân tách Tài khoản Mẹ vs Tài khoản Lá</b><br/>"
                      "• <b>TK Mẹ (Parent):</b> Là tài khoản tổng hợp cấp trên (tiền tố của TK khác). Trên bảng Mapping, tích cờ <code>TK mẹ? = [X]</code> và <b>để trống mã/tên Group CoA</b> để tránh trùng lặp số liệu.<br/>"
                      "• <b>TK Lá (Leaf):</b> Là tài khoản con ở cấp thấp nhất trực tiếp hạch toán số dư/phát sinh. 100% TK Lá phải được ánh xạ chính xác vào mã Group CoA 8 số.", style_body),
            Paragraph("<b>Nguyên tắc 4: Loại trừ lẫn nhau (Mutually Exclusive)</b><br/>"
                      "• Mỗi tài khoản Group CoA chỉ được phân bổ vào duy nhất 1 nhóm thuộc tính theo thứ tự ưu tiên nghiêm ngặt: <b>J &gt; K &gt; L &gt; M</b>.<br/>"
                      "• <b>J:</b> TK Hệ thống CFS (Goodwill, NCI, Khử trùng vốn...).<br/>"
                      "• <b>K:</b> TK Bắt buộc của Tập đoàn.<br/>"
                      "• <b>L:</b> TK Phải chi tiết trên PMKT đơn vị.<br/>"
                      "• <b>M:</b> TK Phục vụ Thuyết minh BCTC.", style_body)
        ]
    ]
    principles_table = Table(principles_data, colWidths=[256, 267])
    principles_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#F8FAFC')),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('VALIGN', (0, 0), (-1, -1), 'TOP')
    ]))
    story.append(principles_table)
    story.append(Spacer(1, 10))

    # =========================================================================
    # PHẦN 3: CHECKLIST CHI TIẾT 7 GIAI ĐOẠN THỰC THI (ACTIONABLE CHECKLIST)
    # =========================================================================
    story.append(create_section_header("III. CHECKLIST CÁC VIỆC CẦN LÀM ĐỂ XÂY DỰNG GROUP CoA TẬP ĐOÀN HPG"))
    story.append(Spacer(1, 5))

    story.append(Paragraph(
        "Dưới đây là Checklist chi tiết <b>42 hạng mục công việc</b> phân rã qua 7 giai đoạn thực thi, "
        "được thiết kế chuyên biệt cho hệ thống dữ liệu đa phần mềm, đa ngành của Tập đoàn Hòa Phát để Kế toán trưởng rà soát và phê duyệt:",
        style_body
    ))

    # Dữ liệu Checklist 7 giai đoạn
    checklist_rows = [
        [
            Paragraph("Mã", style_th),
            Paragraph("Nội dung Công việc Cụ thể", style_th),
            Paragraph("Sản phẩm Đầu ra / Tiêu chí Hoàn thành (KPI)", style_th),
            Paragraph("Ưu tiên", style_th),
            Paragraph("Trách nhiệm", style_th),
            Paragraph("Trạng thái", style_th)
        ],

        # GIAI ĐOẠN 1
        [
            Paragraph("<b>GĐ 1</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 1: TIẾP NHẬN, THU THẬP &amp; TIỀN XỬ LÝ DỮ LIỆU NGUỒN CÔNG TY CON</b>", style_td_bold),
            Paragraph("Hoàn tất bộ dữ liệu sạch, đồng nhất cấu trúc từ 34 file đầu vào", style_td_bold),
            Paragraph("CAO", style_badge_high),
            Paragraph("AI Agent / IT", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("1.1", style_td_center),
            Paragraph("Kiểm kê và đối chiếu toàn bộ 34 tệp Excel tài khoản trong <code>Danh muc TKKT</code> với cây tổ chức hợp nhất (C1, C2, C3, C4, LK).", style_td),
            Paragraph("Ma trận kiểm kê đơn vị thành viên đầy đủ mã ĐVCS, mã đối tượng, MST và tỷ lệ sở hữu.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("1.2", style_td_center),
            Paragraph("Chuyển đổi toàn diện các tệp Excel cổ điển <code>.xls</code> (B00, G8C, N1C, O0A) sang định dạng <code>.xlsx</code> hiện đại.", style_td),
            Paragraph("100% tệp dữ liệu được mở đọc trơn tru qua OpenPyXL, không phát sinh lỗi OLE2/BIFF8.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("1.3", style_td_center),
            Paragraph("Xây dựng module tự động chuyển đổi bảng mã font chữ <b>TCVN3 (ABC) sang Unicode UTF-8 dựng sẵn</b> cho file <code>N0A.xlsx</code> (Bravo 6.0).", style_td),
            Paragraph("Toàn bộ tên tài khoản tiếng Việt của N0A hiển thị chuẩn xác, không còn ký tự rác (h\xadng, phè...).", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("1.4", style_td_center),
            Paragraph("Tiền xử lý và làm sạch dữ liệu mã tài khoản: Bóc tách khoảng trắng, dấu chấm phân cách (<code>111.1</code>), ký tự ẩn, ngắt dòng trong ô.", style_td),
            Paragraph("Trường mã TK được chuẩn hóa thành chuỗi text thuần túy; nhận diện đúng header row từng sheet.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("1.5", style_td_center),
            Paragraph("Xử lý chuyên biệt cấu trúc <b>SAP G/L 10 số</b> của Thép Dung Quất (<code>G3A.xlsx</code>: <code>1111010100</code>) và các đơn vị phụ thuộc.", style_td),
            Paragraph("Lập bảng quy đổi cấu trúc mã SAP sang hệ thống phân cấp chuẩn mực kế toán Việt Nam.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT G3A", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 2
        [
            Paragraph("<b>GĐ 2</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 2: PHÂN TÍCH PHÂN CẤP &amp; TÁCH BIỆT TÀI KHOẢN MẸ VS TÀI KHOẢN LÁ</b>", style_td_bold),
            Paragraph("Xác định chính xác 100% TK Lá trực tiếp hạch toán và loại bỏ TK Mẹ", style_td_bold),
            Paragraph("CAO", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("2.1", style_td_center),
            Paragraph("Xây dựng thuật toán phân tích cây quan hệ tài khoản (Prefix Matching Tree Engine) độc lập cho từng hệ thống PMKT của 34 đơn vị.", style_td),
            Paragraph("Xác định chính xác tài khoản nào là tiền tố của tài khoản khác dài hơn trong cùng hệ thống.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("2.2", style_td_center),
            Paragraph("Phân tách tuyệt đối <b>Tài khoản Mẹ (Parent)</b>: Tích cờ <code>TK mẹ? = [X]</code> và để trống mã Group CoA để không gây trùng số liệu hợp nhất.", style_td),
            Paragraph("Bảng thống kê toàn bộ tài khoản mẹ tổng hợp (<code>Danh_Sach_TK_Me_Loai_Bo</code>) kèm lý do loại trừ.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("2.3", style_td_center),
            Paragraph("Trích xuất toàn bộ danh mục <b>Tài khoản Lá (Leaf)</b>: Là các tài khoản con ở cấp thấp nhất trực tiếp phát sinh số dư và số phát sinh.", style_td),
            Paragraph("Danh sách ~12.000 - 15.000 tài khoản lá sẵn sàng cho bước ánh xạ vào Group CoA 8 số.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("2.4", style_td_center),
            Paragraph("Rà soát ngoại lệ hạch toán: Nhận diện các tài khoản trung gian vừa có tài khoản con vừa có phát sinh trên phần mềm (nếu có).", style_td),
            Paragraph("Biên bản ghi nhận các trường hợp ngoại lệ và khuyến nghị đơn vị tất toán chuyển số dư về TK con.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI / KTT ĐV", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 3
        [
            Paragraph("<b>GĐ 3</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 3: THIẾT KẾ KHUNG GROUP CoA 8 CHỮ SỐ CHUẨN TT99 &amp; CFS CHO HPG</b>", style_td_bold),
            Paragraph("Bộ Group CoA hoàn chỉnh 400+ TK đặc thù cho ngành Thép, Nông nghiệp, Gia dụng, BĐS", style_td_bold),
            Paragraph("ĐẶC BIỆT", style_badge_high),
            Paragraph("KTT TĐ / AI", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("3.1", style_td_center),
            Paragraph("Khởi tạo khung Group CoA 8 số nền tảng theo <b>Thông tư 99/2025/TT-BTC</b> (thay thế triệt để các TK cũ theo TT200: bãi bỏ 129, 139, 159, 311, 415, 431...).", style_td),
            Paragraph("Bộ mã tài khoản <code>XXXXYYYY</code> chuẩn mực kế toán doanh nghiệp mới nhất có hiệu lực.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.2", style_td_center),
            Paragraph("Thiết kế nhóm tài khoản đặc thù <b>Khối Gang thép &amp; Khai khoáng</b>: Quặng sắt, Than cốc, Phôi thép, HRC, Thép xây dựng, Ray thép, Phụ kiện cơ khí, Cảng biển Dung Quất.", style_td),
            Paragraph("Tài khoản chi tiết kho nguyên vật liệu, chi phí SX dở dang TK 154, giá vốn TK 632 phân rã theo dòng sản phẩm.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT Thép", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.3", style_td_center),
            Paragraph("Thiết kế nhóm tài khoản đặc thù <b>Khối Nông nghiệp</b>: Triển khai <b>Tài sản sinh học TK 215 theo TT99</b> (Heo giống, Bò Úc, Vườn cây), Thức ăn chăn nuôi, Gia cầm.", style_td),
            Paragraph("Chuẩn hóa tài khoản hạch toán chi phí nuôi trồng, hao hụt tự nhiên và đánh giá lại giá trị hợp lý TSSH.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT Nông nghiệp", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.4", style_td_center),
            Paragraph("Thiết kế nhóm tài khoản đặc thù <b>Khối Điện máy &amp; Gia dụng</b>: Dự phòng chi phí bảo hành (TK 352), Chiết khấu thương mại đại lý (TK 521), Doanh thu theo kênh bán lẻ/POS.", style_td),
            Paragraph("Mã tài khoản chuyên biệt theo dõi công nợ nhà phân phối, bảo hành điều hòa, tủ đông, máy lọc nước.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI / KTT Gia dụng", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.5", style_td_center),
            Paragraph("Thiết kế nhóm tài khoản đặc thù <b>Khối Bất động sản &amp; KCN</b>: Bất động sản Đầu tư (TK 217), Chi phí XDCB dở dang dự án KCN (TK 241), Doanh thu nhận trước thuê đất KCN 30-50 năm (TK 3387).", style_td),
            Paragraph("Phân rã rõ ràng Doanh thu chưa thực hiện ngắn hạn (<code>33870010</code>) và dài hạn (<code>33870020</code>).", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT BĐS", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.6", style_td_center),
            Paragraph("Thiết lập <b>Bộ Tài khoản Hệ thống phục vụ Hợp nhất BCTC (CFS)</b>: Goodwill (<code>22110010</code>), Lợi ích CĐKKS NCI (<code>42910010</code>), Khử trùng vốn đầu tư (<code>22110090</code>), Khử trùng cty LDLK (<code>22210090</code>).", style_td),
            Paragraph("20+ tài khoản kỹ thuật CFS phục vụ tự động hóa toàn diện các bút toán khử trùng hợp nhất.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT TĐ", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("3.7", style_td_center),
            Paragraph("Áp dụng cơ chế phân loại thuộc tính loại trừ lẫn nhau <b>J &gt; K &gt; L &gt; M</b> và chuẩn hóa 100% cột Phân loại Kỳ hạn thành Ngắn hạn/Dài hạn.", style_td),
            Paragraph("Sheet <code>Data</code> của Group CoA đạt chuẩn 14 cột thuộc tính, 0 lỗi mâu thuẫn thuộc tính.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 4
        [
            Paragraph("<b>GĐ 4</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 4: XÂY DỰNG &amp; TỰ ĐỘNG HÓA ĐỘNG CƠ ÁNH XẠ NGỮ NGHĨA (SEMANTIC MAPPING)</b>", style_td_bold),
            Paragraph("Ánh xạ chính xác 100% toàn bộ tài khoản lá vào Group CoA 8 số", style_td_bold),
            Paragraph("ĐẶC BIỆT", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("4.1", style_td_center),
            Paragraph("Xây dựng bộ từ điển ngữ nghĩa kế toán chuyên sâu (Semantic Lexicon) cho ngành luyện kim, nông nghiệp, sản xuất công nghiệp và thương mại.", style_td),
            Paragraph("Từ điển nhận diện hàng nghìn thuật ngữ kế toán đặc thù và tên viết tắt của các công ty con.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("4.2", style_td_center),
            Paragraph("Cấu hình quy tắc ngữ nghĩa chuyên sâu cho <b>Nhóm 138</b>: Tách biệt Phải thu khác (<code>13880040</code>), Tài sản thiếu chờ xử lý (<code>13810010</code>), Cổ tức lợi nhuận chia (<code>13880011</code>), Phải thu dài hạn (<code>13880020/30</code>).", style_td),
            Paragraph("Triệt tiêu 100% lỗi gộp sai bản chất giữa tài sản thiếu và công nợ phải thu khác.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("4.3", style_td_center),
            Paragraph("Cấu hình quy tắc ngữ nghĩa cho <b>Nhóm 338</b>: Tài sản thừa (<code>33810010</code>), KPCĐ (<code>3382</code>), BHXH (<code>3383</code>), BHYT (<code>3384</code>), CPH (<code>3385</code>), BHTN (<code>3386</code>), Doanh thu chưa thực hiện (<code>3387</code>), Phải trả khác (<code>3388</code>).", style_td),
            Paragraph("Phân loại chuẩn xác nghĩa vụ với người lao động, cơ quan bảo hiểm và đối tác thuê hạ tầng KCN.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("4.4", style_td_center),
            Paragraph("Cấu hình tự động bóc tách ngoại tệ cho nhóm <b>111, 112, 113</b>: Nhận diện chính xác đuôi ngoại tệ USD (<code>0011</code>), EUR (<code>0012</code>), GBP (<code>0013</code>), JPY (<code>0015</code>), AUD (<code>0017</code>), CNY...", style_td),
            Paragraph("Tài khoản ngoại tệ được map chính xác phục vụ đánh giá chênh lệch tỷ giá hối đoái cuối kỳ.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("4.5", style_td_center),
            Paragraph("Cấu hình động cơ nhận diện <b>Giao dịch &amp; Số dư Công nợ Nội bộ Tập đoàn</b>: Quét từ khóa 'nội bộ', 'chi nhánh', mã ĐVCS (G1A, G3A, N1A...) để map vào tài khoản 136/336 hoặc tài khoản nội bộ tương ứng.", style_td),
            Paragraph("100% giao dịch mua bán, cho vay, phải thu, phải trả nội bộ sẵn sàng cho bút toán khử trùng trên CFS.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("4.6", style_td_center),
            Paragraph("Thực thi ánh xạ tự động toàn bộ ~15.000 tài khoản lá của 34 đơn vị vào Group CoA. <b>Tuyệt đối nghiêm cấm phát sinh mã tự tạo <code>[Auto]</code></b> ngoài chuẩn mực.", style_td),
            Paragraph("Tỷ lệ bao phủ đạt 100% số tài khoản lá; không có tài khoản nào bị bỏ trống mã Group CoA.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 5
        [
            Paragraph("<b>GĐ 5</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 5: ĐỘNG CƠ CẢNH BÁO RỦI RO MAPPING &amp; LỖ HỔNG KẾ TOÁN</b>", style_td_bold),
            Paragraph("Rà soát, phát hiện và triệt tiêu toàn bộ rủi ro lệch chuẩn BCTC", style_td_bold),
            Paragraph("CAO", style_badge_high),
            Paragraph("AI / KTT ĐV", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("5.1", style_td_center),
            Paragraph("Quét và triệt tiêu rủi ro <b>Lệch Kỳ hạn</b>: Đơn vị theo dõi Dài hạn nhưng Group CoA là Ngắn hạn (hoặc ngược lại). Tự động điều chỉnh sang mã đối ứng chuẩn.", style_td),
            Paragraph("Số lượng rủi ro lệch kỳ hạn trong sheet <code>Rui_Ro_Mapping</code> triệt tiêu về <b>0</b>.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("5.2", style_td_center),
            Paragraph("Quét rủi ro <b>Giao dịch nội bộ chưa phân loại</b>: Tên tài khoản có tính chất nội bộ nhưng đang map vào tài khoản bên thứ 3.", style_td),
            Paragraph("Danh sách cảnh báo chi tiết từng đơn vị để chuyển đổi sang tài khoản 136/336.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("5.3", style_td_center),
            Paragraph("Quét rủi ro <b>Tài khoản Kỹ thuật / Clearing trung gian</b> (AR-AP clearing, GL clearing, PO clearing...) chưa phân loại hoặc chưa tất toán.", style_td),
            Paragraph("Cảnh báo số dư tài khoản clearing bắt buộc phải đối soát về 0 trước thời điểm khóa sổ hợp nhất.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("5.4", style_td_center),
            Paragraph("Quét và cảnh báo các tài khoản theo <b>Chế độ Kế toán cũ đã bãi bỏ</b> theo TT200/QĐ15 (VD: TK 129, 139, 159, 311, 315, 342, 415, 431, 512, 611, 631).", style_td),
            Paragraph("Hướng dẫn chi tiết chuyển đổi số dư sang các tài khoản chuẩn theo TT99 (229, 341, 353...).", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("5.5", style_td_center),
            Paragraph("Xuất bản Sheet chuyên sâu <code>Rui_Ro_Mapping</code> với đầy đủ 12 cột thông tin, phân loại mức độ nghiêm trọng (Cao / Trung bình) và khuyến nghị xử lý.", style_td),
            Paragraph("Công cụ rà soát trực quan cho Kế toán trưởng Tập đoàn trước khi chốt dữ liệu hợp nhất.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 6
        [
            Paragraph("<b>GĐ 6</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 6: ĐÁNH GIÁ ĐƠN VỊ &amp; XÁC ĐỊNH TÀI KHOẢN CẦN BỔ SUNG TRÊN PMKT</b>", style_td_bold),
            Paragraph("Báo cáo đánh giá năng lực hạch toán &amp; hướng dẫn công ty con mở thêm tiểu khoản", style_td_bold),
            Paragraph("CAO", style_badge_high),
            Paragraph("KTT ĐV / AI", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("6.1", style_td_center),
            Paragraph("Thiết lập Ma trận Đối chiếu danh mục tài khoản đơn vị thành viên với Danh mục Tài khoản Bắt buộc (48 TK) &amp; Cần Chi Tiết (34 TK) của Tập đoàn.", style_td),
            Paragraph("Đánh giá tỷ lệ đạt chuẩn của từng công ty con phân rã theo 6 nhóm trọng điểm.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("6.2", style_td_center),
            Paragraph("Tích dấu <code>[X]</code> trực tiếp tại cột <code>Cần bổ sung TK trên PMKT?</code> trên bảng Mapping cho từng tài khoản thiếu chi tiết.", style_td),
            Paragraph("Kế toán đơn vị nhận diện ngay lập tức tài khoản nào của họ cần mở thêm tiểu khoản con trên PMKT.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("6.3", style_td_center),
            Paragraph("Tổng hợp Báo cáo Dashboard Executive (<code>Summary_TK_Bat_Buoc_Bo_Sung</code>) và Bảng đánh giá chi tiết theo từng đơn vị (<code>Danh_Gia_Don_Vi_Thieu_TK</code>).", style_td),
            Paragraph("Thống kê tỷ lệ hoàn thành (%) và số lượng tài khoản còn thiếu của từng công ty con.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("6.4", style_td_center),
            Paragraph("Biên soạn Bảng hướng dẫn chi tiết mở tài khoản trên PMKT (<code>Chi_Tiet_TK_Thieu</code>) gom nhóm theo hệ thống phần mềm (SAP, Bravo, Fast).", style_td),
            Paragraph("Cẩm nang kỹ thuật chuyển giao cho Quản trị hệ thống ERP / IT mở tài khoản đồng loạt.", style_td),
            Paragraph("Trung bình", style_badge_med),
            Paragraph("AI / IT ĐV", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],

        # GIAI ĐOẠN 7
        [
            Paragraph("<b>GĐ 7</b>", style_td_bold),
            Paragraph("<b>GIAI ĐOẠN 7: ĐÓNG GÓI BỘ SẢN PHẨM ĐẦU RA EXCEL &amp; HỌP NGHIỆM THU NGHIỆP VỤ</b>", style_td_bold),
            Paragraph("Bàn giao bộ tệp kết quả hoàn chỉnh, vượt qua Data Quality Gate và ban hành áp dụng", style_td_bold),
            Paragraph("ĐẶC BIỆT", style_badge_high),
            Paragraph("KTT TĐ / BLĐ", style_td_center),
            Paragraph("[ ] Chưa làm", style_status_pending)
        ],
        [
            Paragraph("7.1", style_td_center),
            Paragraph("Xuất bản tệp <b><code>Group_CoA_Tap_Doan_HPG.xlsx</code></b> (6 Sheet): <code>Data</code> (14 cột), <code>Change_Log</code>, <code>TK_Dac_Thu_Can_Bo_Sung</code>, <code>Info</code>, <code>Comment</code>, <code>Review</code>.", style_td),
            Paragraph("Tệp Group CoA chuẩn mực, áp dụng hàm lưu an toàn chống xung đột OneDrive/Excel lock.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("7.2", style_td_center),
            Paragraph("Xuất bản tệp <b><code>Mapping_CoA_Don_Vi_vs_Group_HPG.xlsx</code></b> (8 Sheet chuyên sâu): Summary, Tong_Hop_Mapping, Rui_Ro_Mapping, Danh_Sach_TK_Me_Loai_Bo, Danh_Gia_Don_Vi_Thieu_TK, Chi_Tiet_TK_Thieu, Mapping_Theo_He_Thong, Kiem_Tra_Do_Bao_Phu.", style_td),
            Paragraph("Tệp Mapping đầy đủ 100% dữ liệu ~15.000 tài khoản, phân cách số chuẩn tài chính, mã Text (@).", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI Agent", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("7.3", style_td_center),
            Paragraph("Kiểm tra nghiệm thu Chất lượng Dữ liệu (<b>Data Quality Gate</b>):<br/>"
                      "• 0 tài khoản mang mã <code>[Auto]</code>.<br/>"
                      "• 0 rủi ro lệch kỳ hạn trong Sheet Rui_Ro_Mapping.<br/>"
                      "• 100% tài khoản lá được ánh xạ đầy đủ.<br/>"
                      "• 100% tài khoản mẹ được tách biệt và để trống mã Group.", style_td),
            Paragraph("Biên bản nghiệm thu kỹ thuật xác nhận chất lượng dữ liệu đạt 100% tiêu chuẩn CFS.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("AI / KTT TĐ", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("7.4", style_td_center),
            Paragraph("Tổ chức Hội thảo Rà soát Nghiệp vụ &amp; Chốt danh mục cùng Kế toán trưởng Tập đoàn và Kế toán trưởng các Tổng công ty phụ trách 4 khối.", style_td),
            Paragraph("Biên bản thống nhất phương án mapping và ký duyệt ban hành bộ Group CoA chính thức.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("KTT TĐ / KTT ĐV", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ],
        [
            Paragraph("7.5", style_td_center),
            Paragraph("Nạp dữ liệu Group CoA và Ma trận Mapping vào phần mềm Hợp nhất BCTC (CFS) để chạy thử nghiệm chu trình hợp nhất kỳ gần nhất.", style_td),
            Paragraph("Báo cáo tài chính hợp nhất chạy thử nghiệm thành công, số liệu cân đối 100%.", style_td),
            Paragraph("Cao", style_badge_high),
            Paragraph("Tổ Triển khai CFS", style_td_center),
            Paragraph("[ ] Chờ duyệt", style_status_pending)
        ]
    ]

    checklist_table = Table(checklist_rows, colWidths=[28, 182, 172, 42, 53, 46])
    checklist_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0A3871')),
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('TOPPADDING', (0, 0), (-1, -1), 2.5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2.5),
        ('LEFTPADDING', (0, 0), (-1, -1), 3),
        ('RIGHTPADDING', (0, 0), (-1, -1), 3),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        # Highlight các hàng tiêu đề giai đoạn
        ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 7), (-1, 7), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 12), (-1, 12), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 20), (-1, 20), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 27), (-1, 27), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 33), (-1, 33), colors.HexColor('#EBF3FB')),
        ('BACKGROUND', (0, 38), (-1, 38), colors.HexColor('#EBF3FB')),
    ]))
    story.append(checklist_table)
    story.append(Spacer(1, 10))

    # =========================================================================
    # PHẦN 4: MA TRẬN PHÂN CÔNG TRÁCH NHIỆM (RACI MATRIX) & TIẾN ĐỘ THỰC HIỆN
    # =========================================================================
    story.append(create_section_header("IV. MA TRẬN PHÂN CÔNG TRÁCH NHIỆM (RACI) &amp; LỘ TRÌNH TIẾN ĐỘ"))
    story.append(Spacer(1, 4))

    story.append(Paragraph(
        "Quy định phân định trách nhiệm:<br/>"
        "• <b>R (Responsible - Người thực hiện):</b> Trực tiếp xây dựng thuật toán, xử lý dữ liệu và tạo sản phẩm.<br/>"
        "• <b>A (Accountable - Người chịu trách nhiệm chính):</b> Kế toán trưởng Tập đoàn phê duyệt và ký ban hành.<br/>"
        "• <b>C (Consulted - Người được tham vấn):</b> Kế toán trưởng công ty con / Chuyên gia nghiệp vụ khối.<br/>"
        "• <b>I (Informed - Người nhận thông tin):</b> Ban Lãnh đạo Tập đoàn / Bộ phận IT triển khai PMKT.",
        style_body
    ))

    raci_data = [
        [
            Paragraph("Giai đoạn / Đầu việc chính", style_th),
            Paragraph("Thời gian Dự kiến", style_th),
            Paragraph("AI Agent / CFS", style_th),
            Paragraph("KTT Tập đoàn", style_th),
            Paragraph("KTT Cty con", style_th),
            Paragraph("Ban CNTT / ERP", style_th),
            Paragraph("Ban Lãnh đạo", style_th)
        ],
        [
            Paragraph("GĐ 1: Tiền xử lý &amp; Chuẩn hóa dữ liệu nguồn 34 đơn vị", style_td),
            Paragraph("Ngày 1 - 2", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("A", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center)
        ],
        [
            Paragraph("GĐ 2: Phân tách cây TK Mẹ vs TK Lá", style_td),
            Paragraph("Ngày 2 - 3", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("A", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center),
            Paragraph("I", style_td_center)
        ],
        [
            Paragraph("GĐ 3: Thiết kế khung Group CoA 8 số chuẩn TT99 &amp; CFS", style_td),
            Paragraph("Ngày 3 - 5", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("<b>A</b>", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center),
            Paragraph("C", style_td_center)
        ],
        [
            Paragraph("GĐ 4: Thực thi Động cơ Semantic Mapping 100% TK Lá", style_td),
            Paragraph("Ngày 5 - 7", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("A", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center),
            Paragraph("I", style_td_center)
        ],
        [
            Paragraph("GĐ 5: Rà soát Rui_Ro_Mapping &amp; Triệt tiêu lệch kỳ hạn", style_td),
            Paragraph("Ngày 7 - 8", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("<b>A</b>", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center),
            Paragraph("I", style_td_center)
        ],
        [
            Paragraph("GĐ 6: Đánh giá đơn vị &amp; Xác định TK cần bổ sung PMKT", style_td),
            Paragraph("Ngày 8 - 9", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("A", style_td_center),
            Paragraph("<b>R / C</b>", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("I", style_td_center)
        ],
        [
            Paragraph("GĐ 7: Đóng gói 2 file Excel, Họp nghiệm thu &amp; Nạp CFS", style_td),
            Paragraph("Ngày 10 - 12", style_td_center),
            Paragraph("<b>R</b>", style_td_center),
            Paragraph("<b>A</b>", style_td_center),
            Paragraph("C", style_td_center),
            Paragraph("R", style_td_center),
            Paragraph("<b>A</b>", style_td_center)
        ]
    ]

    raci_table = Table(raci_data, colWidths=[155, 68, 60, 60, 60, 60, 60])
    raci_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0A3871')),
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F8F9FA')])
    ]))
    story.append(raci_table)

    # NGẮT TRANG ĐỂ PHẦN V VÀ KHỐI KÝ SANG ĐẦU TRANG 5 SẠCH ĐẸP
    story.append(PageBreak())

    # =========================================================================
    # PHẦN 5: BỐN ĐIỂM TRỌNG YẾU KẾ TOÁN TRƯỞNG TẬP ĐOÀN CẦN RÀ SOÁT NGAY
    # =========================================================================
    story.append(create_section_header("V. 4 ĐIỂM NÓNG NGHIỆP VỤ KẾ TOÁN TRƯỞNG HPG CẦN LƯU Ý RÀ SOÁT"))
    story.append(Spacer(1, 5))

    risks_data = [
        [
            Paragraph("STT", style_th),
            Paragraph("Điểm Nóng Nghiệp vụ", style_th),
            Paragraph("Mức độ", style_th),
            Paragraph("Tác động Hợp nhất CFS &amp; Thách thức", style_th),
            Paragraph("Đề xuất Giải pháp Kỹ thuật từ AI Agent", style_th)
        ],
        [
            Paragraph("1", style_td_center),
            Paragraph("<b>Quy đổi Mã SAP 10 số sang Group CoA 8 số</b><br/>(Công ty CP Thép Hòa Phát Dung Quất - G3A)", style_td),
            Paragraph("CAO", style_badge_high),
            Paragraph("Mã G/L của SAP Dung Quất có độ dài 10 ký tự (<code>1111010100</code>). Nếu không có bảng mapping chuẩn ngữ nghĩa, việc nạp số liệu vào phần mềm CFS sẽ bị gián đoạn.", style_td),
            Paragraph("AI Agent sẽ quét đồng thời <b>G/L Account</b> và <b>Long Text</b> để phân tách: 4 số đầu map vào nhóm TT99, 6 số đuôi phân tích ngữ nghĩa để gán mã 8 số đồng nhất.", style_td)
        ],
        [
            Paragraph("2", style_td_center),
            Paragraph("<b>Phân tách Tài sản Sinh học TK 215 theo TT99</b><br/>(Khối Nông nghiệp Hòa Phát)", style_td),
            Paragraph("CAO", style_badge_high),
            Paragraph("Theo Thông tư 99/2025/TT-BTC, tài sản sinh học (đàn heo giống, đàn bò, vườn cây) phải hạch toán riêng trên TK 215 thay vì gộp chung vào TK 211 như trước đây. Đơn vị chưa quen dễ hạch toán nhầm.", style_td),
            Paragraph("Thiết lập mã Group CoA chuyên biệt: <code>21510010</code> (TSSH chịu sự chi phối), <code>21520010</code> (TSSH không chịu sự chi phối); tự động nhận diện từ khóa chăn nuôi để map.", style_td)
        ],
        [
            Paragraph("3", style_td_center),
            Paragraph("<b>Khử trùng Giao dịch Nội bộ Chuỗi giá trị khép kín</b><br/>(Thép &rarr; Cảng &rarr; Gia dụng)", style_td),
            Paragraph("CAO", style_badge_high),
            Paragraph("Hòa Phát có chuỗi giá trị nội bộ cực lớn: Thép Hải Dương/Dung Quất bán phôi, than cốc cho đơn vị con; Cảng Dung Quất thu phí bốc dỡ; Thép cấp nguyên liệu cho Ống thép, Tôn mạ, Container. Lãi nội bộ chưa thực hiện rất phức tạp.", style_td),
            Paragraph("Bắt buộc phân định 100% tài khoản Doanh thu nội bộ (<code>51110020</code>) và Giá vốn nội bộ (<code>63210020</code>), kết hợp với bảng theo dõi đối tượng nội bộ <code>01.TGT...</code> trong cây cty con.", style_td)
        ],
        [
            Paragraph("4", style_td_center),
            Paragraph("<b>Xử lý Doanh thu Nhận trước Thuê đất KCN Dài hạn</b><br/>(Khối Bất động sản Hòa Phát)", style_td),
            Paragraph("TRUNG BÌNH", style_badge_med),
            Paragraph("Các công ty phát triển hạ tầng KCN (Phố Nối A, Hòa Mạc...) thu tiền thuê hạ tầng 30-50 năm. Nếu hạch toán gộp vào TK 3387 ngắn hạn sẽ làm sai lệch nghiêm trọng tỷ số thanh toán trên BCTC hợp nhất.", style_td),
            Paragraph("Bắt buộc tách 2 tài khoản Group CoA: <code>33870010</code> (Ngắn hạn - phân bổ trong 12 tháng) và <code>33870020</code> (Dài hạn - kỳ hạn trên 12 tháng); tự động quét từ khóa để phân bổ.", style_td)
        ]
    ]

    risks_table = Table(risks_data, colWidths=[28, 115, 40, 170, 170])
    risks_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0A3871')),
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#E1E4E8')),
        ('TOPPADDING', (0, 0), (-1, -1), 3.5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3.5),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F8F9FA')])
    ]))
    story.append(risks_table)
    story.append(Spacer(1, 15))

    # =========================================================================
    # PHẦN KÝ DUYỆT (SIGN-OFF BLOCK)
    # =========================================================================
    sign_block = [
        [
            Paragraph("<b>ĐẠI DIỆN ĐỘI NGŨ TƯ VẤN / AI AGENT</b><br/><i>(Ký và ghi rõ họ tên)</i><br/><br/><br/><br/><b>AI Agent - Trợ lý CFS</b>", style_meta_val),
            Paragraph("<b>KẾ TOÁN TRƯỞNG TẬP ĐOÀN HÒA PHÁT</b><br/><i>(Xem xét và phê duyệt)</i><br/><br/><br/><br/><b>........................................................</b>", style_meta_val),
            Paragraph("<b>BAN LÃNH ĐẠO TẬP ĐOÀN HÒA PHÁT</b><br/><i>(Phê duyệt ban hành)</i><br/><br/><br/><br/><b>........................................................</b>", style_meta_val)
        ]
    ]
    sign_table = Table(sign_block, colWidths=[174, 174, 175])
    sign_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#D0D7DE')),
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#FAFAFA')),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
        ('RIGHTPADDING', (0, 0), (-1, -1), 8),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'TOP')
    ]))
    story.append(KeepTogether(sign_table))

    # Build PDF
    doc.build(story, canvasmaker=NumberedCanvas)
    print(f"XUẤT PDF THÀNH CÔNG: {output_path} (Kích thước: {os.path.getsize(output_path)} bytes)")

if __name__ == '__main__':
    base_out = r'c:\Users\HoangVD8\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\Skill-GroupCoA Generator\Output\HPG'
    pdf_file = os.path.join(base_out, 'Checklist_Xay_Dung_Group_CoA_Tap_Doan_Hoa_Phat_HPG.pdf')
    create_hpg_checklist_pdf(pdf_file)
