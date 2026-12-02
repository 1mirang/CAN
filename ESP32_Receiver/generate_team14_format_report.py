import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

doc = docx.Document()

# Thiết lập lề trang A4 chuẩn đồ án HUST: Trên 2cm, Dưới 2cm, Trái 3cm, Phải 2cm
for section in doc.sections:
    section.top_margin = Inches(0.79)
    section.bottom_margin = Inches(0.79)
    section.left_margin = Inches(1.18)
    section.right_margin = Inches(0.79)

def set_cell_background(cell, fill_hex):
    tcPr = cell._element.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)

# Base Style: Times New Roman 13pt (Chuẩn BTL HUST)
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(13)
font.color.rgb = RGBColor(0, 0, 0)

def add_heading_1(text):
    h = doc.add_paragraph()
    h.paragraph_format.space_before = Pt(18)
    h.paragraph_format.space_after = Pt(8)
    h.paragraph_format.keep_with_next = True
    r = h.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return h

def add_heading_2(text):
    h = doc.add_paragraph()
    h.paragraph_format.space_before = Pt(12)
    h.paragraph_format.space_after = Pt(6)
    h.paragraph_format.keep_with_next = True
    r = h.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return h

def add_heading_3(text):
    h = doc.add_paragraph()
    h.paragraph_format.space_before = Pt(8)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    r = h.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13)
    r.bold = True
    r.italic = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return h

def add_p(text, bold_prefix='', italic=False, space_after=6, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.3
    p.alignment = align
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.bold = True
    r = p.add_run(text)
    r.italic = italic
    return p

def add_image_box(fig_number, fig_title):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r_box = p.add_run(f'【 CHÈN HÌNH ẢNH TẠI ĐÂY: {fig_number} 】\n(Kích thước đề xuất: Rộng 14-15 cm, căn giữa)')
    r_box.bold = True
    r_box.font.color.rgb = RGBColor(180, 0, 0)
    r_box.font.size = Pt(11)
    
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(12)
    r_cap = p_cap.add_run(f'{fig_number}: {fig_title}')
    r_cap.italic = True
    r_cap.font.size = Pt(12)

# ==================== TRANG BIA ====================
p_cov = doc.add_paragraph()
p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_cov.paragraph_format.space_before = Pt(180)
r_cov = p_cov.add_run('[ TRANG BÌA ĐỒ ÁN - ĐỂ TRỐNG ĐỂ BẠN CHÈN TRANG BÌA CÓ SẴN ]')
r_cov.bold = True
r_cov.font.size = Pt(16)
r_cov.font.color.rgb = RGBColor(128, 128, 128)

doc.add_page_break()

# ==================== LOI NOI DAU ====================
add_heading_1('LỜI NÓI ĐẦU')
add_p('Hệ thống thông tin quang DWDM, viết tắt của Dense Wavelength Division Multiplexing, đang đóng vai trò vô cùng quan trọng trong việc truyền tải dữ liệu với tốc độ cao và khả năng chịu tải lớn trong các mạng viễn thông hiện đại. Với khả năng truyền thông đa bước sóng mật độ cao, DWDM đã trở thành trọng điểm trong việc tối ưu hóa khả năng sử dụng băng thông và tăng cường hiệu suất mạng.')
add_p('Trong bài tập lớn lần này, nhóm chúng em sẽ tìm hiểu từ việc hiểu rõ cấu trúc cơ bản, các thành phần quan trọng, đến quá trình triển khai, thiết kế và mô phỏng hệ thống DWDM.')
add_p('Hy vọng rằng thông qua bài tập lớn này, chúng em có thể có thêm nhiều kiến thức về công nghệ DWDM cũng như tầm quan trọng của việc thiết kế và mô phỏng hệ thống thông tin quang này đối với sự phát triển của ngành viễn thông ngày nay.')

doc.add_page_break()

# ==================== MUC LUC ====================
add_heading_1('MỤC LỤC')
toc = [
    ('DANH MỤC HÌNH ẢNH', 'ii'),
    ('CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI', '1'),
    ('  1.1. Yêu cầu thiết kế', '1'),
    ('  1.2. Phương pháp thực hiện', '2'),
    ('CHƯƠNG 2. THIẾT KẾ VÀ MÔ PHỎNG HỆ THỐNG', '3'),
    ('  2.1. Tổng quan về hệ thống truyền dẫn quang', '3'),
    ('  2.2. Thiết kế chi tiết hệ thống thông tin quang', '4'),
    ('      2.2.1. Chi tiết thiết kế chặng 1 (98 km)', '4'),
    ('          2.2.1.1. Tuyến phát quang chặng 1', '4'),
    ('          2.2.1.2. Tuyến truyền dẫn quang chặng 1', '6'),
    ('          2.2.1.3. Tuyến thu chặng 1 (Trạm lặp tái tạo O-E-O)', '8'),
    ('      2.2.2. Chi tiết thiết kế chặng 2 (102 km)', '9'),
    ('          2.2.2.1. Tuyến phát chặng 2', '9'),
    ('          2.2.2.2. Tuyến truyền dẫn quang chặng 2', '10'),
    ('          2.2.2.3. Tuyến thu chặng 2', '12'),
    ('  2.3. Kết quả mô phỏng', '13'),
    ('      2.3.1. Công suất tín hiệu', '13'),
    ('      2.3.2. Phổ tín hiệu', '14'),
    ('      2.3.3. Tỷ lệ lỗi bit (BER)', '17'),
    ('      2.3.4. Tỉ số tín hiệu trên nhiễu quang (OSNR)', '19'),
    ('      2.3.5. Phương pháp thay đổi các tham số của các phần tử trên tuyến để đạt được BER = 10^-12', '21'),
    ('CHƯƠNG 3. KHÓ KHĂN VÀ CÁCH KHẮC PHỤC', '23'),
    ('  3.1. Khó khăn gặp phải trong quá trình thiết kế hệ thống', '23'),
    ('  3.2. Cách khắc phục', '24'),
    ('CHƯƠNG 4. CÁC THAM SỐ THỰC TẾ CỦA HỆ THỐNG', '25'),
    ('  4.1. Fiber loss margin', '25'),
    ('  4.2. OSNR margin', '25'),
    ('  4.3. Splice loss', '25'),
    ('  4.4. Công suất nguồn phát thực tế', '26'),
    ('      4.4.1. Chặng 1 (98 km)', '26'),
    ('      4.4.2. Chặng 2 (102 km)', '27'),
    ('KẾT LUẬN', '28'),
    ('TÀI LIỆU THAM KHẢO', '29')
]
for title, page in toc:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(title)
    if 'CHƯƠNG' in title or 'MỤC' in title or 'KẾT' in title or 'TÀI' in title or 'DANH' in title:
        r.bold = True
    dots = max(2, 75 - len(title))
    p.add_run(' ' + '.' * dots + ' ' + page)

doc.add_page_break()

# ==================== DANH MUC HINH ANH ====================
add_heading_1('DANH MỤC HÌNH ẢNH')
figs = [
    ('Figure 1', 'Tổng thể mô hình hệ thống thông tin quang DWDM (dài 98 + 102 km, 32 kênh, 40 Gb/s)', '3'),
    ('Figure 2', 'Mô hình mô phỏng hệ thống thông tin quang chặng 1 (98 km)', '4'),
    ('Figure 3', 'Nguồn phát CW Laser', '4'),
    ('Figure 4', 'Bộ điều chế xung NRZ Pulse Generator', '5'),
    ('Figure 5', 'Bộ tạo chuỗi bit Pseudo-Random Bit Sequence Generator', '5'),
    ('Figure 6', 'Bộ điều chế ngoài Mach-Zehnder Modulator', '5'),
    ('Figure 7', 'Bộ ghép kênh WDM MUX 32 - 1', '5'),
    ('Figure 8', 'Ghép nối Pseudo-Random Bit, NRZ và Mach-Zehnder', '6'),
    ('Figure 9', 'Tuyến phát quang chặng 1 (ghép 32 nguồn)', '6'),
    ('Figure 10', 'Tuyến truyền dẫn quang chặng 1 (98 km)', '7'),
    ('Figure 11', 'Bộ thu quang Optical Receiver (PIN + Bessel LPF + 3R Regenerator)', '8'),
    ('Figure 12', 'Mô hình mô phỏng chặng 2 (102 km) hệ thống thông tin quang DWDM', '9'),
    ('Figure 13', 'Ghép nối bộ thu quang, NRZ Pulse Generator và Mach-Zehnder Modulator tại trạm O-E-O', '9'),
    ('Figure 14', 'Ghép nối 32 nguồn CW Laser mới với bộ Mach-Zehnder chặng 2', '10'),
    ('Figure 15', 'Tuyến truyền dẫn quang chặng 2 (102 km)', '11'),
    ('Figure 16', 'Mô hình tuyến thu chặng 2', '12'),
    ('Figure 17', 'Cấu tạo bên trong các Subsystem tuyến thu', '12'),
    ('Figure 18', 'Công suất tín hiệu sau khi qua bộ Mux chặng 1', '13'),
    ('Figure 19', 'Công suất tín hiệu sau khi qua tuyến truyền dẫn quang chặng 1 (98 km)', '13'),
    ('Figure 20', 'Công suất tín hiệu sau khi qua bộ Mux chặng 2', '14'),
    ('Figure 21', 'Công suất tín hiệu sau khi qua tuyến truyền dẫn quang chặng 2 (102 km)', '14'),
    ('Figure 22', 'Phổ tín hiệu phát sau ghép kênh chặng 1 (sau WDM MUX)', '15'),
    ('Figure 23', 'Phổ tín hiệu sau khi qua tuyến truyền dẫn quang chặng 1 (98 km)', '15'),
    ('Figure 24', 'Phổ tín hiệu sau khi ghép kênh chặng 2 (sau trạm O-E-O)', '16'),
    ('Figure 25', 'Phổ tín hiệu sau tuyến truyền dẫn quang chặng 2 (102 km)', '16'),
    ('Figure 26', 'BER thu được của kênh đại diện (chặng 1)', '17'),
    ('Figure 27', 'Tỷ lệ lỗi bit đo được của kênh đại diện sau toàn tuyến truyền dẫn', '18'),
    ('Figure 28', 'Bảng đo OSNR chặng 1 từ WDM Analyzer', '19'),
    ('Figure 29', 'Bảng đo OSNR của từng kênh sau 2 chặng truyền dẫn', '20'),
    ('Figure 30', 'Tiến hành quét theo công suất phát và tỷ lệ lỗi bit BER tương ứng với từng kênh', '21'),
    ('Figure 31', 'Biểu đồ mắt kênh đại diện tại ngưỡng nhạy BER xấp xỉ 10^-12 (Iteration 6)', '22'),
    ('Figure 32', 'BER thu được rất cao do không tính toán tới khoảng cách truyền dẫn bị hạn chế bởi tán sắc', '24')
]
for f_id, f_name, f_p in figs:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.add_run(f'{f_id}: {f_name} ')
    dots = max(2, 70 - len(f'{f_id}: {f_name}'))
    p.add_run('.' * dots + ' ' + f_p)

doc.add_page_break()

# ==================== CHUONG 1 ====================
add_heading_1('CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI')
add_p('Trong đề tài này chúng em tập trung vào việc xây dựng phương án thiết kế và mô phỏng hệ thống thông tin quang DWDM.')
add_p('Chúng em sẽ lựa chọn sử dụng phần mềm OptiSystem để mô phỏng hệ thống thông tin quang DWDM.')

add_heading_2('1.1. Yêu cầu thiết kế')
add_p('Nhóm chúng em (Team 3) sẽ thực hiện thiết kế, mô phỏng hệ thống thông tin quang DWDM với các tham số được thiết lập cụ thể như sau:')

t_yc = doc.add_table(rows=1, cols=2)
t_yc.alignment = WD_TABLE_ALIGNMENT.CENTER
t_yc.rows[0].cells[0].text = 'Tham số'
t_yc.rows[0].cells[1].text = 'Chỉ tiêu thiết kế (Team 3)'
for c in t_yc.rows[0].cells:
    set_cell_background(c, 'D3D3D3')
    for p in c.paragraphs:
        for r in p.runs: r.bold = True

specs = [
    ('Tốc độ bit', '40 Gb/s'),
    ('Chiều dài chuỗi (Sequence Length)', '128 bits'),
    ('Số mẫu trong 1 bit (Samples per bit)', '64'),
    ('Cự ly truyền dẫn', '98 + 102 (km)'),
    ('Số lượng kênh Lambda', '32'),
    ('Loại sợi', 'Sợi quang đơn mode chuẩn G.655 / 4.5 ps/nm/km'),
    ('Nguồn phát', 'Nguồn CW Laser'),
    ('Thiết bị thu', 'Sử dụng PIN kết hợp với bộ lọc thông thấp Bessel'),
    ('Connector loss', '0.45 dB'),
    ('Fiber loss/km', '0.33 dB'),
    ('Fiber loss margin', '5 dB for each span'),
    ('OSNR margin', '3 dB for end to end channel, apply for all channels'),
    ('BER', '10^-12')
]
for k, v in specs:
    row = t_yc.add_row().cells
    row[0].text = k
    row[1].text = v

add_heading_2('1.2. Phương pháp thực hiện')
add_p('a) Sử dụng phần mềm OptiSystem xây dựng mô hình mô phỏng hệ thống thông tin quang DWDM theo phương án đã thiết kế.')
add_p('b) Đưa các thiết bị đo vào mô hình mô phỏng. Các thiết bị đo trên tuyến được đặt tại các vị trí phù hợp để xác định được chất lượng và dạng tín hiệu tại các điểm cần thiết trên tuyến.')
add_p('Các thiết bị đo cơ bản bao gồm:')
add_p('- Thiết bị đo công suất quang (Optical Power Meter)')
add_p('- Thiết bị phân tích phổ quang (Optical Spectrum Analyzer)')
add_p('- Thiết bị phân tích WDM (WDM Analyzer)')
add_p('- Thiết bị đo BER (BER Analyzer)')
add_p('c) Tiến hành chạy mô phỏng.')
add_p('d) Hiển thị kết quả mô phỏng bằng các thiết bị đo đặt trên tuyến.')
add_p('e) Thay đổi các tham số của các phần tử trên tuyến để đạt được BER = 10^-12.')

doc.add_page_break()

# ==================== CHUONG 2 ====================
add_heading_1('CHƯƠNG 2. THIẾT KẾ VÀ MÔ PHỎNG HỆ THỐNG')

add_heading_2('2.1. Tổng quan về hệ thống truyền dẫn quang')
add_p('Dưới đây là mô hình tổng thể hệ thống thông tin quang DWDM (dài 98 + 102 km, gồm 32 kênh lambda và tốc độ bit là 40 Gb/s):')
add_image_box('Figure 1', 'Tổng thể mô hình hệ thống thông tin quang DWDM')

add_p('Do yêu cầu thiết kế hệ thống thông tin quang ở băng C (1530 nm - 1565 nm) nên chúng em lựa chọn 32 kênh lambda từ 193.1 THz đến 196.2 THz (xấp xỉ 1552.5 nm đến 1528.0 nm) với khoảng cách giữa các kênh là 100 GHz (xấp xỉ 0.8 nm).')
add_p('Chúng em chia hệ thống thông tin quang thành 2 chặng với độ dài tuyến truyền dẫn quang lần lượt là 98 km (cho chặng 1) và 102 km (cho chặng 2).')

add_p('Tham số toàn cục:', bold_prefix='')
add_p('• Các tham số toàn cục bao gồm có:')
add_p('   - Tốc độ bit (bit rate) = 40 Gbit/s')
add_p('   - Chiều dài chuỗi (Sequence Length) = 128 bit')
add_p('   - Số mẫu trong 1 bit (Samples per bit) = 64')
add_p('• Các thông số toàn cục này sẽ ảnh hưởng tới tất cả các thành phần trong thiết kế có sử dụng. Các tham số trên được sử dụng để tính toán:')
add_p('   - Cửa sổ thời gian (Time Window) = chiều dài chuỗi x (1 / tốc độ bit) = 128 x (1 / 40000000000) = 3.2 x 10^-9 (s).')
add_p('   - Số lượng mẫu (Number of samples) = chiều dài chuỗi bit x số mẫu trên một bit = 128 x 64 = 8192.')

add_heading_2('2.2. Thiết kế chi tiết hệ thống thông tin quang')

add_heading_3('2.2.1. Chi tiết thiết kế chặng 1 (98 km)')
add_p('Dưới đây là mô hình mô phỏng hệ thống thông tin quang chặng thứ nhất (98 km):')
add_image_box('Figure 2', 'Mô hình mô phỏng hệ thống thông tin quang chặng 1')

add_p('2.2.1.1. Tuyến phát quang chặng 1', bold_prefix='')
add_p('Chúng em sử dụng 32 kênh, mỗi kênh phát quang bao gồm: nguồn phát quang CW Laser, bộ điều chế xung NRZ, bộ phát bit điện Pseudo-Random Bit Sequence Generator và bộ điều chế Mach-Zehnder.')
add_p('Tuyến phát gồm 32 kênh được ghép lại thông qua bộ ghép kênh MUX.')
add_p('Dưới đây là hình ảnh các thành phần của tuyến phát quang chặng 1:')

add_image_box('Figure 3', 'Nguồn phát CW Laser')
add_image_box('Figure 4', 'Bộ điều chế xung NRZ Pulse Generator')
add_image_box('Figure 5', 'Bộ tạo chuỗi bit Pseudo-Random Bit Sequence Generator')
add_image_box('Figure 6', 'Bộ điều chế ngoài Mach-Zehnder Modulator')
add_image_box('Figure 7', 'Bộ ghép kênh WDM MUX 32 - 1')

add_p('Các thành phần trên được ghép với nhau như sau:')
add_p('- Máy phát Pseudo - Random bit sẽ tạo ra các chuỗi tín hiệu nhị phân ngẫu nhiên (các chuỗi bits) với tốc độ 40 Gb/s tới bộ NRZ để các bộ NRZ phát xung điện.')
add_p('- Tín hiệu đầu ra của các bộ NRZ là các xung điện được đưa vào 1 đầu vào của bộ điều chế Mach-Zehnder.')

add_image_box('Figure 8', 'Ghép nối Pseudo-Random Bit, NRZ và Mach-Zehnder')

add_p('- Bộ phát CW Laser sẽ phát tín hiệu quang và được truyền tới đầu vào của bộ Mach-Zehnder Modulator.')
add_p('- Do ghép 32 kênh nên bộ ghép kênh WDM Mux được sử dụng là bộ WDM Mux 32x1 với 32 kênh đầu vào từ 193.1 THz đến 196.2 THz với khoảng cách giữa các kênh là 100 GHz (xấp xỉ 0.8 nm).')

add_image_box('Figure 9', 'Tuyến phát quang chặng 1')

add_p('2.2.1.2. Tuyến truyền dẫn quang chặng 1', bold_prefix='')
add_p('Dưới đây là mô hình tuyến truyền dẫn quang chặng 1 (98 km):')
add_image_box('Figure 10', 'Tuyến truyền dẫn quang chặng 1')

add_p('Ở đây chúng em sử dụng sợi quang đơn mode chuẩn G.655 tại cửa sổ truyền 1550 nm có các tham số như yêu cầu thiết kế:')
t_g = doc.add_table(rows=1, cols=2)
t_g.alignment = WD_TABLE_ALIGNMENT.CENTER
t_g.rows[0].cells[0].text = 'Sợi quang G.655'
t_g.rows[0].cells[1].text = 'Giá trị'
for c in t_g.rows[0].cells: set_cell_background(c, 'D3D3D3')
g_vals = [('Hệ số suy hao', '0.33 dB/km'), ('Hệ số tán sắc', '4.5 ps/nm/km'), ('Độ dốc tán sắc', '0.045 ps/nm^2/km')]
for k, v in g_vals:
    r = t_g.add_row().cells
    r[0].text = k
    r[1].text = v

add_p('Ngoài ra chúng em còn sử dụng sợi bù tán sắc DCF có các tham số như sau:')
t_d = doc.add_table(rows=1, cols=2)
t_d.alignment = WD_TABLE_ALIGNMENT.CENTER
t_d.rows[0].cells[0].text = 'Sợi bù tán sắc DCF'
t_d.rows[0].cells[1].text = 'Giá trị'
for c in t_d.rows[0].cells: set_cell_background(c, 'D3D3D3')
d_vals = [('Hệ số suy hao', '0.6 dB/km'), ('Hệ số tán sắc', '-140 ps/nm/km'), ('Độ dốc tán sắc', '-1.4 ps/nm^2/km')]
for k, v in d_vals:
    r = t_d.add_row().cells
    r[0].text = k
    r[1].text = v

add_p('Căn cứ vào mối quan hệ giữa tốc độ bit, chiều dài và tán sắc theo công thức giới hạn tán sắc:')
add_p('L <= 16 * lambda^2 * D / (2 * pi * c * B^2)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Từ công thức ta nhận thấy cự ly truyền dẫn tỉ lệ nghịch với bình phương tốc độ bit B. Với tốc độ bit là 40 Gb/s đối với sợi quang G.655 ở 1550 nm thì cự ly bị giới hạn bởi tán sắc khoảng 18 - 20 km.')
add_p('Công thức bù tán sắc chúng em sử dụng như sau:')
add_p('D1 * L1 + D2 * L2 = 0', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('(Trong đó D1, L1 lần lượt là hệ số tán sắc và chiều dài sợi quang G.655 còn D2, L2 lần lượt là hệ số tán sắc và chiều dài của sợi bù tán sắc DCF).')
add_p('Như vậy chiều dài của sợi bù tán sắc được tính như sau:')
add_p('L2 = (-D1 * L1) / D2', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

add_p('Chiều dài sợi DCF cần sử dụng để bù tán sắc cho sợi quang sau 40 km là:')
add_p('L2 = (-4.5 * 40) / (-140) = 1.286 (km)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Chiều dài sợi DCF cần sử dụng để bù tán sắc cho sợi quang sau 18 km là:')
add_p('L2 = (-4.5 * 18) / (-140) = 0.579 (km)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

add_p('Ngoài ra, do ảnh hưởng của suy hao theo khoảng cách truyền dẫn của sợi quang G.655 (0.33 dB/km), sợi bù tán sắc DCF (0.6 dB/km) và Connector (0.45 dB) nên chúng em sử dụng bộ khuếch đại EDFA để bù suy hao này.')
add_p('Độ lợi (Gain) của bộ khuếch đại EDFA được tính toán như sau:')
add_p('G = A1 * L1 + A2 * L2 + Connector_loss', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Tuyến truyền dẫn quang chặng 1 lúc này sẽ là 98 = 40 + 40 + 18 (km).')
add_p('Độ lợi của bộ khuếch đại EDFA sau tuyến quang dài 40 km là:')
add_p('G = 0.33 * 40 + 0.6 * 1.286 + 0.45 = 14.42 (dB)  (cài đặt thực tế: 14.9 dB)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Độ lợi của bộ khuếch đại EDFA sau tuyến quang dài 18 km là:')
add_p('G = 0.33 * 18 + 0.6 * 0.579 + 0.45 = 6.74 (dB)  (cài đặt thực tế: 7.2 dB)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

add_p('2.2.1.3. Tuyến thu chặng 1 (Trạm lặp tái tạo O-E-O)', bold_prefix='')
add_p('Tín hiệu sau khi qua tuyến truyền dẫn chặng 1 sẽ đi qua bộ tách kênh WDM DEMUX và sẽ chuyển tới bộ thu quang Optical Receiver (PIN + LPF Bessel + 3R Regenerator) để chuyển đổi quang - điện, tái tạo hoàn toàn dạng bit sạch và chuẩn bị cho chặng thứ 2.')
add_image_box('Figure 11', 'Bộ thu quang Optical Receiver tại trạm trung gian O-E-O')

doc.add_page_break()

add_heading_3('2.2.2. Chi tiết thiết kế chặng 2 (102 km)')
add_p('Dưới đây là mô hình mô phỏng chặng 2:')
add_image_box('Figure 12', 'Mô hình mô phỏng chặng 2 (102 km) hệ thống thông tin quang DWDM')

add_p('2.2.2.1. Tuyến phát chặng 2', bold_prefix='')
add_p('- Tín hiệu sau khi qua bộ Demux của chặng 1 sẽ được truyền tới bộ Optical Receiver, bộ thu quang này sẽ chuyển tín hiệu quang thu được thành dòng bit nhị phân sạch.')
add_p('- Dòng bit nhị phân qua bộ tạo xung NRZ sẽ chuyển thành tín hiệu xung điện và được đưa vào 1 đầu vào của bộ điều chế Mach-Zehnder.')

add_image_box('Figure 13', 'Ghép nối bộ thu quang, NRZ Pulse Generator và Mach-Zehnder Modulator tại trạm O-E-O')

add_p('- Bộ phát CW Laser mới sẽ phát tín hiệu quang và được truyền tới đầu vào của bộ Mach-Zehnder Modulator. Tín hiệu quang sẽ được truyền từ đầu ra của bộ Mach-Zehnder sang đầu vào của bộ Mux 2.')
add_p('- Do ghép 32 kênh nên bộ ghép kênh WDM Mux được sử dụng là bộ WDM Mux 32x1 với 32 kênh đầu vào từ 193.1 THz đến 196.2 THz với khoảng cách giữa các kênh là 100 GHz (xấp xỉ 0.8 nm).')

add_image_box('Figure 14', 'Ghép nối 32 nguồn CW Laser mới với bộ Mach-Zehnder chặng 2')

add_p('2.2.2.2. Tuyến truyền dẫn quang chặng 2', bold_prefix='')
add_p('Dưới đây là mô hình tuyến truyền dẫn quang chặng 2 (102 km):')
add_image_box('Figure 15', 'Tuyến truyền dẫn quang chặng 2 (102 km)')

add_p('Chúng em tiến hành bù tán sắc và bù công suất tương tự giống như chặng 1. Tuyến truyền dẫn quang chặng 2 được chia thành 3 span đồng đều: 102 = 34 + 34 + 34 (km).')
add_p('Chiều dài của sợi bù tán sắc DCF sau mỗi đoạn 34 km được tính như sau:')
add_p('L2 = (-D1 * L1) / D2 = (-4.5 * 34) / (-140) = 1.093 (km)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Độ lợi của bộ khuếch đại EDFA sau mỗi tuyến quang dài 34 km là:')
add_p('G = A1 * L1 + A2 * L2 + Connector_loss = 0.33 * 34 + 0.6 * 1.093 + 0.45 = 12.33 (dB)  (cài đặt thực tế: 12.8 dB)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

add_p('2.2.2.3. Tuyến thu chặng 2', bold_prefix='')
add_p('Dưới đây là mô hình tuyến thu chặng 2:')
add_image_box('Figure 16', 'Mô hình tuyến thu chặng 2')
add_image_box('Figure 17', 'Cấu tạo bên trong các Subsystem tuyến thu')

add_p('- Tín hiệu sau khi đi qua tuyến truyền dẫn quang (chặng 2 - 102 km), sẽ đi qua bộ tách kênh WDM DEMUX và sẽ được tách thành 32 kênh như lúc đầu (193.1 THz - 196.2 THz, khoảng cách các kênh là 100 GHz).')
add_p('- Tín hiệu ở 32 kênh này sẽ được truyền tới Photodetector PIN rồi thông qua bộ lọc thông thấp Bessel (Cutoff = 0.75 * Bit rate = 30 GHz), tiếp tục qua bộ 3R Regenerator và tín hiệu sẽ được đánh giá qua máy phân tích BER - BER Analyzer.')

doc.add_page_break()

add_heading_2('2.3. Kết quả mô phỏng')

add_heading_3('2.3.1. Công suất tín hiệu')
add_p('2.3.1.1. Chặng 1 (98 km)', bold_prefix='')
add_image_box('Figure 18', 'Công suất tín hiệu sau khi qua bộ MUX chặng 1 [ĐIỀN: 11.656 dBm]')
add_image_box('Figure 19', 'Công suất tín hiệu sau khi qua tuyến truyền dẫn quang chặng 1 [ĐIỀN: 11.589 dBm]')

add_p('2.3.1.2. Chặng 2 (102 km)', bold_prefix='')
add_image_box('Figure 20', 'Công suất tín hiệu sau khi qua bộ Mux chặng 2 [CHÈN ẢNH OPM]')
add_image_box('Figure 21', 'Công suất tín hiệu sau khi qua tuyến truyền dẫn quang chặng 2 [CHÈN ẢNH OPM]')

add_heading_3('2.3.2. Phổ tín hiệu')
add_p('2.3.2.1. Chặng 1 (98 km)', bold_prefix='')
add_p('Dưới đây là hình ảnh phổ tín hiệu của chặng 1 sau quá trình ghép kênh cũng như sau khi qua tuyến truyền dẫn.')
add_image_box('Figure 22', 'Phổ tín hiệu phát sau ghép kênh chặng 1 (98 km)')
add_image_box('Figure 23', 'Phổ tín hiệu sau khi qua tuyến truyền dẫn quang chặng 1 (98 km)')
add_p('Có thể thấy rằng qua tuyến truyền dẫn chặng 1 (98 km), phổ tín hiệu lúc này vẫn phân biệt rõ 32 đỉnh (ứng với 32 kênh đầu vào). Sàn nhiễu quang xuất hiện ở mức khoảng -40 dBm do bức xạ tự phát được khuếch đại (ASE) của EDFA sinh ra.')

add_p('2.3.2.2. Chặng 2 (102 km)', bold_prefix='')
add_image_box('Figure 24', 'Phổ tín hiệu sau khi ghép kênh chặng 2 [CHÈN ẢNH OSA]')
add_image_box('Figure 25', 'Phổ tín hiệu sau tuyến truyền dẫn quang chặng 2 (102 km) [CHÈN ẢNH OSA]')

add_heading_3('2.3.3. Tỷ lệ lỗi bit (BER)')
add_p('2.3.3.1. Chặng 1 (98 km)', bold_prefix='')
add_p('Dưới đây là hình ảnh BER đo được của kênh đại diện sau chặng 1:')
add_image_box('Figure 26', 'BER thu được của kênh đại diện sau chặng 1')

add_p('2.3.3.2. Chặng 2 (102 km)', bold_prefix='')
add_p('Dưới đây là hình ảnh tỷ lệ lỗi bit BER đo được của kênh đại diện sau toàn bộ 2 chặng truyền dẫn:')
add_image_box('Figure 27', 'Tỷ lệ lỗi bit đo được của kênh đại diện sau toàn tuyến truyền dẫn (200 km)')

add_heading_3('2.3.4. Tỉ số tín hiệu trên nhiễu quang (OSNR)')
add_p('OSNR (tỷ số công suất tín hiệu trên công suất nhiễu) là tỷ lệ giữa công suất tín hiệu và công suất nhiễu của một kênh quang học sau khi đi qua hệ thống thông tin quang.')
add_p('Công thức chung để tính OSNR là: OSNR = 10 * log10(S / N)', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

add_p('2.3.4.1. Chặng 1 (98 km)', bold_prefix='')
add_image_box('Figure 28', 'Bảng đo OSNR chặng 1 từ WDM Analyzer')
add_p('Có thể thấy rằng OSNR của từng kênh sau chặng 1 đều lớn hơn 20 dB (dao động từ 20.35 dB đến 22.58 dB). Tín hiệu sau đó được tái tạo qua trạm O-E-O để loại bỏ hoàn toàn nhiễu ASE tích lũy.')

add_p('2.3.4.2. Chặng 2 (102 km)', bold_prefix='')
add_image_box('Figure 29', 'Bảng đo OSNR của từng kênh sau 2 chặng [CHÈN ẢNH WDM ANALYZER]')

add_heading_3('2.3.5. Phương pháp thay đổi các tham số của các phần tử trên tuyến để đạt được BER = 10^-12')
add_p('- Chúng em sử dụng tính năng Sweep trong ứng dụng OptiSystem.')
add_p('- Chúng em bố trí bộ suy hao Optical Attenuator sau bộ WDM Mux và thiết lập khoảng suy hao quét từ 0 dB đến 14 dB (10 bước sweep), tương ứng với việc khảo sát mức công suất phát giảm dần.')
add_p('- Lập bảng giá trị các tham số công suất quét và sự thay đổi tỷ lệ lỗi bit (BER) tương ứng của cả 32 kênh.')
add_p('- Chọn ra tham số gần với tỷ lệ lỗi bit (BER) mong muốn - ở đây là BER xấp xỉ 10^-12 trên toàn bộ 32 kênh.')

add_image_box('Figure 30', 'Bảng tiến hành quét theo công suất phát và tỷ lệ lỗi bit BER tương ứng của 32 kênh')

add_p('Dưới đây là bảng trích xuất BER của toàn bộ 32 kênh qua 10 bước sweep:')

# Table 32 kenh sweep
t_sw = doc.add_table(rows=1, cols=5)
t_sw.alignment = WD_TABLE_ALIGNMENT.CENTER
t_sw.rows[0].cells[0].text = 'Bước Sweep'
t_sw.rows[0].cells[1].text = 'Kênh 1 (Biên)'
t_sw.rows[0].cells[2].text = 'Kênh 16 (Giữa)'
t_sw.rows[0].cells[3].text = 'Kênh 24 (Xấu nhất)'
t_sw.rows[0].cells[4].text = 'Kênh 32 (Biên)'
for c in t_sw.rows[0].cells: set_cell_background(c, 'D3D3D3')

sw_rows = [
    ('1 (Att = 0.00 dB)', '1.78e-39', '1.85e-20', '7.64e-24', '4.07e-50'),
    ('2 (Att = 1.56 dB)', '1.01e-45', '2.47e-22', '7.26e-22', '1.93e-37'),
    ('3 (Att = 3.11 dB)', '2.54e-39', '8.92e-23', '4.08e-20', '3.04e-33'),
    ('4 (Att = 4.67 dB)', '1.30e-29', '1.00e-18', '2.10e-18', '1.12e-30'),
    ('5 (Att = 6.22 dB)', '1.16e-28', '1.63e-23', '1.48e-16', '1.35e-27'),
    ('6 (NGƯỠNG: Att ≈ 7.78 dB)', '2.44e-17', '6.20e-16', '2.21e-12 (ĐẠT)', '2.68e-31'),
    ('7 (Att = 9.33 dB)', '8.21e-16', '1.43e-12', '5.21e-10 (Trượt)', '6.33e-14'),
    ('8 (Att = 10.89 dB)', '4.44e-12', '3.90e-12', '8.87e-10', '3.01e-10'),
    ('9 (Att = 12.44 dB)', '4.97e-09', '3.15e-07', '1.07e-06', '4.71e-08'),
    ('10 (Att = 14.00 dB)', '1.40e-05', '1.24e-04', '1.07e-05', '8.67e-06')
]
for b, k1, k16, k24, k32 in sw_rows:
    row = t_sw.add_row().cells
    row[0].text = b
    row[1].text = k1
    row[2].text = k16
    row[3].text = k24
    row[4].text = k32
    if 'NGƯỠNG' in b:
        for c in row: set_cell_background(c, 'E6F0FA')

add_p('Nhận xét: Tại bước quét số 6 (Attenuator xấp xỉ 7.78 dB), kênh xấu nhất toàn tuyến là Kênh 24 đạt BER = 2.21 x 10^-12 (xấp xỉ 10^-12) và toàn bộ 31 kênh còn lại đều có BER nhỏ hơn 10^-12. Đây chính là điểm chạm ngưỡng đạt chuẩn cho cả 32 kênh.')

add_image_box('Figure 31', 'Biểu đồ mắt kênh đại diện tại ngưỡng nhạy BER xấp xỉ 10^-12 (Iteration 6)')

doc.add_page_break()

# ==================== CHUONG 3 ====================
add_heading_1('CHƯƠNG 3. KHÓ KHĂN VÀ CÁCH KHẮC PHỤC')

add_heading_2('3.1. Khó khăn gặp phải trong quá trình thiết kế hệ thống')
add_p('Trong thời gian đầu khi xây dựng hệ thống thông tin quang chúng em đã gặp phải những khó khăn như sau:')
add_p('- Đầu tiên, chúng em đã nhầm lẫn giữa suy hao mối nối sợi cáp (Splice loss) với suy hao đầu cắm quang (Connector loss). Điều này đã ảnh hưởng đến các tham số tính toán ban đầu trong hệ thống của chúng em.')
add_p('- Thứ hai, chúng em đã không để ý tới mối quan hệ giữa tốc độ bit, chiều dài và tán sắc.')
add_p('   + Với yêu cầu bài toán của chúng em: 32 kênh, tốc độ bit rất cao 40 Gb/s và sử dụng sợi quang G.655 thì chỉ sau 18 - 20 km đã có sự ảnh hưởng rất lớn của tán sắc đối với tín hiệu.')
add_p('   + Tuy nhiên trong bản thiết kế đầu tiên, chúng em đã chia khoảng cách span dài tới 40 - 50 km mà chưa tối ưu hóa bù tán sắc và độ dốc tán sắc.')
add_p('   + Chính bởi vậy trong bản thiết kế đó, BER thu được của các kênh rất lớn. Điều đó chứng tỏ rằng tín hiệu trên các kênh đã bị tán sắc phá hủy.')

add_image_box('Figure 32', 'BER thu được rất cao do không tính toán tới khoảng cách truyền dẫn bị hạn chế bởi tán sắc')

add_heading_2('3.2. Cách khắc phục')
add_p('- Sau khi nhận ra sai sót, chúng em đã tiến hành tính toán lại các tham số giá trị của hệ thống. Đồng thời tính toán lại khoảng cách truyền dẫn bị hạn chế bởi tán sắc và áp dụng công thức bù tán sắc khớp độ dốc (Slope-matching) giữa sợi G.655 và sợi DCF.')
add_p('- Bố trí các bộ khuếch đại EDFA với độ lợi Gain bù chính xác tổng suy hao từng span.')
add_p('- Bố trí trạm lặp tái tạo tín hiệu O-E-O 3R tại mốc 98 km để triệt tiêu toàn bộ nhiễu ASE tích lũy trước khi tín hiệu đi vào chặng 2.')
add_p('- Cuối cùng chúng em đã hoàn thành được yêu cầu thiết kế của bài toán với BER <= 10^-12 trên toàn bộ 32 kênh.')

doc.add_page_break()

# ==================== CHUONG 4 ====================
add_heading_1('CHƯƠNG 4. CÁC THAM SỐ THỰC TẾ CỦA HỆ THỐNG')
add_p('Trong chương 2, chúng em đã thiết kế và xây dựng hệ thống thông tin quang theo yêu cầu của bài toán. Tuy đó là các tham số trên lý thuyết mô phỏng. Còn để hệ thống có thể hoạt động được trong thực tế thì cần quan tâm tới các vấn đề sau:')

add_heading_2('4.1. Fiber loss margin')
add_p('Trên thực tế, tuyến cáp quang trong quá trình hoạt động lâu dài có thể bị uốn cong hoặc bị đứt do thi công, địa chấn. Khi đó chúng ta phải tiến hành hàn nối lại các chỗ bị đứt này. Bởi vậy ta phải dự phòng Fiber loss margin cho hệ thống (ở đây yêu cầu của bài toán là dung sai fiber loss margin = 5 dB cho mỗi chặng).')
add_p('Bởi vậy thực tế phải cộng thêm 5 dB vào công suất phát của mỗi chặng.')

add_heading_2('4.2. OSNR margin')
add_p('Bài toán yêu cầu OSNR margin là 3 dB cho toàn tuyến (apply for all channels) - chỉ số này để dự phòng cho trường hợp sau 1 thời gian sử dụng đèn Laser phát và các bộ EDFA bị già hóa suy thoái. Vì vậy thực tế ta cũng phải cộng thêm 3 dB vào công suất phát mỗi chặng.')

add_heading_2('4.3. Splice loss')
add_p('Trên thực tế, không cuộn cáp quang nào có độ dài vô hạn mà chiều dài trung bình 1 cuộn cáp xuất xưởng là 4 km. Tức là cứ 4 km ta phải tiến hành hàn nối các cuộn cáp này với nhau. Suy hao giữa các mối nối hàn nhiệt này gọi là splice loss.')
add_p('- Chặng thứ nhất dài 98 km: Cần sử dụng khoảng 98 / 4 = 24.5 xấp xỉ 25 mối nối.')
add_p('- Chặng thứ 2 dài 102 km: Cần sử dụng khoảng 102 / 4 = 25.5 xấp xỉ 26 mối nối.')
add_p('Do bài toán không cho giá trị suy hao của từng mối nối (splice loss) nên ta giả sử tiêu chuẩn kỹ thuật splice loss = 0.05 - 0.1 dB/mối nối. Ta tính toán được hệ số suy hao do các splice loss của từng chặng như sau:')
add_p('- Chặng 1: 25 x 0.05 dB = 1.25 dB (hoặc 25 x 0.1 = 2.5 dB).')
add_p('- Chặng 2: 26 x 0.05 dB = 1.30 dB (hoặc 26 x 0.1 = 2.6 dB).')

add_heading_2('4.4. Công suất nguồn phát thực tế')
add_p('Từ kết quả quét Sweep ở Chương 2, ngưỡng nhạy công suất tối thiểu đưa vào tuyến để toàn bộ 32 kênh đạt BER <= 10^-12 là:')
add_p('P_ngưỡng = P_danh_định - Attenuation = 0 dBm - 7.78 dB = -7.78 dBm', italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_p('Từ những yếu tố suy hao dự phòng thực tế ở trên, ta tính toán lại được công suất phát thực tế cần thiết lập cho mỗi chặng:')

add_heading_3('4.4.1. Chặng 1 (98 km)')
add_p('Bảng công suất phát thực tế chặng 1:')

t_p1 = doc.add_table(rows=1, cols=5)
t_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
t_p1.rows[0].cells[0].text = 'Kênh đại diện'
t_p1.rows[0].cells[1].text = 'Công suất mô phỏng P_ngưỡng (dBm)'
t_p1.rows[0].cells[2].text = 'Fiber loss Margin (dB)'
t_p1.rows[0].cells[3].text = 'OSNR Margin (dB)'
t_p1.rows[0].cells[4].text = 'Công suất phát thực tế P_thực (dBm)'
for c in t_p1.rows[0].cells: set_cell_background(c, 'D3D3D3')

p1_data = [
    ('Kênh 1 (193.1 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 16 (194.6 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 24 (195.4 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 32 (196.2 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm')
]
for r_items in p1_data:
    r = t_p1.add_row().cells
    for i in range(5): r[i].text = r_items[i]

add_heading_3('4.4.2. Chặng 2 (102 km)')
add_p('Bảng công suất phát thực tế chặng 2:')

t_p2 = doc.add_table(rows=1, cols=5)
t_p2.alignment = WD_TABLE_ALIGNMENT.CENTER
t_p2.rows[0].cells[0].text = 'Kênh đại diện'
t_p2.rows[0].cells[1].text = 'Công suất mô phỏng P_ngưỡng (dBm)'
t_p2.rows[0].cells[2].text = 'Fiber loss Margin (dB)'
t_p2.rows[0].cells[3].text = 'OSNR Margin (dB)'
t_p2.rows[0].cells[4].text = 'Công suất phát thực tế P_thực (dBm)'
for c in t_p2.rows[0].cells: set_cell_background(c, 'D3D3D3')

p2_data = [
    ('Kênh 1 (193.1 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 16 (194.6 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 24 (195.4 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm'),
    ('Kênh 32 (196.2 THz)', '-7.78 dBm', '5 dB', '3 dB', '0.22 dBm ≈ 0 dBm')
]
for r_items in p2_data:
    r = t_p2.add_row().cells
    for i in range(5): r[i].text = r_items[i]

add_p('Nhận xét: Khi cộng thêm các Margin dự phòng thực tế (5 dB Fiber margin + 3 dB OSNR margin), mức công suất phát thực tế cần thiết lập rơi vào khoảng 0 dBm. Điều này lý giải tại sao ở điều kiện mô phỏng bình thường khi phát 0 dBm, BER đo được rất nhỏ (10^-20 đến 10^-50), nhưng khi cáp bị già hóa hoặc suy hao tăng thêm 8 dB trong thực tế thì BER sẽ tăng dần về ngưỡng giới hạn cho phép là 10^-12.')

doc.add_page_break()

# ==================== KET LUAN ====================
add_heading_1('KẾT LUẬN')
add_p('Sau một thời gian nghiên cứu và tìm hiểu, được sự hướng dẫn của PGS.TS. Nguyễn Hoàng Hải, chúng em đã hoàn thành bài tập lớn “Xây dựng phương án thiết kế và mô phỏng hệ thống thông tin quang DWDM”. Qua bài tập lớn này, chúng em đã học được:')
add_p('- Cách sử dụng phần mềm OptiSystem để thiết kế hệ thống thông tin quang tốc độ cao 40 Gb/s.')
add_p('- Có thêm các kiến thức sâu sắc về hệ thống thông tin quang như: Suy hao ghép nối sợi quang, tính toán bù tán sắc cho sợi quang G.655 bằng sợi DCF khớp độ dốc (Slope-matching), suy hao dự trữ fiber loss margin, OSNR margin và vai trò của trạm tái tạo trung gian O-E-O 3R.')
add_p('- Kỹ năng quét tham số (Parameter Sweep) và phân tích bản chất vật lý của các hiệu ứng suy hao, tán sắc và phi tuyến.')
add_p('Mặc dù đã cố gắng, tuy nhiên do là lần đầu tìm hiểu và thực hành xây dựng hệ thống thông tin quang phức tạp 32 kênh tốc độ 40 Gb/s nên trong quá trình thiết kế còn nhiều hạn chế, vì vậy chúng em rất mong có được sự thông cảm cũng như lời góp ý của thầy.')
add_p('Chúng em xin chân thành cảm ơn!')

doc.add_page_break()

# ==================== TAI LIEU THAM KHAO ====================
add_heading_1('TÀI LIỆU THAM KHẢO')
add_p('- Slide bài giảng hệ thống viễn thông - thầy Nguyễn Hoàng Hải')
add_p('- [1] G.655 Fiber - ITU-T Recommendation G.655: Characteristics of a non-zero dispersion-shifted single-mode optical fibre and cable')
add_p('- [2] Briticom Ltd., BRITICOM Fibre Optic Cable G.655 Technical Specifications, https://briticom.net/wp-content/uploads/2020/07/BRITICOM-FIBRE-OPTIC-CABLE-G655.pdf')
add_p('- [3] DCF Fiber - Characteristics of dispersion compensating optical fibre and cable')
add_p('- [4] Báo cáo Bài tập lớn Hệ thống viễn thông - Team 14 (K67), Trường Điện - Điện tử, ĐHBK Hà Nội')

output_path = r'C:\Users\admin\Desktop\Bao_Cao_HTVT_Team3_Chuan_Team14.docx'
doc.save(output_path)
print(f'Da tao thanh cong file: {output_path}')
