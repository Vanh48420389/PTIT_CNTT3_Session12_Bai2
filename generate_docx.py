import docx
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def add_heading(doc, text, level):
    heading = doc.add_heading(text, level=level)

def add_paragraph(doc, text, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    if bold:
        run.bold = True
    return p

doc = docx.Document()

# Title
title = doc.add_heading('Software Requirements Specification (SRS)', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle = doc.add_heading('Tài liệu Đặc tả Phần mềm - Tính năng eKYC (ABC Bank)', 1)
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Part 1
add_heading(doc, 'Phần 1: Introduction (Giới thiệu chung)', 2)
add_paragraph(doc, '1.1. Purpose (Mục đích tài liệu)', bold=True)
doc.add_paragraph('Tài liệu Đặc tả Yêu cầu Phần mềm (SRS) này được lập ra nhằm mục đích xác định rõ ràng và chi tiết các yêu cầu chức năng, phi chức năng, và luồng nghiệp vụ cho tính năng mở tài khoản ngân hàng thông qua định danh điện tử (eKYC) của ABC Bank. Tài liệu này sẽ làm cơ sở để bàn giao (Handover) cho đội ngũ Development phát triển hệ thống và đội ngũ QA tiến hành xây dựng kịch bản kiểm thử, đảm bảo dự án bám sát mục tiêu số hóa toàn diện quy trình mở thẻ (Zero manual operation).')

add_paragraph(doc, '1.2. Scope (Phạm vi hệ thống eKYC)', bold=True)
doc.add_paragraph('Hệ thống eKYC được tích hợp trên ứng dụng di động (Mobile App) của ABC Bank. Phạm vi của dự án bao gồm việc tự động hóa toàn bộ quy trình: từ lúc khách hàng cung cấp số điện thoại đăng ký, chụp ảnh giấy tờ tùy thân (CCCD), quét khuôn mặt xác thực thực thể sống, đến khi Core Banking tự động sinh số tài khoản và Hệ thống quản lý thẻ (CMS) phát hành thẻ phi vật lý thành công.')

add_paragraph(doc, '1.3. Definitions, Acronyms (Thuật ngữ và chữ viết tắt)', bold=True)
doc.add_paragraph('- eKYC (electronic Know Your Customer): Định danh khách hàng điện tử mà không cần gặp mặt trực tiếp.\n- OCR (Optical Character Recognition): Công nghệ nhận dạng ký tự quang học, dùng để trích xuất thông tin văn bản từ hình ảnh chụp CCCD.\n- Liveness Check: Kiểm tra thực thể sống, phát hiện các nỗ lực giả mạo bằng cách sử dụng hình ảnh 2D, 3D, mặt nạ hoặc video.\n- Face Matching: Công nghệ so khớp khuôn mặt giữa hình chụp selfie/video trực tiếp và ảnh trên giấy tờ tùy thân.\n- CIF (Customer Information File): Hồ sơ thông tin khách hàng lưu trên hệ thống Core Banking.\n- CMS (Card Management System): Hệ thống quản lý thẻ ngân hàng.\n- AML (Anti-Money Laundering): Hệ thống phòng chống rửa tiền.')

# Part 2
add_heading(doc, 'Phần 2: Overall Description (Mô tả tổng quan)', 2)
add_paragraph(doc, '2.1. Product Perspective (Góc nhìn sản phẩm)', bold=True)
doc.add_paragraph('Tính năng eKYC là một phân hệ mới được nhúng vào ứng dụng ABC Bank hiện tại. Nó đóng vai trò như một gateway tự động kiểm duyệt và thu thập thông tin người dùng mới trước khi tương tác với hệ thống Core Banking và CMS để mở tài khoản. Phân hệ này sẽ tích hợp với eKYC Engine (nội bộ hoặc qua Third-party Vendor) để xử lý AI (OCR, Face Matching) và với Notification Gateway để gửi thông báo SMS/Email.')

add_paragraph(doc, '2.2. User Classes and Characteristics (Đặc điểm người dùng)', bold=True)
doc.add_paragraph('- Khách hàng (Customer): Người từ 18 tuổi trở lên (hoặc 15 tuổi tùy chính sách), sở hữu điện thoại thông minh có camera (tối thiểu 5MP), kết nối internet, và có giấy tờ hợp lệ (CCCD/CCCD gắn chip). Có hiểu biết cơ bản về việc sử dụng ứng dụng di động.\n- Hệ thống (System Actor):\n  + eKYC Engine: Tự động trích xuất, đối chiếu, và đánh giá.\n  + Core Banking & CMS: Hệ thống nền tảng ngân hàng thực thi tự động việc mở tài khoản và thẻ theo thời gian thực.')

add_paragraph(doc, '2.3. Constraints (Các giới hạn về luật pháp, công nghệ)', bold=True)
doc.add_paragraph('- Luật pháp: Tuân thủ chặt chẽ các quy định của Ngân hàng Nhà nước Việt Nam về eKYC (thông tư số 16/2020/TT-NHNN) và các quy định về bảo vệ dữ liệu cá nhân (Nghị định 13/2023/NĐ-CP).\n- Công nghệ: Hệ thống OCR/Face Matching phụ thuộc vào chất lượng camera thiết bị của người dùng, môi trường ánh sáng, và khả năng mô hình AI đối chiếu với mẫu CCCD gắn chip hiện hành. Quá trình xử lý yêu cầu đường truyền internet ổn định để đảm bảo timeout < 3 phút.')

# Part 3
add_heading(doc, 'Phần 3: Specific Functional Requirements (Yêu cầu chức năng chi tiết)', 2)
add_paragraph(doc, '3.1. Module Đăng ký tài khoản (Account Registration)', bold=True)
doc.add_paragraph('- FR-REG-01: Hệ thống cho phép người dùng nhập Số điện thoại để bắt đầu đăng ký.\n- FR-REG-02: Hệ thống kiểm tra trùng lặp Số điện thoại với dữ liệu Core Banking (đảm bảo duy nhất).\n- FR-REG-03: Hệ thống gửi OTP qua SMS và yêu cầu người dùng nhập đúng để xác thực thiết bị.')

add_paragraph(doc, '3.2. Module Upload & Đọc CCCD (OCR - Document Capture)', bold=True)
doc.add_paragraph('- FR-OCR-01: Hệ thống cung cấp giao diện Camera tích hợp khung lưới hướng dẫn để người dùng chụp 2 mặt CCCD.\n- FR-OCR-02: Hệ thống cảnh báo tự động và yêu cầu chụp lại nếu ảnh bị chói, mờ, lẹm góc hoặc không phải là CCCD (Fake ID, photocopy).\n- FR-OCR-03: Hệ thống tự động trích xuất các thông tin văn bản: Số CCCD, Họ tên, Ngày sinh, Giới tính, Quê quán, Thường trú, Ngày cấp. Tỷ lệ chính xác yêu cầu đạt > 98%.')

add_paragraph(doc, '3.3. Module Xác thực khuôn mặt (Face Matching & Liveness Check)', bold=True)
doc.add_paragraph('- FR-FACE-01: Hệ thống yêu cầu và hướng dẫn người dùng thực hiện các cử động đầu/khuôn mặt hoặc quét 3D tĩnh để kiểm tra thực thể sống (Liveness check), chống giả mạo bằng mặt nạ, màn hình.\n- FR-FACE-02: Hệ thống tiến hành so khớp khuôn mặt (Face Matching) của người dùng hiện tại so với ảnh được trích xuất từ CCCD.\n- FR-FACE-03: Hệ thống chỉ chấp nhận (Pass) khi tỷ lệ so khớp đạt Threshold tối thiểu >= 85%. Dưới 85%, hệ thống auto-reject hồ sơ.')

add_paragraph(doc, '3.4. Module Kích hoạt tài khoản (Account Activation)', bold=True)
doc.add_paragraph('- FR-ACT-01: Hệ thống hiển thị form thông tin trích xuất cho khách hàng bổ sung (Email, Nghề nghiệp).\n- FR-ACT-02: Hệ thống tự động thực hiện quét danh sách AML/Blacklist nội bộ và quốc tế.\n- FR-ACT-03: Core Banking tự động khởi tạo mã khách hàng (CIF), Số tài khoản và CMS tự động phát hành thẻ phi vật lý ngay lập tức trên App nếu qua tất cả vòng kiểm duyệt.\n- FR-ACT-04: Khách hàng tiến hành thiết lập mã PIN/Password và sinh trắc học thiết bị để đăng nhập sau đó. Hệ thống gửi SMS/Email thông báo thành công.')

# Part 4
add_heading(doc, 'Phần 4: Non-Functional Requirements (Yêu cầu phi chức năng)', 2)
add_paragraph(doc, '4.1. Security (Bảo mật dữ liệu cá nhân)', bold=True)
doc.add_paragraph('- NFR-SEC-01: Mọi dữ liệu nhạy cảm (ảnh chụp giấy tờ, ảnh khuôn mặt, thông tin cá nhân) phải được mã hóa đầu cuối (End-to-End Encryption) khi truyền tải từ App về Server.\n- NFR-SEC-02: Tuyệt đối không lưu trữ bộ nhớ đệm (cache) ảnh CCCD và khuôn mặt trên bộ nhớ của thiết bị di động khách hàng.\n- NFR-SEC-03: Tuân thủ các tiêu chuẩn bảo mật ngân hàng như PCI-DSS và tiêu chuẩn an toàn thông tin của Ngân hàng Nhà nước.')

add_paragraph(doc, '4.2. Performance (Thời gian phản hồi API)', bold=True)
doc.add_paragraph('- NFR-PERF-01: Thời gian xử lý trích xuất OCR cho mỗi ảnh không vượt quá 3 giây.\n- NFR-PERF-02: Thời gian phản hồi cho bước Liveness Check và Face Matching không vượt quá 5 giây.\n- NFR-PERF-03: Tổng thời gian từ lúc bắt đầu (nhập số điện thoại) đến khi nhận được số tài khoản (hoàn thành) tối đa là 3 phút trong điều kiện mạng bình thường.')

add_paragraph(doc, '4.3. Availability (Tính sẵn sàng của hệ thống)', bold=True)
doc.add_paragraph('- NFR-AVAIL-01: Tính năng eKYC phải đảm bảo tính sẵn sàng cao, thời gian hoạt động uptime đạt tối thiểu 99.9% (hoạt động 24/7).')

# Part 5
add_heading(doc, 'Phần 5: Visual Diagram (Sơ đồ trực quan)', 2)
doc.add_paragraph('Dưới đây là Use Case Diagram mô tả luồng thao tác giữa Khách hàng (User) và Hệ thống (System) trong quy trình eKYC:')

try:
    doc.add_picture('diagram.png', width=Inches(6.0))
except Exception as e:
    doc.add_paragraph('(Sơ đồ chi tiết được đính kèm ở tệp diagram.png, không chèn được vào file docx do lỗi/chưa render xong)')

doc.save('SRS_eKYC_ABC_Bank.docx')
print("Saved SRS_eKYC_ABC_Bank.docx successfully!")
