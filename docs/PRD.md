TÀI LIỆU ĐẶC TẢ SẢN PHẨM (PRD)
Web App quản lý cơ sở nuôi động vật hoang dã tại Việt Nam
PRD – Version 1.0
Responsive Web App + PWA
Offline-first
Đối tượng triển khai: Lập trình viên AI Antigravity.
Mục tiêu: Xây dựng ứng dụng quản lý cơ sở nuôi động vật hoang dã, dữ liệu loài, số lượng động vật, biến động, hồ sơ pháp lý và báo cáo nghiệp vụ tại Việt Nam. Ứng dụng hoạt động trên Windows, máy tính bảng và điện thoại, có khả năng làm việc ngoại tuyến và đồng bộ giữa nhiều thiết bị thông qua Google Drive.
I. NGUYÊN TẮC KIẾN TRÚC VÀ CÔNG NGHỆ
1. Kiến trúc tổng thể
WEB APP RESPONSIVE + PWA
Windows · Tablet · Smartphone
Tầng ứng dụng
React · TypeScript · Tailwind CSS
Service Worker · PWA
IndexedDB
Dexie.js
Dữ liệu nhẹ, hoạt động offline
Google Drive
Google Drive API v3
sync_data.json và hồ sơ nặng
Bộ máy đồng bộ và xử lý xung đột
ID · Version · Updated_at · Is_deleted
2. Công nghệ bắt buộc
Thành phần	Công nghệ
Giao diện	React + TypeScript
CSS	Tailwind CSS
PWA	Vite PWA / Workbox
Cơ sở dữ liệu	IndexedDB + Dexie.js
Đồng bộ	Google Drive API v3
Bản đồ	Leaflet + OpenStreetMap
Biểu đồ	Recharts
Excel	SheetJS (xlsx)
Xử lý PDF	PDF.js
Xử lý ảnh	Canvas API
Định dạng dữ liệu	JSON
Xác thực Drive	Google OAuth 2.0
Ràng buộc tuyệt đối:
•	Không backend riêng.
•	Không database server.
•	Không Firebase, Supabase hoặc dịch vụ lưu trữ tính phí.
•	Không yêu cầu kết nối Internet để sử dụng dữ liệu đã tải về.
•	Không lưu ảnh và PDF dung lượng lớn trong IndexedDB.
•	Không phụ thuộc Google Drive để mở ứng dụng hoặc xem dữ liệu đã đồng bộ về thiết bị.
3. Quy tắc lưu trữ
Loại dữ liệu	Nơi lưu
Thông tin cơ sở	IndexedDB
Danh mục loài	IndexedDB
Số lượng và biến động	IndexedDB
Hồ sơ vi phạm	IndexedDB
Cấu hình và bộ lọc	IndexedDB
Ảnh cơ sở, ảnh giấy tờ	Google Drive
PDF giấy phép, biên bản	Google Drive
File sync_data.json	Google Drive
File sao lưu thủ công	Thiết bị người dùng
Quy tắc xử lý tài liệu:
•	Tài liệu từ 1–5 trang: chuyển thành ảnh nén, chiều dài hoặc chiều rộng tối đa 2.000 px, giữ khả năng đọc chữ.
•	Tài liệu trên 5 trang: giữ nguyên PDF.
•	Không tự động xóa tài liệu gốc trước khi kiểm tra file đã lưu thành công.
•	Mỗi hồ sơ tài liệu có ID riêng, đường dẫn Drive, tên file, loại tài liệu và thời điểm cập nhật.
Lưu ý kiến trúc: Google Drive API không phải cơ chế đồng bộ cơ sở dữ liệu. Phải xây dựng riêng cơ chế kiểm soát phiên bản file, phát hiện cập nhật đồng thời và xử lý lỗi ghi. OAuth cần được cấu hình bằng thông tin ứng dụng Google Cloud; không được nhúng bí mật OAuth vào mã nguồn công khai.
II. CẤU TRÚC 8 PHÂN HỆ CHÍNH
Phân hệ 1. Tổng quan – Dashboard
Mục đích: Hiển thị tình hình quản lý cơ sở nuôi và động vật hoang dã.
Các nội dung:
1.	Tổng số cơ sở đang hoạt động.
2.	Cơ sở có mã và chưa có mã.
3.	Cơ sở ngừng hoạt động hoặc thu hồi mã.
4.	Tổng số loài đang nuôi.
5.	Tổng số cá thể động vật.
6.	Thống kê theo nhóm phân loại pháp lý.
7.	Thống kê cơ sở theo tỉnh/xã/phường và đơn vị quản lý.
8.	Biểu đồ tăng giảm số lượng động vật.
9.	Thống kê biến động nhập, xuất, chuyển giao.
10.	Thống kê vi phạm và tình trạng xử lý.
Yêu cầu:
•	Lọc theo thời gian, địa bàn, đơn vị quản lý và phân loại.
•	Biểu đồ tự cập nhật khi dữ liệu thay đổi.
•	Nhấn vào chỉ tiêu để mở danh sách dữ liệu tương ứng.
•	Cho phép tùy chỉnh bố cục dashboard.
Phân hệ 2. Quản lý cơ sở nuôi
2.1. Danh sách cơ sở
Hai chế độ hiển thị sử dụng chung dữ liệu và bộ lọc:
•	Bảng dữ liệu.
•	Bản đồ vị trí.
Aniwel - Application de suivi du bien-être animal | Juloa
Operasi Umum SehatSatli | SEHATSATLI
Antz Systems
13
2.2. Bộ lọc
Cho phép lọc kết hợp nhiều tiêu chí:
•	Tên cơ sở.
•	Chủ cơ sở.
•	Họ tên người quản lý.
•	Địa chỉ.
•	Xã/phường.
•	Đơn vị quản lý.
•	Mã cơ sở.
•	Trạng thái hoạt động.
•	Tình trạng mã.
•	Loài nuôi.
•	Phân loại pháp lý.
•	Số lượng động vật.
•	Tình trạng vi phạm.
2.3. Bảng dữ liệu
•	Chọn cột hiển thị.
•	Sắp xếp thứ tự cột.
•	Điều chỉnh độ rộng cột.
•	Tự gom nhóm các cột theo tầng tiêu đề.
•	Có 5 mẫu cấu hình cột được lưu.
•	Nhớ mẫu đang sử dụng.
•	Xóa trực tiếp trên giao diện bằng cơ chế xóa mềm.
2.4. Thông tin chi tiết cơ sở
Các nhóm thông tin:
Nhóm	Trường dữ liệu
Thông tin chung	Tên cơ sở, mã cơ sở, ngày cấp
Chủ sở hữu	Họ tên, địa chỉ, CCCD, mã số thuế
Người quản lý	Họ tên người quản lý
Địa chỉ	Thôn/tổ dân phố, xã/phường
Đơn vị quản lý	Đơn vị kiểm lâm phụ trách
Tọa độ	Latitude, Longitude
Pháp lý	Giấy phép, nguồn gốc, hồ sơ liên quan
Hoạt động	Trạng thái, tình trạng mã
Loài nuôi	Danh sách loài và số lượng
Vi phạm	Các quyết định xử phạt liên quan
Các thao tác:
•	Xem nhanh ảnh và hồ sơ trên Drive.
•	Thêm/sửa/xóa loài nuôi.
•	Lấy GPS hiện tại.
•	Xem vị trí trên bản đồ.
•	Dẫn đường bằng Google Maps.
•	Xem vệ tinh bằng Google Earth.
•	Xem lịch sử biến động và vi phạm.
2.5. Bản đồ
•	Leaflet + OpenStreetMap.
•	Hiển thị vị trí các cơ sở.
•	Marker phân biệt theo trạng thái cơ sở.
•	Lọc bản đồ bằng chính bộ lọc danh sách.
•	Nhấn marker mở thông tin cơ sở.
•	Google Maps: https://www.google.com/maps/dir/?api=1&destination=lat,lng
•	Google Earth: mở vị trí bằng URL tìm kiếm tọa độ tương ứng.
Phân hệ 3. Tồn kho và biến động
3.1. Cơ cấu số lượng
Mỗi loài tại mỗi cơ sở có 5 nhóm:
Nhóm	Phân loại
Bố mẹ	Đực
Bố mẹ	Cái
Khác	Đực
Khác	Cái
Khác	Chưa xác định
Tự động tính:
\[ Tổng = BM_{\text{đực}}+BM_{\text{cái}}+K_{\text{đực}}+K_{\text{cái}}+K_{\text{chưa xác định}} \]
Không cho nhập trực tiếp trường Tổng.
3.2. Giao dịch
Hai nhóm:
•	Giao dịch nội bộ: chuyển giữa các cơ sở trong hệ thống.
•	Giao dịch bên ngoài: nhập từ ngoài hệ thống, xuất ra ngoài hệ thống, các biến động khác.
Thông tin giao dịch:
•	Mã giao dịch.
•	Ngày giao dịch.
•	Cơ sở.
•	Loài.
•	Nhóm tuổi/giới tính theo cơ cấu tồn kho.
•	Số lượng.
•	Loại biến động.
•	Đối tượng liên quan.
•	Hồ sơ chứng minh.
•	Ghi chú.
3.3. Sổ biến động
•	Ghi nhận toàn bộ giao dịch.
•	Lọc theo cơ sở, loài, loại biến động, thời gian.
•	Biểu đồ nhập/xuất.
•	Đối chiếu tồn đầu kỳ, tăng, giảm, tồn cuối kỳ.
•	Không tự ý sửa tồn kho mà bỏ qua giao dịch liên quan.
Phân hệ 4. Danh mục loài
Mục tiêu: Chỉ quản lý những loài thực tế đang có trong hệ thống cơ sở nuôi.
Thông tin:
•	Tên loài chuẩn.
•	Tên khoa học.
•	Tên đồng nghĩa/tên khác.
•	Phân loại pháp lý Việt Nam.
•	Phụ lục CITES.
•	Nguồn văn bản pháp luật.
•	Ngày hiệu lực.
•	Trạng thái áp dụng.
Chức năng:
1.	Gợi ý loài từ danh mục pháp lý Việt Nam và CITES.
2.	Cảnh báo tên sai, tên trùng hoặc nghi ngờ đồng nghĩa.
3.	Rà soát loài không còn cơ sở nào nuôi.
4.	Không tự xóa loài đã có lịch sử giao dịch.
5.	Hỗ trợ văn bản pháp luật có hiệu lực trong tương lai.
6.	Chỉ cập nhật phân loại pháp lý sau khi người dùng xác nhận.
7.	Lưu lịch sử thay đổi phân loại.
Phân hệ 5. Báo cáo định kỳ
Phân hệ độc lập với dữ liệu lõi.
Chức năng:
•	Tạo mẫu báo cáo.
•	Nhập biểu mẫu Excel/Word/PDF.
•	Chọn trường dữ liệu để tự động lấy số liệu.
•	Tự tổng hợp số liệu theo kỳ báo cáo.
•	Cho phép sửa số liệu trước khi xuất.
•	Lưu cấu hình biểu mẫu.
•	Nhắc lịch nộp báo cáo.
•	Theo dõi tình trạng chuẩn bị và nộp báo cáo.
Không cho phép thay đổi dữ liệu gốc chỉ vì sửa số liệu trên báo cáo.
Phân hệ 6. Xuất/Nhập Excel 3 tầng
6.1. Nhập Excel
Hỗ trợ:
•	Đọc tiêu đề bảng nhiều tầng, tối đa 3 tầng.
•	Nhận diện ô gộp.
•	Nhận diện tên trường thông qua alias.
•	Đối chiếu dữ liệu với danh mục chuẩn.
•	Phân tích nhiều quyết định vi phạm trong một ô, phân tách bằng Alt+Enter.
•	Xem trước dữ liệu trước khi nhập.
Quy trình:
1.	Chọn file Excel.
2.	Nhận diện hàng tiêu đề.
3.	Đối chiếu trường dữ liệu.
4.	Kiểm tra dữ liệu thiếu, sai, trùng.
5.	Hiển thị danh sách lỗi.
6.	Người dùng xác nhận.
7.	Nhập dữ liệu vào IndexedDB.
Nguyên tắc: Nhập dữ liệu theo giao dịch toàn bộ hoặc không nhập; nếu lỗi nghiêm trọng thì rollback, không nhập một phần ngoài ý muốn.
6.2. Cập nhật cấu trúc dữ liệu
Khi phát hiện cột mới:
•	Đề xuất thêm trường vào field_registry.
•	Cho phép xác định kiểu dữ liệu.
•	Xác định nhóm thông tin.
•	Xác định tên cột và alias.
•	Người dùng xác nhận trước khi áp dụng.
Sau khi cập nhật, biểu mẫu Excel xuất ra phải tự cập nhật cấu trúc cột.
6.3. Biểu mẫu phụ trợ
•	Danh mục địa danh.
•	Danh mục đơn vị quản lý.
•	Hỗ trợ nhập/xuất và cập nhật danh mục.
Phân hệ 7. Rà soát dữ liệu và cấu hình dữ liệu lõi
7.1. Ba mức cảnh báo
Nghiêm trọng
Lỗi ảnh hưởng tính đúng đắn dữ liệu
Ví dụ: Trùng mã cơ sở, số lượng âm, giao dịch làm tồn kho âm.
Cảnh báo
Dữ liệu có dấu hiệu bất thường
Ví dụ: Thiếu tọa độ, trùng tên cơ sở, thiếu hồ sơ pháp lý.
Gợi ý
Đề xuất cải thiện dữ liệu
Ví dụ: Chuẩn hóa tên địa danh, bổ sung thông tin liên hệ.
Chức năng:
•	Nhóm cảnh báo theo mức độ.
•	Lọc theo cơ sở, loài, trường dữ liệu.
•	Mở trực tiếp hồ sơ cần sửa.
•	Bỏ qua từng cảnh báo.
•	Bỏ qua tất cả cảnh báo cùng nhóm.
•	Lưu lý do bỏ qua và trạng thái xử lý.
7.2. Field Registry
Là bộ cấu hình quản lý cấu trúc dữ liệu lõi.
Các thuộc tính:
{
  "field_id": "facility_name",
  "label": "Tên cơ sở",
  "data_type": "string",
  "aliases": ["Tên chủ cơ sở nuôi"],
  "options": [],
  "is_required": true,
  "is_locked": false,
  "old_names": []
}
Cho phép:
•	Sửa tên trường.
•	Sửa kiểu dữ liệu.
•	Sửa danh sách lựa chọn.
•	Thêm tên cột thay thế (alias).
•	Lưu tên cũ.
•	Khôi phục mặc định.
Kiểu dữ liệu chỉ tác động đến kiểm tra nhập liệu, lọc, gợi ý và cách hiển thị; không tự động phá hủy hoặc chuyển đổi dữ liệu gốc.
Bốn trường khóa danh sách lựa chọn:
1.	Trạng thái hoạt động.
2.	Tình trạng mã.
3.	Xử lý vi phạm.
4.	Chủ sở hữu là người quản lý.
Không cho người dùng tự ý sửa danh sách giá trị của bốn trường trên.
Phân hệ 8. Đồng bộ và sao lưu
8.1. Đồng bộ Google Drive
•	Tự đồng bộ khi thiết bị có Internet.
•	Đồng bộ thủ công.
•	Kiểm tra thay đổi trước khi tải lên.
•	Hỗ trợ đồng bộ nhiều thiết bị.
•	Không yêu cầu Internet khi xem/sửa dữ liệu cục bộ.
8.2. Cấu trúc dữ liệu đồng bộ
Mỗi bản ghi bắt buộc có:
Trường	Ý nghĩa
id	ID duy nhất toàn hệ thống
updated_at	Thời điểm cập nhật
version	Phiên bản bản ghi
is_deleted	Trạng thái xóa mềm
Không dùng STT làm ID.
8.3. Xử lý xung đột
Khi cùng một bản ghi được sửa ở nhiều thiết bị:
•	Không tự động ghi đè.
•	Hiển thị bản trên máy.
•	Hiển thị bản trên Drive.
•	So sánh từng trường.
•	Cho phép chọn bản máy.
•	Cho phép chọn bản Drive.
•	Cho phép gộp từng trường.
•	Lưu lại quyết định xử lý.
8.4. Sao lưu
•	Tải backup JSON.
•	Xuất Excel.
•	Khôi phục từ JSON.
•	Kiểm tra cấu trúc file trước khi khôi phục.
•	Sao lưu trước khi khôi phục.
•	Cảnh báo nếu dữ liệu khôi phục có nguy cơ ghi đè dữ liệu hiện tại.
III. QUY TẮC KIỂM TRA TRÙNG LẶP, LỖI VÀ THIẾU DỮ LIỆU
Đây là bảng quy tắc nghiệp vụ bắt buộc cho phân hệ 7.
1. Kiểm tra dữ liệu cơ sở nuôi
STT	Điều kiện kiểm tra	Mức độ	Xử lý đề xuất
1	Trùng mã cơ sở đang hoạt động	Nghiêm trọng	Yêu cầu kiểm tra
2	Trùng ID bản ghi	Nghiêm trọng	Không cho lưu
3	Tên cơ sở bị bỏ trống	Nghiêm trọng	Yêu cầu bổ sung
4	Số lượng động vật âm	Nghiêm trọng	Không cho lưu
5	Tọa độ vượt giới hạn hợp lệ	Nghiêm trọng	Yêu cầu sửa
6	Trùng mã cơ sở với hồ sơ đã ngừng hoạt động	Cảnh báo	Đối chiếu lịch sử
7	Trùng tên cơ sở và địa chỉ	Cảnh báo	Kiểm tra trùng
8	Thiếu họ tên chủ cơ sở	Cảnh báo	Bổ sung
9	Thiếu người quản lý	Cảnh báo	Bổ sung
10	Thiếu xã/phường	Cảnh báo	Bổ sung
11	Thiếu tọa độ GPS	Cảnh báo	Bổ sung
12	Thiếu hồ sơ pháp lý	Cảnh báo	Kiểm tra
13	Số điện thoại không đúng định dạng	Cảnh báo	Kiểm tra
14	Tên địa danh chưa chuẩn hóa	Gợi ý	Đề xuất chuẩn hóa
15	Thiếu ghi chú	Gợi ý	Có thể bổ sung
2. Kiểm tra danh mục loài
STT	Điều kiện kiểm tra	Mức độ	Xử lý đề xuất
1	Thiếu ID loài	Nghiêm trọng	Không cho lưu
2	Trùng mã định danh loài	Nghiêm trọng	Kiểm tra
3	Thiếu tên loài chuẩn	Nghiêm trọng	Bổ sung
4	Trùng tên khoa học nhưng khác ID	Cảnh báo	Kiểm tra đồng nghĩa
5	Tên khoa học sai định dạng	Cảnh báo	Kiểm tra
6	Phân loại pháp lý không phù hợp danh mục	Cảnh báo	Đối chiếu văn bản
7	Loài không còn cơ sở nào nuôi	Cảnh báo	Rà soát
8	Thiếu tên khoa học	Cảnh báo	Bổ sung
9	Thiếu thông tin CITES khi cần áp dụng	Cảnh báo	Kiểm tra
10	Tên thường gọi chưa chuẩn	Gợi ý	Chuẩn hóa
11	Có tên đồng nghĩa chưa khai báo	Gợi ý	Bổ sung alias
12	Có văn bản pháp luật mới chưa cập nhật	Gợi ý	Kiểm tra cập nhật
3. Kiểm tra tồn kho và biến động
STT	Điều kiện kiểm tra	Mức độ	Xử lý đề xuất
1	Giao dịch làm tồn kho âm	Nghiêm trọng	Không cho xác nhận
2	Tổng số lượng không bằng tổng 5 nhóm	Nghiêm trọng	Tính lại
3	Giao dịch thiếu cơ sở	Nghiêm trọng	Bổ sung
4	Giao dịch thiếu loài	Nghiêm trọng	Bổ sung
5	Giao dịch có số lượng âm hoặc bằng 0	Nghiêm trọng	Kiểm tra
6	Trùng ID giao dịch	Nghiêm trọng	Không cho lưu
7	Chuyển nội bộ thiếu cơ sở nhận	Cảnh báo	Bổ sung
8	Ngày giao dịch nằm ngoài kỳ báo cáo	Cảnh báo	Kiểm tra
9	Giao dịch thiếu chứng từ	Cảnh báo	Bổ sung
10	Số liệu tồn đầu kỳ không khớp kỳ trước	Cảnh báo	Đối chiếu
11	Biến động bất thường so với kỳ trước	Cảnh báo	Rà soát
12	Thiếu ghi chú giao dịch	Gợi ý	Bổ sung
4. Kiểm tra hồ sơ vi phạm
STT	Điều kiện kiểm tra	Mức độ	Xử lý đề xuất
1	Thiếu ID quyết định	Nghiêm trọng	Không cho lưu
2	Thiếu cơ sở liên quan	Nghiêm trọng	Bổ sung
3	Trùng ID quyết định	Nghiêm trọng	Kiểm tra
4	Thiếu số quyết định	Cảnh báo	Bổ sung
5	Trùng số quyết định và cơ quan ban hành	Cảnh báo	Đối chiếu
6	Ngày xử phạt trước ngày vi phạm	Cảnh báo	Kiểm tra
7	Chưa có trạng thái xử lý	Cảnh báo	Bổ sung
8	Thiếu file quyết định	Cảnh báo	Bổ sung
9	Một cơ sở có nhiều quyết định	Không phải lỗi	Cho phép
10	Thiếu ghi chú	Gợi ý	Bổ sung
5. Kiểm tra dữ liệu đồng bộ
STT	Điều kiện kiểm tra	Mức độ	Xử lý đề xuất
1	Bản ghi thiếu ID	Nghiêm trọng	Không đồng bộ
2	Bản ghi thiếu version	Nghiêm trọng	Kiểm tra
3	Xung đột phiên bản	Nghiêm trọng	Yêu cầu giải quyết
4	File JSON không đọc được	Nghiêm trọng	Không ghi đè
5	Thiếu updated_at	Cảnh báo	Bổ sung
6	Thiếu is_deleted	Cảnh báo	Chuẩn hóa
7	Tài liệu Drive không còn tồn tại	Cảnh báo	Thông báo
8	Thiết bị chưa đồng bộ lâu ngày	Cảnh báo	Nhắc đồng bộ
9	Có bản ghi đã xóa mềm	Thông tin	Đối chiếu
10	Dữ liệu chưa có thay đổi	Thông tin	Không cần đồng bộ
6. Quy tắc xử lý cảnh báo
•	Nghiêm trọng: Không cho phép bỏ qua những lỗi làm sai lệch dữ liệu hoặc phá vỡ tính toàn vẹn.
•	Cảnh báo: Cho phép bỏ qua có xác nhận và lưu lý do.
•	Gợi ý: Cho phép bỏ qua bình thường.
•	Bỏ qua tất cả: Chỉ áp dụng cho nhóm cảnh báo có cùng loại và cùng điều kiện.
•	Không xóa cảnh báo khỏi lịch sử chỉ vì người dùng đã bỏ qua.
•	Khi dữ liệu được sửa, hệ thống tự kiểm tra lại và đóng cảnh báo tương ứng.
IV. MÔ HÌNH DỮ LIỆU LÕI
Các bảng dữ liệu được tổ chức trong IndexedDB thông qua Dexie.js.
Bảng	Chức năng
facilities	Thông tin cơ sở nuôi
species	Danh mục loài
facility_species	Quan hệ cơ sở và loài
inventory	Tồn kho theo nhóm giới tính
transactions	Giao dịch và biến động
violations	Hồ sơ quyết định vi phạm
documents	Thông tin liên kết hồ sơ Drive
reports	Báo cáo định kỳ
report_templates	Mẫu báo cáo
field_registry	Cấu hình trường dữ liệu
audit_logs	Nhật ký thao tác
data_warnings	Cảnh báo dữ liệu
sync_metadata	Trạng thái đồng bộ
locations	Danh mục địa danh
management_units	Danh mục đơn vị quản lý
1. Quy tắc dữ liệu chung
Tất cả bảng nghiệp vụ có các trường:
{
  "id": "uuid",
  "created_at": "ISO-8601",
  "updated_at": "ISO-8601",
  "version": 1,
  "is_deleted": false
}
Riêng các bảng danh mục có thể bổ sung trạng thái hiệu lực và ngày hiệu lực.
2. Quan hệ dữ liệu

erDiagram
    FACILITIES ||--o{ FACILITY_SPECIES : manages
    SPECIES ||--o{ FACILITY_SPECIES : belongs_to
    FACILITY_SPECIES ||--|| INVENTORY : has
    FACILITY_SPECIES ||--o{ TRANSACTIONS : records
    FACILITIES ||--o{ VIOLATIONS : receives
    FACILITIES ||--o{ DOCUMENTS : owns
    FACILITIES ||--o{ AUDIT_LOGS : tracks
    FIELD_REGISTRY ||--o{ DATA_WARNINGS : validates
    REPORT_TEMPLATES ||--o{ REPORTS : generates
 
Lưu ý: Mỗi cơ sở có thể nuôi nhiều loài; mỗi loài có thể xuất hiện ở nhiều cơ sở. Một cơ sở có thể có nhiều quyết định xử phạt khác nhau.
V. QUY TẮC ĐỒNG BỘ GOOGLE DRIVE
Đây là phần kiến trúc có ảnh hưởng trực tiếp đến độ an toàn của toàn bộ ứng dụng.
1. Cấu trúc thư mục Drive
QUAN_LY_DONG_VAT_HOANG_DA
sync_data.json
FACILITIES
DOCUMENTS
PHOTOS
BACKUPS
2. Cơ chế đồng bộ
Quy trình:
1.	Kiểm tra Internet.
2.	Xác thực Google Drive.
3.	Kiểm tra file đồng bộ trên Drive.
4.	Đọc revision hiện tại.
5.	So sánh với phiên bản thiết bị.
6.	Phát hiện bản ghi thay đổi.
7.	Kiểm tra xung đột.
8.	Đồng bộ bản ghi không xung đột.
9.	Đưa xung đột vào danh sách chờ giải quyết.
10.	Xác nhận hoàn tất và cập nhật metadata.
3. Quy tắc quan trọng
•	Không dùng thời gian cập nhật đơn thuần để tự động ghi đè dữ liệu.
•	ID phải duy nhất toàn hệ thống, kể cả khi nhiều thiết bị tạo bản ghi offline.
•	Xóa phải là xóa mềm.
•	Không xóa bản ghi trên Drive chỉ vì một thiết bị chưa tải được dữ liệu.
•	Phải lưu bản sao trước khi ghi đè file đồng bộ.
•	Nếu phát hiện Drive thay đổi trong lúc đang tải lên, dừng ghi và kiểm tra lại.
•	Có cơ chế khóa ghi tạm thời và kiểm tra revision trước/sau thao tác. Không coi file sync_data.json là cơ chế khóa giao dịch nguyên tử.
•	Với thư mục dùng chung, phải kiểm tra quyền truy cập thực tế của tài khoản kết nối.
Giới hạn cần ghi rõ: PWA không đảm bảo tác vụ nền luôn chạy khi ứng dụng đã đóng. Vì vậy, tự đồng bộ phải được thực hiện khi mở ứng dụng, khi có mạng trở lại, khi người dùng quay lại ứng dụng và định kỳ trong lúc ứng dụng đang hoạt động. Không được cam kết đồng bộ tức thời khi thiết bị đang đóng trình duyệt.
VI. GIAO DIỆN VÀ TRẢI NGHIỆM NGƯỜI DÙNG
1. Thiết kế Responsive
Timbtrack
Windows
Sidebar, bảng dữ liệu nhiều cột, dashboard.
Flowlio
Tablet
Bảng co giãn, menu thu gọn, thao tác cảm ứng.
Jasa Pembuatan Aplikasi Android Malang — Custom & Siap Publish | Hexa Teknologi Kreasindo
Điện thoại
Thẻ thông tin, menu dưới, biểu mẫu tối ưu cảm ứng.
Eco App designs, themes, templates and downloadable graphic elements on Dribbble
Phong cách
Xanh rừng, nền sáng, dễ đọc, chuyên nghiệp.
2. Nguyên tắc thiết kế
•	Giao diện tiếng Việt.
•	Màu chủ đạo xanh lá rừng nhạt.
•	Có chế độ sáng/tối.
•	Menu điều hướng rõ ràng.
•	Không nhồi nhét thông tin trên màn hình nhỏ.
•	Bảng dữ liệu hỗ trợ cuộn ngang trên điện thoại.
•	Biểu mẫu chia thành từng nhóm.
•	Có tìm kiếm nhanh.
•	Có thông báo lưu thành công, lỗi, cảnh báo đồng bộ.
•	Có trạng thái Online/Offline.
•	Có hiển thị thời điểm đồng bộ gần nhất.
VII. AN TOÀN DỮ LIỆU VÀ KHẢ NĂNG PHỤC HỒI
1.	Tự động lưu thay đổi vào IndexedDB.
2.	Có cơ chế phục hồi dữ liệu khi ứng dụng gặp lỗi.
3.	Có xác nhận trước khi xóa.
4.	Xóa mềm, không xóa vĩnh viễn ngay.
5.	Có nhật ký thao tác quan trọng.
6.	Có backup JSON đầy đủ.
7.	Có backup Excel phục vụ trao đổi.
8.	Kiểm tra tính hợp lệ trước khi khôi phục.
9.	Có thể xuất dữ liệu để chuyển sang thiết bị khác.
10.	Không lưu access token Google dưới dạng văn bản thuần trong dữ liệu nghiệp vụ.
11.	Không tự động ghi đè dữ liệu khi phát hiện xung đột.
12.	Có thông báo khi dung lượng lưu trữ trên thiết bị gần đầy.
Nguyên tắc bảo mật: Google Drive dùng để lưu trữ và đồng bộ, không phải cơ chế mã hóa dữ liệu. Cần có phương án bảo vệ dữ liệu cá nhân và hồ sơ pháp lý, đặc biệt khi sử dụng thư mục Drive chia sẻ.
VIII. TIÊU CHÍ NGHIỆM THU SẢN PHẨM
Mã	Tiêu chí	Điều kiện đạt
AC01	Hoạt động offline	Đầy đủ chức năng nghiệp vụ cốt lõi
AC02	Responsive	Hiển thị tốt trên 3 nhóm thiết bị
AC03	PWA	Cài đặt được trên thiết bị hỗ trợ
AC04	Lưu dữ liệu	Lưu và đọc bằng IndexedDB
AC05	Đồng bộ Drive	Trao đổi dữ liệu nhiều thiết bị
AC06	Xung đột	Có lựa chọn bản máy, Drive, gộp trường
AC07	Quản lý cơ sở	Bảng và bản đồ dùng chung bộ lọc
AC08	Tồn kho	Tự tính tổng từ 5 nhóm
AC09	Biến động	Đối chiếu được tồn kho
AC10	Danh mục loài	Có tên khoa học và phân loại pháp lý
AC11	Báo cáo	Tự lấy dữ liệu và xuất báo cáo
AC12	Excel	Nhập được header 3 tầng
AC13	Rà soát	Phân loại đủ 3 mức cảnh báo
AC14	Field Registry	Cấu hình được trường dữ liệu
AC15	Sao lưu	Xuất và phục hồi JSON
AC16	Hồ sơ Drive	Mở được tài liệu liên kết
AC17	Xóa mềm	Có thể khôi phục bản ghi
AC18	Vi phạm	Một cơ sở có nhiều quyết định
IX. CÁC QUYẾT ĐỊNH KỸ THUẬT ANTIGRAVITY PHẢI TUÂN THỦ
1.	Xây dựng ứng dụng theo kiến trúc Offline-first, không xây dựng backend.
2.	Không đưa dữ liệu nặng vào IndexedDB.
3.	Không sử dụng dữ liệu mẫu giả làm dữ liệu thật.
4.	Không tự ý thay đổi cấu trúc dữ liệu lõi mà không cập nhật field_registry.
5.	Không tự ý xóa hoặc ghi đè dữ liệu khi đồng bộ.
6.	Các phân hệ sử dụng chung một nguồn dữ liệu.
7.	Các biểu đồ, báo cáo và thống kê phải lấy dữ liệu thực tế từ IndexedDB.
8.	Tất cả thao tác CRUD phải có kiểm tra hợp lệ.
9.	Tách biệt dữ liệu nghiệp vụ, cấu hình và dữ liệu báo cáo.
10.	Viết mã nguồn theo từng module, không xây dựng một file JavaScript khổng lồ.
11.	Có dữ liệu kiểm thử và hướng dẫn cài đặt PWA.
12.	Có khả năng nâng cấp ứng dụng mà không làm mất dữ liệu cũ.
X. CÁC ĐIỂM CẦN LƯU Ý TRƯỚC KHI LẬP TRÌNH
1. Văn bản pháp lý
Thông tư 85/2025/TT-BNNMT được ban hành ngày 31/12/2025 và có hiệu lực từ 01/01/2026. Đây là căn cứ phù hợp để xây dựng nguồn danh mục pháp lý ban đầu; cần lưu cả lịch sử và ngày hiệu lực của từng danh mục. 
Chính phủ+1
Nguồn chính thức: Cơ sở dữ liệu văn bản Chính phủ – Thông tư 85/2025/TT-BNNMT.
2. Google Drive
Cần triển khai cơ chế quản lý phiên bản và kiểm tra thay đổi đồng thời. Không nên giả định một thao tác cập nhật JSON có thể đảm bảo giao dịch nguyên tử giữa nhiều thiết bị. Tham khảo Google Drive API – files.update và Quản lý phiên bản file Drive.
3. Đồng bộ nhiều thiết bị
IndexedDB là kho dữ liệu riêng của từng trình duyệt/thiết bị. Không có chuyện dữ liệu tự chia sẻ giữa Windows và điện thoại nếu chưa đồng bộ qua Drive.
4. Chi phí
Không sử dụng backend trả phí không có nghĩa là Google Drive API có cam kết sử dụng vô hạn. Phải theo dõi quota, hạn mức API và dung lượng Drive.
XI. KẾ HOẠCH TẠO DỮ LIỆU MẪU
Giai đoạn tiếp theo
Khi bạn nhập Tiếp, tôi sẽ tạo một file JSON dữ liệu mẫu giả lập để Antigravity sử dụng kiểm thử.
Quy mô dữ liệu mẫu
10
Cơ sở nuôi
15
Loài động vật
20
Giao dịch biến động
5
Hồ sơ vi phạm
Các tình huống kiểm thử được cài đặt
•	Một cơ sở nuôi nhiều loài.
•	Nhiều cơ sở có cùng một loài.
•	Có cơ sở có mã và chưa có mã.
•	Có cơ sở ngừng hoạt động.
•	Có đầy đủ 5 nhóm tồn kho.
•	Có giao dịch nội bộ và bên ngoài.
•	Có cơ sở có nhiều quyết định xử phạt.
•	Có dữ liệu thiếu, trùng và bất thường để kiểm thử chức năng rà soát.
•	Có ID, version, updated_at, is_deleted.
Định dạng bàn giao: wildlife_management_sample.json, cấu trúc thống nhất với PRD, có thể nhập trực tiếp vào ứng dụng để kiểm thử.
Trạng thái: Hoàn thành tài liệu PRD phiên bản 1.0. Chưa tạo file JSON mẫu cho đến khi bạn xác nhận bằng cách nhập Tiếp.
Tiếp
Đã xử lý trong 2 giây
It seems like I can’t do more advanced data analysis right now. Please try again later.
Hiện tại tôi chưa thể gọi công cụ tạo file JSON nên chưa thể cung cấp file tải xuống.
Yêu cầu dữ liệu đã xác định:
•	10 cơ sở nuôi.
•	15 loài động vật.
•	20 giao dịch biến động.
•	5 hồ sơ vi phạm, trong đó có một cơ sở có 2 quyết định xử phạt.
•	Đầy đủ cấu trúc ID, version, updated_at, is_deleted.

