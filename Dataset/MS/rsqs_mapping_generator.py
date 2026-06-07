"""
RSQS Mapping Generator — CellphoneS Audit Files
================================================
Script này đọc các file Audit_Store_MMYYYY từ folder đầu vào,
trích xuất nội dung từ sheet Trade Audit Plus và Mystery Shopper,
sau đó mapping vào 5 chiều RSQS và xuất ra file Excel.

Cách dùng:
    pip install openpyxl pandas
    python rsqs_mapping_generator.py

Cấu trúc thư mục:
    - Đặt tất cả file Audit_Store_*.xlsx vào cùng folder với script này
    - Output: RSQS_Mapping_Output.xlsx (tạo ra trong cùng folder)

Người dùng cần điền dữ liệu mapping vào DATA dictionary bên dưới.
Script này tạo ra cấu trúc Excel chuẩn — AI khác sẽ điền nội dung.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIG — chỉnh sửa nếu cần
# ============================================================
OUTPUT_FILE = "RSQS_Mapping_Output.xlsx"

RSQS_DIMENSIONS = [
    "Phương Tiện Hữu Hình (Physical Aspects)",
    "Độ Tin Cậy (Reliability)",
    "Tương Tác Cá Nhân (Personal Interaction)",
    "Giải Quyết Vấn Đề (Problem Solving)",
    "Chính Sách (Policy)",
]

DIMENSION_COLORS = {
    "Phương Tiện Hữu Hình (Physical Aspects)": "D9E1F2",   # xanh nhạt
    "Độ Tin Cậy (Reliability)":                 "E2EFDA",   # xanh lá nhạt
    "Tương Tác Cá Nhân (Personal Interaction)": "FFF2CC",   # vàng nhạt
    "Giải Quyết Vấn Đề (Problem Solving)":      "FCE4D6",   # cam nhạt
    "Chính Sách (Policy)":                      "F2CEEF",   # tím nhạt
}

SOURCE_COLORS = {
    "Trade Audit Plus": "DEEAF1",
    "Mystery":          "E9F7EF",
}

# ============================================================
# DATA — Điền mapping của từng tháng vào đây
# Cấu trúc: {
#   "Tháng XX/YYYY": {
#       "plus_sheet": "tên sheet Trade Audit Plus trong file",
#       "mystery_sheet": "tên sheet Mystery trong file",
#       "dimensions": {
#           "Phương Tiện Hữu Hình (Physical Aspects)": [
#               {"stt": 1, "noi_dung": "Trích nguyên văn...", "nguon": "Mystery"},
#               ...
#           ],
#           "Độ Tin Cậy (Reliability)": [...],
#           ...
#       }
#   }
# }
# ============================================================

DATA = {   'Tháng 01/2026': {   'dimensions': {   'Chính Sách (Policy)': [   {   'nguon': 'Mystery',
                                                                          'noi_dung': 'S-Business — registration channel, required documents, voucher 200k, cashback 1%, discount tiers (CTKM1)',
                                                                          'stt': 1},
                                                                      {   'nguon': 'Mystery',
                                                                          'noi_dung': 'New customer accessory discount — 15% max 200-500k, code via website, 7-day validity, eligible categories '
                                                                                      '(CTKM2)',
                                                                          'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Thay đổi phân hạng khách hàng Smember từ tháng 1/2026', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'iPhone installment 0% policy — CTTC & credit card terms (CTKM6)', 'stt': 4},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Đăng ký thành công nhận voucher mua hàng trị giá 10% tối đa 200k', 'stt': 5},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Nhận voucher hoàn tiền đến 1% dựa trên tích lũy mua hàng hàng năm', 'stt': 6}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhấn mạnh việc bắt buộc phải sử dụng Viettel trong thời gian cam kết',
                                                                                          'stt': 1},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nếu không đáp ứng việc tham gia gói cước đủ 12 tháng hoặc sử dụng sim Viettel thì máy sẽ bị '
                                                                                                      'lock và không sử dụng được',
                                                                                          'stt': 2},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Sau khi hoàn tất nghĩa vụ đóng tiền gói cước 12 tháng thì máy sẽ được sử dụng tất cả các nhà '
                                                                                                      'mạng khác',
                                                                                          'stt': 3},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Hướng dẫn khách kiểm tra: Cài đặt → Cài đặt chung → Giới thiệu → Khóa mạng , Nếu hiển thị trạng '
                                                                                                      'thái "Không giới hạn Sim" > máy đã được mở khóa',
                                                                                          'stt': 4},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Khẳng định việc sim lock không sử dụng được cho sản phẩm này Nếu khách có nhu cầu mở khóa sớm, '
                                                                                                      'có thể đóng toàn bộ số tiền gói cước trong 12 tháng → khi đóng tiền thành công thì máy sẽ được '
                                                                                                      'mở khóa mạng trong vòng 72h',
                                                                                          'stt': 5},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhân viên có tư vấn đầy đủ về giá trị gói cước, các nội dung đi kèm (bao nhiêu GB data/ ngày, '
                                                                                                      'cuộc gọi,..)',
                                                                                          'stt': 6},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhân viên có tư vấn rõ lại về các điểm mạnh, điểm yếu, giá cả của sản phẩm hay không',
                                                                                          'stt': 7},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Nhân viên có xin sđt kết bạn zalo để tư vấn thêm hay không', 'stt': 8}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [   {'nguon': 'Mystery', 'noi_dung': 'Nhân viên tư vấn KHBM có đeo bảng tên/dây đeo', 'stt': 1},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 2},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 3},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 4},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 5}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Nhân viên tư vấn KHBM có đeo bảng tên/dây đeo', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 5},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động dắt xe và chào hỏi tại cửa', 'stt': 6},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 7},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 8},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Nhân viên có giới thiệu chương trình S-Business / chương trình ưu đãi dành riêng cho doanh '
                                                                                                           'nghiệp hay không',
                                                                                               'stt': 9},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Nhân viên tiếp cận KHBM có chủ động tư vấn / nhờ hỗ trợ tư vấn chính sách S-Business hay '
                                                                                                           'không',
                                                                                               'stt': 10},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Requests phone/Zalo when customer signals exit intent (TV1.5 / TV2.5)',
                                                                                               'stt': 11}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chính sách trả góp 0% iPhone', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Trade-in upgrade — valuation, subsidy up to 3M, 3-day window, 3% code', 'stt': 4},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Ưu đãi khách hàng Apple mới', 'stt': 5},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Thông tin iPhone 16e khóa mạng (SIM Viettel, cam kết 12 tháng)', 'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng', 'stt': 7},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Nhân viên có chủ động hướng dẫn khách hàng cách đăng ký hay không', 'stt': 8},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Giấy phép kinh doanh', 'stt': 9},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Giấy ủy quyền (nếu là chủ doanh nghiệp thì không cần)', 'stt': 10},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Máy hòa mạng sim Viettel, (Lock) không sử dụng được các sim nhà mạng khác', 'stt': 11},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'Để có ưu đãi tốt nhất thì anh/ chị cần cam kết sử dụng gói cước của Viettel trong 12 tháng',
                                                                               'stt': 12}]},
                         'mystery_sheet': 'Mystery_CpS T1',
                         'plus_sheet': 'CPS 0126_TRADE AUDIT+'},
    'Tháng 02/2026': {   'dimensions': {   'Chính Sách (Policy)': [   {   'nguon': 'Mystery',
                                                                          'noi_dung': 'S-Business — registration, documents, voucher 200k, cashback 1%, discount tiers (CTKM1)',
                                                                          'stt': 1},
                                                                      {   'nguon': 'Mystery',
                                                                          'noi_dung': 'New customer accessory discount — 10% max 500k, code via website, 7-day validity, eligible categories (CTKM2)',
                                                                          'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Đăng ký thành công nhận voucher mua hàng trị giá 10% tối đa 200k', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Nhận voucher hoàn tiền đến 1% dựa trên tích lũy mua hàng hàng năm', 'stt': 4}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhấn mạnh việc bắt buộc phải sử dụng Viettel trong thời gian cam kết',
                                                                                          'stt': 1},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nếu không đáp ứng việc tham gia gói cước đủ 12 tháng hoặc sử dụng sim Viettel thì máy sẽ bị '
                                                                                                      'lock và không sử dụng được',
                                                                                          'stt': 2},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Sau khi hoàn tất nghĩa vụ đóng tiền gói cước 12 tháng thì máy sẽ được sử dụng tất cả các nhà '
                                                                                                      'mạng khác',
                                                                                          'stt': 3},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Hướng dẫn khách kiểm tra: Cài đặt → Cài đặt chung → Giới thiệu → Khóa mạng , Nếu hiển thị trạng '
                                                                                                      'thái "Không giới hạn Sim" > máy đã được mở khóa',
                                                                                          'stt': 4},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Khẳng định việc sim lock không sử dụng được cho sản phẩm này Nếu khách có nhu cầu mở khóa sớm, '
                                                                                                      'có thể đóng toàn bộ số tiền gói cước trong 12 tháng → khi đóng tiền thành công thì máy sẽ được '
                                                                                                      'mở khóa mạng trong vòng 72h',
                                                                                          'stt': 5},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhân viên có tư vấn đầy đủ về giá trị gói cước, các nội dung đi kèm (bao nhiêu GB data/ ngày, '
                                                                                                      'cuộc gọi,..)',
                                                                                          'stt': 6},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Nhân viên có tư vấn rõ lại về các điểm mạnh, điểm yếu, giá cả của sản phẩm hay không',
                                                                                          'stt': 7},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Nhân viên có xin sđt kết bạn zalo để tư vấn thêm hay không', 'stt': 8}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [   {'nguon': 'Mystery', 'noi_dung': 'Nhân viên tư vấn KHBM có đeo bảng tên/dây đeo', 'stt': 1},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 2},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 3},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 4},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 5}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Nhân viên tư vấn KHBM có đeo bảng tên/dây đeo', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 5},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động dắt xe và chào hỏi tại cửa', 'stt': 6},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 7},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 8},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Nhân viên có giới thiệu chương trình S-Business / chương trình ưu đãi dành riêng cho doanh '
                                                                                                           'nghiệp hay không',
                                                                                               'stt': 9},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Nhân viên tiếp cận KHBM có chủ động tư vấn / nhờ hỗ trợ tư vấn chính sách S-Business hay '
                                                                                                           'không',
                                                                                               'stt': 10},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': 'Requests phone/Zalo when customer signals exit intent [copied from Jan]',
                                                                                               'stt': 11}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các giai đoạn và nội dung chiến dịch Tết', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quy định đặt hàng Flash Sale online', 'stt': 4},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các mức giảm giá Mua nhiều giảm sâu', 'stt': 5},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Cơ chế săn voucher Lì xì trên website', 'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chính sách quà tặng kèm khi mua hàng', 'stt': 7},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Nhân viên có chủ động hướng dẫn khách hàng cách đăng ký hay không', 'stt': 8},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Giấy phép kinh doanh', 'stt': 9},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Giấy ủy quyền (nếu là chủ doanh nghiệp thì không cần)', 'stt': 10},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Máy hòa mạng sim Viettel, (Lock) không sử dụng được các sim nhà mạng khác', 'stt': 11},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'Để có ưu đãi tốt nhất thì anh/ chị cần cam kết sử dụng gói cước của Viettel trong 12 tháng',
                                                                               'stt': 12}]},
                         'mystery_sheet': 'Mystery_CpS T2',
                         'plus_sheet': 'CPS 0226_TRADE AUDIT+'},
    'Tháng 03/2026': {   'dimensions': {   'Chính Sách (Policy)': [   {   'nguon': 'Mystery',
                                                                          'noi_dung': 'S-Business — registration, documents, voucher 200k, cashback 1%, discount tiers (CTKM1)',
                                                                          'stt': 1},
                                                                      {   'nguon': 'Mystery',
                                                                          'noi_dung': 'New customer accessory discount — 10% max 500k, eligible categories, code, 7-day validity (CTKM2)',
                                                                          'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Ưu đãi khách hàng Apple mới', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Thay đổi phân hạng khách hàng Smember từ tháng 1/2026', 'stt': 4},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Chính sách Mua hôm nay Thu cũ ngày mai', 'stt': 5},
                                                                      {   'nguon': 'Mystery',
                                                                          'noi_dung': 'S-Business benefits communicated to customer — voucher, cashback, discount validity, stacking rules '
                                                                                      '(TV1.3-TV1.4)',
                                                                          'stt': 6}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {   'nguon': 'Mystery',
                                                                                          'noi_dung': 'Explains 12-month commitment consequence when pushed back — device lock risk (TV2.2)',
                                                                                          'stt': 1},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Hướng dẫn khách kiểm tra tình trạng khóa mạng trong Cài đặt', 'stt': 2},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Giải thích phương án mở khóa sớm và đính chính các hiểu lầm', 'stt': 3},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Tiếp cận lại và nỗ lực giữ chân khách hàng khi họ do dự', 'stt': 4}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [{'nguon': 'Mystery', 'noi_dung': 'Vệ sinh cửa hàng — Không để đồ đạc bừa bãi trên bàn tư vấn', 'stt': 1}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Nhân viên đeo thẻ tên/dây đeo trong quá trình tiếp khách', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động dắt xe và chào hỏi tại cửa', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động giới thiệu S-Business mà không đợi khách hỏi', 'stt': 5},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Requests phone/Zalo when customer signals exit intent (TV1.5)', 'stt': 6}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Installment target/actual for store (VH4)', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng', 'stt': 4},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'S-Business — registration, documents, voucher, cashback, discount tiers (CTKM1)',
                                                                               'stt': 5},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'New customer accessory discount — 10% max 500k, code mechanism, 7-day validity, 10 eligible categories '
                                                                                           '(CTKM2)',
                                                                               'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Ưu đãi khách hàng Apple mới', 'stt': 7},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'Trade-in upgrade — valuation, subsidy up to 3M, buy-first-trade-later 3-day window, 3% code (CTKM4)',
                                                                               'stt': 8},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'Smember loyalty policy changes — tier reset Jan 2026, discount structure changes, ranking calculation '
                                                                                           'period (CTKM5)',
                                                                               'stt': 9},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Thông tin iPhone 16e khóa mạng (SIM Viettel, cam kết 12 tháng)', 'stt': 10},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': 'Buy-today-trade-tomorrow — eligible products (iPhone/iPad/Apple Watch/MacBook/Laptop), 3-day window, promo '
                                                                                           'preservation (CTKM7)',
                                                                               'stt': 11},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các chương trình khuyến mãi Samsung S26', 'stt': 12},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Thông tin S-Business được tư vấn đầy đủ cho khách', 'stt': 13}]},
                         'mystery_sheet': 'Mystery_CpS T3',
                         'plus_sheet': 'CPS 0326_TRADE AUDIT+'},
    'Tháng 10/2025': {   'dimensions': {   'Chính Sách (Policy)': [   {'nguon': 'Mystery', 'noi_dung': 'Điều kiện tham gia S-Student, quy trình đăng ký và hồ sơ', 'stt': 1},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Chương trình Thu cũ đổi mới — định giá và trợ giá', 'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Kịch bản tư vấn Laptop HSSV', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Xử lý từ chối về giá so với FPT đối với Laptop HSSV', 'stt': 4}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {'nguon': 'Mystery', 'noi_dung': 'Xử lý khi khách so sánh giá với Hoàng Hà Mobile', 'stt': 1},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Xử lý khi khách hàng còn do dự, băn khoăn', 'stt': 2},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Làm rõ chính sách mua trước thu cũ sau trong vòng 3 ngày', 'stt': 3},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Gọi điện/nhắn tin Zalo follow-up sau khi khách rời đi', 'stt': 4}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [{'nguon': 'Mystery', 'noi_dung': 'Vệ sinh cửa hàng — Không để đồ đạc bừa bãi trên bàn tư vấn', 'stt': 1}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Chủ động dắt xe và chào hỏi tại cửa', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Tiếp cận lại khi khách hàng so sánh giá đối thủ', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Xin số điện thoại/Zalo khi khách hàng ra về mà chưa mua', 'stt': 5}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chính sách trả góp 0% iPhone', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các ưu đãi khuyến mãi iPhone mới', 'stt': 4},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các ưu đãi khuyến mãi Laptop B2S', 'stt': 5},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Voucher mua hàng', 'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Kiến thức khuyến mãi iPhone tư vấn cho khách hàng', 'stt': 7}]},
                         'mystery_sheet': 'Mystery_CpS T10',
                         'plus_sheet': 'CPS 1025_TRADE AUDIT+'},
    'Tháng 11/2025': {   'dimensions': {   'Chính Sách (Policy)': [   {'nguon': 'Mystery', 'noi_dung': 'Chương trình S-Business — đăng ký, hồ sơ và quyền lợi', 'stt': 1},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Ưu đãi khách hàng Apple mới', 'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Chương trình Thu cũ đổi mới — định giá và trợ giá', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Kịch bản tư vấn Laptop HSSV', 'stt': 4},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Xử lý từ chối về giá so với FPT đối với Laptop HSSV', 'stt': 5}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {'nguon': 'Mystery', 'noi_dung': 'Xử lý khi khách so sánh giá với Hoàng Hà Mobile', 'stt': 1},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Xử lý khi khách hàng còn do dự, băn khoăn', 'stt': 2},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Làm rõ chính sách mua trước thu cũ sau trong vòng 3 ngày', 'stt': 3},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'Gọi điện/nhắn tin Zalo follow-up sau khi khách rời đi', 'stt': 4}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [{'nguon': 'Mystery', 'noi_dung': 'Vệ sinh cửa hàng — Không để đồ đạc bừa bãi trên bàn tư vấn', 'stt': 1}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Chủ động dắt xe và chào hỏi tại cửa', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Tiếp cận lại khi khách hàng so sánh giá đối thủ', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Xin số điện thoại/Zalo khi khách hàng ra về mà chưa mua', 'stt': 5}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chính sách trả góp 0% iPhone', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các ưu đãi khuyến mãi iPhone mới', 'stt': 4},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Voucher mua hàng', 'stt': 5},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Thông tin iPhone 16e khóa mạng (SIM Viettel, cam kết 12 tháng)', 'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Kiến thức khuyến mãi iPhone tư vấn cho khách hàng', 'stt': 7}]},
                         'mystery_sheet': 'Mystery_CpS T11',
                         'plus_sheet': 'CPS 1125_TRADE AUDIT+'},
    'Tháng 12/2025': {   'dimensions': {   'Chính Sách (Policy)': [   {'nguon': 'Mystery', 'noi_dung': 'Chương trình S-Business — đăng ký, hồ sơ và quyền lợi', 'stt': 1},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Ưu đãi khách hàng Apple mới', 'stt': 2},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Chương trình Thu cũ đổi mới — định giá và trợ giá', 'stt': 3},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng', 'stt': 4},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Kịch bản tư vấn Laptop HSSV', 'stt': 5},
                                                                      {'nguon': 'Mystery', 'noi_dung': 'Xử lý từ chối về giá so với FPT đối với Laptop HSSV', 'stt': 6}],
                                           'Giải Quyết Vấn Đề (Problem Solving)': [   {   'nguon': 'Mystery',
                                                                                          'noi_dung': '4.1. Tư vấn về chương trình trả góp 0%: không phụ phí kỳ hạn đến 12 tháng (Hoàng Hà có thu thêm '
                                                                                                      'phí chuyển đổi => tổng giá sẽ cao hơn giá mua tại CpS) 4.2. Nếu khách hàng chỉ lăn tăn về giá '
                                                                                                      'và không cần trả góp --> BH xin số DT và check có được dùng chương trình snull 300k không 4.3. '
                                                                                                      'Tư vấn bán máy cũ lên đời máy mới sẽ được trợ giá lên đời 4.4. Nhân viên chủ động tư vấn sẽ xin '
                                                                                                      'thêm hỗ trợ từ quản lý',
                                                                                          'stt': 1},
                                                                                      {'nguon': 'Mystery', 'noi_dung': 'nan', 'stt': 2},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': '5.1. Hỏi khách hàng còn lăn tăn điều gì 5.2 Xin ý kiến quản lý/ quản lý chủ động có mặt để xử '
                                                                                                      'lý chiến giá cùng nhân viên',
                                                                                          'stt': 3},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': '6. Áp dụng ưu đãi trợ giá lên đời tại thời điểm mua máy hoặc có thể thu cũ sau 3 ngày từ khi '
                                                                                                      'mua máy mới',
                                                                                          'stt': 4},
                                                                                      {   'nguon': 'Mystery',
                                                                                          'noi_dung': '7.1.Xin số điện thoại khi khách không chốt đơn 7.2.Sau khi về nhân viên có gọi điện/ chat qua '
                                                                                                      'zalo để tư vấn tiếp',
                                                                                          'stt': 5}],
                                           'Phương Tiện Hữu Hình (Physical Aspects)': [   {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 1},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 2},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 3},
                                                                                          {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 4}],
                                           'Tương Tác Cá Nhân (Personal Interaction)': [   {'nguon': 'Mystery', 'noi_dung': 'Tiếp đón chủ động dắt xe, mời vào', 'stt': 1},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Nhân viên mở cửa, chủ động hỏi nhu cầu khách', 'stt': 2},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Cửa hàng vệ sinh sạch sẽ', 'stt': 3},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lí có mặt tại sàn hay không', 'stt': 4},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào', 'stt': 5},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'Quản lý hiện diện và chủ động hỗ trợ trên sàn', 'stt': 6},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': '4.1. Tư vấn về chương trình trả góp 0%: không phụ phí kỳ hạn đến 12 tháng (Hoàng Hà có thu '
                                                                                                           'thêm phí chuyển đổi => tổng giá sẽ cao hơn giá mua tại CpS) 4.2. Nếu khách hàng chỉ lăn '
                                                                                                           'tăn về giá và không cần trả góp --> BH xin số DT và check có được dùng chương trình snull '
                                                                                                           '300k không 4.3. Tư vấn bán máy cũ lên đời máy mới sẽ được trợ giá lên đời 4.4. Nhân viên '
                                                                                                           'chủ động tư vấn sẽ xin thêm hỗ trợ từ quản lý',
                                                                                               'stt': 7},
                                                                                           {'nguon': 'Mystery', 'noi_dung': 'nan', 'stt': 8},
                                                                                           {   'nguon': 'Mystery',
                                                                                               'noi_dung': '7.1.Xin số điện thoại khi khách không chốt đơn 7.2.Sau khi về nhân viên có gọi điện/ chat '
                                                                                                           'qua zalo để tư vấn tiếp',
                                                                                               'stt': 9}],
                                           'Độ Tin Cậy (Reliability)': [   {'nguon': 'Mystery', 'noi_dung': 'Kiến thức về danh mục sản phẩm trọng tâm — SPTT', 'stt': 1},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)', 'stt': 2},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chính sách trả góp 0% iPhone', 'stt': 3},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Các ưu đãi khuyến mãi iPhone mới', 'stt': 4},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Voucher mua hàng', 'stt': 5},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Thông tin iPhone 16e khóa mạng (SIM Viettel, cam kết 12 tháng)', 'stt': 6},
                                                                           {'nguon': 'Mystery', 'noi_dung': 'Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng', 'stt': 7},
                                                                           {   'nguon': 'Mystery',
                                                                               'noi_dung': '1. Ưu đãi thanh toán qua ngân hàng 2. Ưu đãi trả góp 0% 3. Thu cũ lên đời trợ giá lên đến 3 triệu 4. Khách '
                                                                                           'hàng mới giảm 300k',
                                                                               'stt': 8}]},
                         'mystery_sheet': 'Mystery_CpS T12',
                         'plus_sheet': 'CPS 1225_TRADE AUDIT+'}}


# ============================================================
# STYLES
# ============================================================
def make_border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def header_font():
    return Font(name="Arial", bold=True, size=10, color="FFFFFF")

def body_font(bold=False):
    return Font(name="Arial", bold=bold, size=9)

def center_align(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left_align(wrap=True):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

DARK_HEADER  = PatternFill("solid", fgColor="1F3864")   # dark navy
DIM_HEADER   = PatternFill("solid", fgColor="2E75B6")   # mid blue
SUMMARY_FILL = PatternFill("solid", fgColor="D6DCE4")   # grey


# ============================================================
# SHEET BUILDER
# ============================================================
def build_month_sheet(ws, month_label, month_data):
    border = make_border()

    # ---- Column widths ----
    ws.column_dimensions["A"].width = 6    # STT
    ws.column_dimensions["B"].width = 28   # Chiều RSQS
    ws.column_dimensions["C"].width = 75   # Nội dung kiểm tra
    ws.column_dimensions["D"].width = 18   # Nguồn
    ws.column_dimensions["E"].width = 12   # Số items

    row = 1

    # ---- Title ----
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value=f"MAPPING RSQS — {month_label}")
    c.font = Font(name="Arial", bold=True, size=13, color="FFFFFF")
    c.fill = DARK_HEADER
    c.alignment = center_align()
    row += 1

    # ---- Source info ----
    ws.merge_cells(f"A{row}:E{row}")
    src = (f"Trade Audit Plus: {month_data['plus_sheet']}  |  "
           f"Mystery Shopper: {month_data['mystery_sheet']}")
    c = ws.cell(row=row, column=1, value=src)
    c.font = Font(name="Arial", italic=True, size=9, color="FFFFFF")
    c.fill = DIM_HEADER
    c.alignment = center_align()
    row += 1

    row += 1  # spacer

    # ---- Column headers ----
    headers = ["STT", "Chiều RSQS (Dabholkar et al., 1996)",
               "Nội dung kiểm tra (trích nguyên văn)", "Nguồn", "Số items"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = header_font()
        c.fill = DARK_HEADER
        c.alignment = center_align(wrap=True)
        c.border = border
    ws.row_dimensions[row].height = 28
    row += 1

    # ---- Data rows ----
    summary = {}

    for dim in RSQS_DIMENSIONS:
        items = month_data["dimensions"].get(dim, [])
        summary[dim] = len(items)
        dim_color = PatternFill("solid", fgColor=DIMENSION_COLORS[dim])

        if not items:
            # still show empty row so dimension is visible
            items = [{"stt": "—", "noi_dung": "(Chưa có dữ liệu)", "nguon": ""}]

        start_row = row
        for item in items:
            ws.cell(row=row, column=1, value=item["stt"]).border = border
            ws.cell(row=row, column=1).font = body_font()
            ws.cell(row=row, column=1).alignment = center_align()
            ws.cell(row=row, column=1).fill = dim_color

            ws.cell(row=row, column=2, value="").border = border
            ws.cell(row=row, column=2).fill = dim_color

            noi_dung_cell = ws.cell(row=row, column=3, value=item["noi_dung"])
            noi_dung_cell.font = body_font()
            noi_dung_cell.alignment = left_align(wrap=True)
            noi_dung_cell.border = border
            noi_dung_cell.fill = PatternFill(
                "solid",
                fgColor=SOURCE_COLORS.get(item.get("nguon", ""), "FFFFFF")
            )

            nguon_cell = ws.cell(row=row, column=4, value=item.get("nguon", ""))
            nguon_cell.font = body_font()
            nguon_cell.alignment = center_align(wrap=True)
            nguon_cell.border = border
            nguon_cell.fill = dim_color

            ws.cell(row=row, column=5, value="").border = border
            ws.cell(row=row, column=5).fill = dim_color

            ws.row_dimensions[row].height = 42
            row += 1

        end_row = row - 1

        # Merge column B (dimension label) and E (item count) across all rows
        if end_row >= start_row:
            if end_row > start_row:
                ws.merge_cells(f"B{start_row}:B{end_row}")
                ws.merge_cells(f"E{start_row}:E{end_row}")

            dim_cell = ws.cell(row=start_row, column=2, value=dim)
            dim_cell.font = body_font(bold=True)
            dim_cell.alignment = center_align(wrap=True)
            dim_cell.border = border
            dim_cell.fill = dim_color

            count_val = summary[dim] if summary[dim] > 0 else "—"
            count_cell = ws.cell(row=start_row, column=5, value=count_val)
            count_cell.font = body_font(bold=True)
            count_cell.alignment = center_align()
            count_cell.border = border
            count_cell.fill = dim_color

    row += 1  # spacer

    # ---- Summary block ----
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value="TỔNG KẾT")
    c.font = header_font()
    c.fill = DARK_HEADER
    c.alignment = center_align()
    c.border = border
    ws.row_dimensions[row].height = 20
    row += 1

    sum_headers = ["", "Chiều RSQS", "Số items từ Trade Audit Plus",
                   "Số items từ Mystery", "Tổng"]
    for col, h in enumerate(sum_headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = Font(name="Arial", bold=True, size=9, color="FFFFFF")
        c.fill = DIM_HEADER
        c.alignment = center_align(wrap=True)
        c.border = border
    ws.row_dimensions[row].height = 22
    row += 1

    grand_total = 0
    for i, dim in enumerate(RSQS_DIMENSIONS, 1):
        items = month_data["dimensions"].get(dim, [])
        plus_count = sum(1 for x in items if x.get("nguon") == "Trade Audit Plus")
        mys_count  = sum(1 for x in items if x.get("nguon") == "Mystery")
        total = len(items)
        grand_total += total

        dim_color = PatternFill("solid", fgColor=DIMENSION_COLORS[dim])
        vals = [i, dim, plus_count or "—", mys_count or "—", total or "—"]
        for col, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=col, value=v)
            c.font = body_font()
            c.alignment = center_align()
            c.border = border
            c.fill = dim_color if col in (1, 2) else PatternFill("solid", fgColor="F2F2F2")
        ws.row_dimensions[row].height = 18
        row += 1

    # Grand total row
    vals = ["", "TỔNG CỘNG", "", "", grand_total]
    for col, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=col, value=v)
        c.font = Font(name="Arial", bold=True, size=10)
        c.alignment = center_align()
        c.border = border
        c.fill = SUMMARY_FILL
    ws.row_dimensions[row].height = 20


# ============================================================
# OVERVIEW SHEET
# ============================================================
def build_overview_sheet(ws, all_data):
    border = make_border()
    ws.column_dimensions["A"].width = 18
    for col_letter in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[col_letter].width = 16

    row = 1
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1,
                value="TỔNG HỢP MAPPING RSQS — CellphoneS (T10/2025 – T03/2026)")
    c.font = Font(name="Arial", bold=True, size=13, color="FFFFFF")
    c.fill = DARK_HEADER
    c.alignment = center_align()
    ws.row_dimensions[row].height = 28
    row += 2

    months = list(all_data.keys())
    # headers
    headers = ["Chiều RSQS"] + months + ["Tổng"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font = header_font()
        c.fill = DARK_HEADER
        c.alignment = center_align(wrap=True)
        c.border = border
    ws.row_dimensions[row].height = 30
    row += 1

    dim_totals = {d: 0 for d in RSQS_DIMENSIONS}
    month_totals = {m: 0 for m in months}

    for dim in RSQS_DIMENSIONS:
        dim_color = PatternFill("solid", fgColor=DIMENSION_COLORS[dim])
        row_vals = [dim]
        row_total = 0
        for m in months:
            cnt = len(all_data[m]["dimensions"].get(dim, []))
            row_vals.append(cnt if cnt > 0 else "—")
            row_total += cnt
            dim_totals[dim] += cnt
            month_totals[m] += cnt
        row_vals.append(row_total)

        for col, v in enumerate(row_vals, 1):
            c = ws.cell(row=row, column=col, value=v)
            c.font = body_font(bold=(col == 1))
            c.alignment = center_align(wrap=(col == 1))
            c.border = border
            c.fill = dim_color if col == 1 else PatternFill("solid", fgColor="F9F9F9")
        ws.row_dimensions[row].height = 22
        row += 1

    # Total row
    total_row = ["TỔNG CỘNG"] + [month_totals[m] for m in months] + [sum(month_totals.values())]
    for col, v in enumerate(total_row, 1):
        c = ws.cell(row=row, column=col, value=v)
        c.font = Font(name="Arial", bold=True, size=10)
        c.alignment = center_align()
        c.border = border
        c.fill = SUMMARY_FILL
    ws.row_dimensions[row].height = 22


# ============================================================
# MAIN
# ============================================================
def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # remove default sheet

    # Overview sheet first
    ws_overview = wb.create_sheet("Tổng hợp")
    build_overview_sheet(ws_overview, DATA)

    # One sheet per month
    for month_label, month_data in DATA.items():
        short_name = month_label.replace("Tháng ", "T").replace("/", "-")
        ws = wb.create_sheet(short_name)
        build_month_sheet(ws, month_label, month_data)

    wb.save(OUTPUT_FILE)
    print(f"Done. File saved: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
