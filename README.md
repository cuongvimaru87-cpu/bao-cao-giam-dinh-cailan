# bao-cao-giam-dinh-cailan

Skill Antigravity quy chuẩn **quy trình tự động 5 bước lập chuỗi Báo cáo Giám định hàng hải APEX INSPECT tại Cảng Cái Lân** (khách hàng: Công ty Cổ phần Cảng Quảng Ninh).

## Tổng quan quy trình
- **Kỳ báo cáo:** Tối đa 2–3 kỳ mớn tàu biển (`BC 01` Mớn đầu, `BC 02` Mớn giữa, `BC Kết thúc` Mớn cuối — không có số liệu sà lan).
- **Nhóm Telegram liên quan:**
  - Nhóm Dữ liệu chứng từ (`APEX_CẢNG CÁI LÂN_DỮ LIỆU`): `-5287219430`
  - Nhóm Kết quả nội bộ (`APEX_CẢNG CÁI LÂN_KẾT QUẢ`): `-5521925422`
  - Nhóm Hiện trường tổng (`APEX INSPECT`): `-5293806245`
- **Đầu ra tự động:**
  1. File báo cáo `.docx` và `.pdf` chuẩn form APEX INSPECT (`Báo cáo_<NN>_<TÊN_TÀU>.pdf`).
  2. File PDF ảnh hồ sơ (`Ảnh_Hồ_Sơ_<Ten_Tau>.pdf`) & 1 link Google Drive tổng video 6 điểm mớn nước.
  3. Email Draft / Reply All trên Outlook (`survey@apexinspect.com.vn`, chỉ lưu Draft, không tự gửi).
  4. Chuẩn bị hàng đợi gửi nhóm Zalo **`Báo cáo CẢNG CÁI LÂN - APEX`** và thư mục `/tmp/apex_survey_cailan/` chờ Giám đốc duyệt `OK` hoặc `/gui` qua Telegram.

## Cấu trúc thư mục
```text
bao-cao-giam-dinh-cailan/
├── SKILL.md                        # Tài liệu hướng dẫn & quy chuẩn skill Antigravity
├── README.md                       # Giới thiệu và hướng dẫn cài đặt
├── .gitignore
├── resources/
│   └── template_apex_bc.docx       # Biểu mẫu Word chuẩn APEX INSPECT
└── scripts/
    ├── cailan_state.py             # Quản lý trạng thái tàu & số thứ tự báo cáo
    ├── extract_attachments.py      # Trích xuất dữ liệu đính kèm & OCR ảnh (macOS Vision)
    ├── generate_cailan_report.py   # Xuất báo cáo .docx, .pdf và summary text
    ├── telegram_send_cailan.py     # Tải media hiện trường, gửi Telegram & tạo Outlook Draft
    ├── outlook_draft_cailan.py     # Wrapper tạo bản nháp Outlook cho tuyến Cái Lân
    ├── zalo_stage_cailan.py        # Chuẩn bị staging Finder & trạng thái chờ duyệt Zalo
    └── launch_zalo_chrome.sh       # Khởi chạy Chrome profile Zalo Web với CDP port 9222
```

## Cài đặt vào Antigravity

Cài đặt ở mức **global** (áp dụng cho mọi workspace):
```bash
git clone https://github.com/cuongvimaru87-cpu/bao-cao-giam-dinh-cailan.git ~/.gemini/config/skills/bao-cao-giam-dinh-cailan
```

Hoặc cài đặt ở mức **workspace**:
```bash
git clone https://github.com/cuongvimaru87-cpu/bao-cao-giam-dinh-cailan.git .agents/skills/bao-cao-giam-dinh-cailan
```

*(Lưu ý: Các script thực thi có sử dụng thêm các module core dùng chung nội bộ tại `/Users/macbook/Antigravity/APEX/scripts/` và không chứa bất kỳ token hay thông tin xác thực nào trong kho lưu trữ này).*
