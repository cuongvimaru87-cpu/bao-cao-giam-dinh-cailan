---
name: bao-cao-giam-dinh-cailan
description: >-
  Quy trình tự động 5 bước lập chuỗi Báo cáo Giám định hàng hải APEX INSPECT tại CẢNG CÁI LÂN
  (nhóm dữ liệu -5287219430 -> kết quả -5521925422; nhóm hiện trường tổng APEX INSPECT -5293806245;
  thư mục Finder /tmp/apex_survey_cailan/). Tối đa 2-3 kỳ mớn tàu (Mớn đầu BC 01, Mớn giữa BC 02,
  Mớn cuối Kết thúc — KHÔNG có số liệu sà lan), toàn bộ dùng Text Trường hợp 1 + tự động tải
  toàn bộ ảnh & video 6 điểm mớn nước từ -5293806245, xuất .docx + .pdf, lưu Outlook Draft /
  SentItems Reply All trên survey@apexinspect.com.vn và chuẩn bị Zalo Web (Báo cáo CẢNG CÁI LÂN - APEX)
  + Finder — TUYỆT ĐỐI KHÔNG TỰ GỬI. Watcher (-5287219430) chỉ kích hoạt khi có ĐỦ cả text mới + ảnh.
---

# Quy Trình Chuẩn 5 Bước Báo Cáo Giám Định Cảng Cái Lân (APEX INSPECT)

## 0. THÔNG SỐ ĐỊNH DANH HỆ THỐNG & NGHIỆP VỤ TUYẾN CẢNG CÁI LÂN

### A. Thông số cố định
- `CAILAN_ROOT`: `/Users/macbook/Library/CloudStorage/GoogleDrive-cuong.vimaru87@gmail.com/Drive của tôi/2027/CẢNG CÁI LÂN`
- `SCRIPTS_DIR`: `$CAILAN_ROOT/scripts` (dùng chung core module tại `/Users/macbook/Antigravity/APEX/scripts/`)
- `STATE_DIR`: `$CAILAN_ROOT/state` (`vessels_state.json`, `processed_batches.json`, `pending_text.json`, `pending_media.json`)
- `REPORTS_DIR`: `$CAILAN_ROOT/reports/<VESSEL_SLUG>/`
- **Nhóm Hiện trường tổng (Dùng chung cho cả 2 Skill):** `APEX INSPECT` (`Chat ID: -5293806245`) — nơi giám định viên gửi nhật ký text, ảnh biên bản/chứng từ, ảnh tàu, ảnh đo tỷ trọng và video 6 điểm mớn nước (được watcher dùng chung ghi nhận vào `/Users/macbook/Antigravity/APEX/state/apex_inspect_messages.json`).
- **Nhóm Telegram Dữ liệu chứng từ:** `APEX_CẢNG CÁI LÂN_DỮ LIỆU` (`Chat ID: -5287219430`)
- **Nhóm Telegram Kết quả nội bộ:** `APEX_CẢNG CÁI LÂN_KẾT QUẢ` (`Chat ID: -5521925422`)
- **Thư mục tạm & gửi khách (Finder):** `/tmp/apex_survey_cailan/` *(cô lập hoàn toàn khỏi `/tmp/apex_survey_reports/` của Cyberlogs)*
- **Profile Zalo Web (Apex Inspect):** `/Users/MacBook/Library/Application Support/ZaloApexProfile` (URL `https://chat.zalo.me`)
- **Nhóm Zalo Đích:** **`Báo cáo CẢNG CÁI LÂN - APEX`** *(tài khoản đăng nhập: **`Apex Inspect`**, thành viên giữ **Key chủ nhóm / Trưởng nhóm**: **`Cương Bùi`** hoặc **`Apex Inspect`**; **TUYỆT ĐỐI KHÔNG tự gửi ngay** — chỉ gửi trọn bộ sau khi Giám đốc duyệt `OK` hoặc `/gui` qua Telegram)*.
- **Tên khách hàng dòng `Kính gửi:`:** **`Công ty Cổ phần Cảng Quảng Ninh`**
- **Tên cảng mặc định:** **`Cảng Cái Lân`**
- **Tài khoản gửi Email (Microsoft Outlook macOS):** **`survey@apexinspect.com.vn`** (font **Aptos, cỡ chữ 12**, giữ nguyên chữ ký HTML mặc định **`APEX INSPECT`** + logo ở cuối thư; **chỉ lưu Draft, tuyệt đối không gửi**).
- **Cô lập `offset` Telegram:** Mọi phân luồng tin nhắn (`-5430868043`, `-5490798894`, `-5287219430`, `-5293806245`) chạy qua duy nhất `/Users/macbook/Antigravity/APEX/scripts/telegram_auto_watcher.py`. Không tự chạy script gọi `getUpdates` riêng lẻ làm mất `offset` chưa đọc của nhóm Cyberlogs hoặc các nhóm khác.

### B. Điều kiện kích hoạt quy trình (Trigger Condition — Trước khi bắt đầu Bước 1)
1. **Tầng 1 — Đủ cả Dạng text mới + Hình ảnh chứng từ trong nhóm Dữ liệu (`-5287219430`):**
   - Watcher Telegram (`-5287219430`) **chỉ** nhận diện đủ gói dữ liệu chứng từ khi có **đồng thời CẢ dạng text mới (hoặc caption mô tả) VÀ hình ảnh chứng từ**.
   - Nếu mới chỉ gửi text (chưa có ảnh), lưu tạm vào `state/pending_text.json`; nếu mới chỉ gửi ảnh (chưa có text), tải tạm vào `incoming/staged_<ts>/` + `state/pending_media.json` (TTL **2 giờ / `7200s`**) để ghép đủ bộ ngay khi mảnh còn lại được gửi lên.
   - Tin nhắn trò chuyện thông thường (ví dụ `"ok"`, `"cảm ơn"`, `"oke sếp"`, `"đã nhận"`...) bị bỏ qua hoàn toàn, không kích hoạt báo cáo.

2. **Tầng 2 — Quy tắc kiểm tra "Đủ Dữ Liệu Hai Đầu" trước khi bắt đầu Bước 1 (Áp dụng cho MỌI kỳ báo cáo tuyến Cái Lân):**
   - **Chỉ bắt đầu kích hoạt quy trình lập báo cáo và xuất kết quả** khi dữ liệu của cùng một tàu / kỳ báo cáo đã được giám định viên gửi **đầy đủ ở cả 2 nhóm Telegram**:
     1. **Nhóm Hiện trường tổng `APEX INSPECT` (`Chat ID: -5293806245`):** Đã có tin nhắn cập nhật thông tin tàu khớp **Tên tàu + Kỳ báo cáo/Ngày** và bộ ảnh/video hiện trường của kỳ báo cáo đó.
     2. **Nhóm Dữ liệu chứng từ `APEX_CẢNG CÁI LÂN_DỮ LIỆU` (`Chat ID: -5287219430`):** Đã nhận đủ text mới và hình ảnh chứng từ/biên bản giám định của kỳ báo cáo đó.
   - **Cơ chế chờ đồng bộ (`Sync Wait`):**
     - Vì tuyến Cảng Cái Lân chỉ gồm các kỳ mớn tàu (BC 01 Mớn đầu, BC 02 Mớn giữa, BC Kết thúc — không có sà lan hàng ngày), nếu mới chỉ có dữ liệu ở một trong hai nhóm (tạm giữ tại `/Users/macbook/Antigravity/APEX/state/cailan_pending_sync.json` + `incoming/staged_sync_<ts>/`), hệ thống **tạm thời chưa khởi chạy quy trình Bước 1→5**, tiếp tục theo dõi đến khi cả 2 nhóm đều đủ dữ liệu khớp cùng **Tên tàu** và **Kỳ báo cáo** (cộng `18s` ổn định sau media cuối ở `-5293806245` để gom đủ video 6 điểm mớn nước), hoặc khi nhận lệnh kích hoạt trực tiếp từ Giám đốc (`"chạy ngay"`, `"kích hoạt ngay"`, `"bỏ qua hiện trường"`).

### C. Đặc thù nghiệp vụ tuyến Cảng Cái Lân (Không có số liệu sà lan)
- Các tàu thuộc tuyến Cảng Cái Lân làm hàng tại khu neo và cầu cảng Cái Lân, chỉ gồm **2 kỳ mớn** (Mớn đầu / Báo cáo số 01 và Mớn cuối) hoặc tối đa **3 kỳ mớn** (Mớn đầu / Báo cáo số 01, Mớn giữa, và Mớn cuối) cho tàu ngoài khu neo. **TUYỆT ĐỐI KHÔNG có số liệu sà lan**.
- **Tất cả** các báo cáo của tuyến này đều:
  1. Áp dụng đầy đủ **Khuôn mẫu Text Trường hợp 1** (gồm Mục 1: Thông tin tàu + Mục 2: Kết quả giám định mớn nước).
  2. Thực hiện **Bước 2**: tự động tải toàn bộ ảnh chứng từ/tàu/tỷ trọng và video 6 điểm mớn nước từ nhóm `APEX INSPECT` (`-5293806245`) vào thư mục Finder `/tmp/apex_survey_cailan/`.

---

## 1. QUY TẮC ĐỊNH DẠNG NỘI DUNG TEXT & FILE WORD (`.docx` + `.pdf`)

### A. Định dạng nội dung Text Trường hợp 1 (Dùng chung cho Telegram Kết quả, Zalo Web & Email Outlook)
`generate_cailan_report.py` tự động sinh file `summary_bc_<NN>.txt` qua `/Users/macbook/Antigravity/APEX/scripts/apex_summary_formatter.py`:
```text
Kính gửi: Công ty Cổ phần Cảng Quảng Ninh
Công ty CP Kiểm định và Giám định APEX xin gửi Quý Công ty báo cáo giám định số [XX] của tàu M/V [TÊN TÀU] tại [Tên Cảng / mặc định Cảng Cái Lân], ngày [DD] tháng [MM] năm [YYYY].

1. Thông tin tàu:
- Tàu: M/V [TÊN TÀU] (IMO: [Số IMO] | Quốc tịch: [Quốc tịch])
- Hàng hóa: [Tên hàng hóa tiếng Anh/Việt]
- Khối lượng theo B/L: [Số lượng] tấn
- Thời gian giám định mớn [đầu/giữa/cuối]: Từ [Giờ] đến [Giờ] ngày [DD/MM/YYYY]

2. Kết quả giám định mớn nước [lần đầu / trung gian / lần cuối] (APEX INSPECT):
- Lượng giãn nước sau hiệu chỉnh: [Số liệu] tấn
- Nhiên liệu (FO + DO): [Số liệu] tấn | Nước ngọt (FW): [Số liệu] tấn | Nước dằn (BW): [Số liệu] tấn | Khác: [Số liệu] tấn
- Trọng lượng tàu không (LS): [Số liệu] tấn
- Cargo + Constant: [Số liệu] tấn
- Constant khai báo: [Số liệu] tấn  *(CHỈ ghi ở Mớn đầu BC 01 / Mớn giữa; XÓA BỎ ở Báo cáo Mớn cuối `FINAL`)*
- Constant tính toán: [Số liệu] tấn  *(CHỈ ghi ở Mớn đầu BC 01 / Mớn giữa; XÓA BỎ ở Báo cáo Mớn cuối `FINAL`)*
- Thiếu hụt / Tăng giảm so với B/L: [Số liệu] tấn ([Tỷ lệ %])  *(nối trực tiếp sau `Cargo + Constant` ở Báo cáo Mớn cuối)*
- Phân bổ (nếu có): [Ghi chú phân bổ theo tỷ lệ vận đơn]

Chi tiết kính đề nghị Quý Công ty tham khảo file PDF đính kèm.
Trân trọng kính báo!
```
*(Bắt buộc trích xuất đầy đủ các thông số thủy tĩnh & Constant của từng kỳ mớn đầu/giữa/cuối từ ảnh biên bản vào JSON payload để Trường hợp 1 luôn đầy đủ số liệu chính xác).*

### B. Quy chuẩn nội dung file Word (`.docx` & `.pdf`) theo từng kỳ mớn
1. **Báo cáo số 01 (`stage: "INITIAL"`, `report_seq: 1`)**:
   - Đủ 7 quy chuẩn `bao-cao-giam-dinh-01` + chuẩn Cyberlogs: đầu trang 1 dòng `6.69 in`; Bảng 2 chỉ ghi ngày tháng năm; Mục III không ghi số hầm hàng; Mục 4.3 bỏ làm tròn; Mục V chỉ liệt kê các đơn vị giám định độc lập có biên bản; Mục VI bỏ giám sát liên tục; ký **Giám định viên / Đào Quang Trung**; Mục VII Phụ lục xóa logo APEX ở header.
2. **Báo cáo số 02 – Mớn giữa (`stage: "INTERMEDIATE"`, `report_seq: 2`)**:
   - Giữ nguyên thông tin tàu, hàng hóa, kế hoạch và Kết quả mớn nước lần đầu (`4.1`); Mục `4.2` trình bày địa điểm + **bảng 4 cột các bên liên quan** (`STT`, `Các bên liên quan`, `Thời gian giám định`, `Kết quả lượng hàng đã dỡ`), không xuất bảng giãn nước 8 dòng trong `.docx` ở `4.2`, **tuyệt đối không có số liệu sà lan**.
3. **Báo cáo Kết thúc (`stage: "FINAL"`)**:
   - Tóm tắt mớn đầu (`4.1`) + mớn giữa (`4.2` nếu có) + Mục `4.3` *(hoặc `4.2`)* **bảng 5 cột các bên liên quan mớn cuối** (`STT`, `Các bên liên quan`, `Kết quả cuối cùng`, `Thiếu hụt`, `Tỷ lệ %`) + đoạn `Kết luận:` ngắn gọn chuẩn Cyberlogs (**KHÔNG** lặp lại các con số sản lượng/thiếu hụt/RORC vào đoạn Kết luận). **TUYỆT ĐỐI KHÔNG có Mục V Số liệu sà lan cuối cùng**.

---

## 2. QUY TRÌNH THỰC HIỆN TUẦN TỰ (5 BƯỚC)

### Bước 1: Thu thập dữ liệu chứng từ & Lập báo cáo (`-5287219430` → `-5521925422`)
1. Chạy trích xuất & OCR sơ bộ, đồng thời **bắt buộc dùng `read_file` xem trực tiếp các ảnh chứng từ quan trọng**:
   ```bash
   python3 "$SCRIPTS_DIR/extract_attachments.py" --batch-dir "<batch_dir>" --ocr-images
   ```
2. Kiểm tra trạng thái tàu & xác định đúng giai đoạn (`--explicit-seq 1` nếu chỉ bổ sung biên bản mớn đầu của bên khác; `--is-intermediate` cho BC 02 mớn giữa; `--is-final` cho BC Kết thúc):
   ```bash
   python3 "$SCRIPTS_DIR/cailan_state.py" next-report --vessel "<TÊN_TÀU>" [--explicit-seq N] [--is-intermediate] [--is-final]
   python3 "$SCRIPTS_DIR/cailan_state.py" load --vessel "<TÊN_TÀU>"
   ```
   *(Nếu tàu mới chưa có BC 01 mà thiếu ảnh Particulars/Survey Sheet, không tự bịa số liệu mà nhắn nhắc ngắn vào `-5287219430`).*
3. Xuất `.docx` + `.pdf` + `summary_bc_<NN>.txt` (Trường hợp 1):
   ```bash
   python3 "$SCRIPTS_DIR/generate_cailan_report.py" \
     --json "/tmp/cailan_payload_<ts>.json" \
     --batch-dir "<batch_dir>"
   ```

#### Schema JSON chuẩn (`generate_cailan_report.py`):
- Gồm `vessel_name`, `report_seq`, `stage` (`"INITIAL"` | `"INTERMEDIATE"` | `"FINAL"`), `report_ref`, `date_str`, `port_name`, `cargo_name`, `bl_quantity`, `bl_quantity_num`, `place_of_survey`, `particulars`, `cargo_info`, `discharge_plan`, `initial_survey`, `intermediate_survey` (gồm `has_data`, `survey_time`, `place_of_survey`, `displacement`, `fuel`, `fresh_water`, `ballast_water`, `other`, `light_ship`, `cargo_plus_constant`, `declared_constant`, `calculated_constant`, `discharged_at_anchorage_tons`, `shortage_tons`, `shortage_pct`, `allocation_note`, `parties_results`), `final_survey` (gồm các trường thủy tĩnh mớn cuối + `total_discharged_vessel_tons`, `diff_vs_bl_tons`, `diff_vs_bl_pct`, `parties_results`, `conclusion_text`), `appendix_images`.

### Bước 2 & Bước 4 tích hợp qua `telegram_send_cailan.py`:
Chạy một lệnh đồng bộ **Bước 1 (gửi Kết quả Telegram + dọn sạch `/tmp/apex_survey_cailan/`)**, **Bước 2 (tải ảnh & video 6 điểm mớn nước từ `APEX INSPECT` `-5293806245`)**, và **Bước 4 (tạo Email Draft / Reply All trên Outlook)**:
```bash
python3 "$SCRIPTS_DIR/telegram_send_cailan.py" \
  --docx "<output_docx_path>" \
  --caption "<caption ngắn gọn cho file docx>" \
  --summary-file "<summary_bc_NN.txt>" \
  --photos-json "/tmp/cailan_photos_<ts>.json" \
  --source-notice "<thông báo xác nhận ngắn cho nhóm -5287219430>" \
  --batch-dir "<batch_dir>" \
  --vessel-name "<VESSEL_NAME>" \
  --report-seq <SEQ> \
  --stage "<STAGE>" \
  --date-str "<Hải Phòng, ngày ... tháng ... năm ...>" \
  --port "<Tên Cảng / mặc định Cảng Cái Lân>" \
  --activate-outlook
```

Cơ chế tự động bên trong:
- **Bước 2 (`APEX INSPECT` `-5293806245`):** Tự động chạy cho mọi kỳ mớn tuyến Cảng Cái Lân — tìm tin nhắn mở đầu khớp Tên tàu + Ngày giám định trong `/Users/macbook/Antigravity/APEX/state/apex_inspect_messages.json`, gom media liền kề (+ `reply_to` / `caption` tên tàu) cho đến trước tàu khác, tải **toàn bộ Ảnh** (chứng từ, tàu, tỷ trọng) và **Video 6 điểm mớn nước** vào cùng `/tmp/apex_survey_cailan/`.
  - **File PDF ảnh hồ sơ (`Ảnh_Hồ_Sơ_<Ten_Tau>.pdf`):** Đóng gói qua `Pillow` lưu vào cả `/tmp/apex_survey_cailan/` và `$CAILAN_ROOT/reports/<VESSEL_SLUG>/`. Khử trùng lặp ảnh theo `size:sha256` giữa `.photo_archive/01_initial` & `02_final`, phân loại bằng macOS Vision OCR (`_ocr_classify_photos`, thử các hướng up/right/left — đọc được cả ảnh chụp xoay 90°, cache `.photo_archive/.ocr_cache.json`; KHÔNG xoay/lật ảnh gốc) và **xuất theo THỨ TỰ CỐ ĐỊNH thuần hình ảnh gốc (TUYỆT ĐỐI KHÔNG chèn banner header, footer hay bất kỳ dòng chữ/tiêu đề chú thích nào lên trang PDF)**:
    1. **Ảnh nhận diện tàu (Đầu tàu / Mũi tàu / Toàn cảnh tàu)** (trên cùng, nếu có; nhận diện qua tên tàu/IMO trên vỏ tàu).
    2. **Hồ sơ tàu & Giấy chứng nhận bảo hiểm P&I (`Certificate of Entry`)** — `Vessel Particulars` → `Stowage/Cargo Plan` → các trang `Certificate of Entry` **sắp xếp đúng số trang tăng dần** theo `Page X of Y` đọc từ ảnh (`Page 1/10`, `Page 2/10` … `Page 10/10`).
    3. **Mớn đầu (`Initial Draft`) — Hồ sơ & Biên bản** → **Mớn cuối (`Final Draft`) / Mớn giữa (`Intermediate Draft`) — Hồ sơ & Biên bản** → **Ảnh đo tỷ trọng / Kiểm tra hầm hàng / Hiện trường**.
  - **Google Drive 1 Link tổng (tách 2 thư mục con + khóa chống trùng lặp tối đa 6 video/đợt):** Nén riêng từng video bằng `ffmpeg` (`-vf scale=-2:720 -c:v libx264 -crf 26 -preset fast -c:a aac -b:a 96k`) vào `$CAILAN_ROOT/reports/<VESSEL_SLUG>/Video_Mon_Nuoc/` phân tách thành 2 thư mục con **`01_Mon_Dau (6 video)`** và **`02_Mon_Cuoi (6 video)`** *(quy định cứng kiểm tra hash `SHA256` chống trùng lặp và xóa file cũ khi cập nhật, mỗi thư mục con chứa tối đa đúng 6 video `Video_Mon_01.mp4`..`Video_Mon_06.mp4`)*, tạo kèm file **`Ghi_Chu_Video.txt`** ghi rõ mốc thời gian & danh sách từng đợt mớn. Chia sẻ duy nhất **1 link Google Drive tổng** (`Anyone with the link can view`) của `Video_Mon_Nuoc/` và chèn cuối Text báo cáo + Email Outlook.
- **Bước 3 (Kết quả Telegram — ĐÚNG 3 PHẦN SẠCH SẼ + NHẮC DUYỆT):** Đẩy trực tiếp vào nhóm Kết quả `-5521925422` y hệt đầu ra Zalo (không gửi `.docx`, không gửi ảnh/video rời):
  1. `1 tin nhắn Text báo cáo liền mạch` (kèm duy nhất 1 link Google Drive `Video_Mon_Nuoc/` ở cuối).
  2. `File PDF báo cáo` (`Báo cáo_<NN>_<VESSEL_SLUG>.pdf`, bỏ `_APEX`, thay `BC_` bằng `Báo cáo_`).
  3. `File PDF ảnh hồ sơ` (`Ảnh_Hồ_Sơ_<Ten_Tau>.pdf`).
  - Lưu trạng thái chờ duyệt (tên nhóm đích **`Báo cáo CẢNG CÁI LÂN - APEX`**, nội dung text, 2 file PDF) vào `/Users/macbook/Antigravity/APEX/state/zalo_pending_approval.json` và nhắn nhắc: `"⏳ Chờ Giám đốc duyệt: Gõ OK hoặc /gui để gửi sang Zalo Báo cáo CẢNG CÁI LÂN - APEX"`.
- **Bước 4 (Microsoft Outlook Draft theo luồng tàu — TUYỆT ĐỐI KHÔNG GỬI):**
  - **Nếu BC 01 (`INITIAL`)**: Tạo New Draft hoàn toàn trong `Drafts` của `survey@apexinspect.com.vn` với tiêu đề **`M/V [TÊN TÀU] - Báo cáo giám định`** (`To`/`CC` để trống mặc định trừ khi truyền `--to`/`--cc`).
  - **Nếu BC 02 Mớn giữa / BC Kết thúc (`seq >= 2`)**: Tìm thư đã gửi gần nhất của tàu đó trong **`Sent Items`** của `survey@apexinspect.com.vn` và chạy **`createReplyAll`** để giữ nguyên chuỗi hội thoại (Email Thread) và danh sách `To`/`CC`, chèn Text Trường hợp 1 + **1 link Google Drive tổng `Video_Mon_Nuoc/` ở cuối nội dung** (font **Aptos 12pt**, `Kính gửi: Công ty Cổ phần Cảng Quảng Ninh` in đậm, URL dạng link bấm được) + chữ ký `APEX INSPECT` lên trên phần thư trích dẫn *(dự phòng tạo New Draft nếu không thấy thư đã gửi trong Sent Items)*.
  - **Tệp đính kèm Email:** Đính kèm đồng thời cả **2 file PDF** (`Báo cáo_<NN>_<VESSEL_SLUG>.pdf` và `Ảnh_Hồ_Sơ_<Ten_Tau>.pdf` khi có ảnh hồ sơ; không đính kèm video/ảnh rời vào email).

### Bước 5: Chờ Duyệt `OK` / `/gui` qua Telegram Trước Khi Gửi Sang Zalo Web
*(TUYỆT ĐỐI KHÔNG tự động gửi sang Zalo Web ngay sau khi xuất báo cáo. Watcher `telegram_auto_watcher.py` chỉ gửi khi Giám đốc gõ `OK` hoặc `/gui` trên Telegram).*

1. `zalo_stage_cailan.py` (mặc định không có `--send-approved`) chỉ chuẩn bị `/tmp/apex_survey_cailan/`, mở Finder và lưu state chờ duyệt:
   ```bash
   python3 "$SCRIPTS_DIR/zalo_stage_cailan.py" \
     --pdf "/tmp/apex_survey_cailan/<ten_file>.pdf" \
     --text-file "/tmp/apex_survey_cailan/report_summary.txt" \
     --vessel "<TÊN_TÀU>" \
     --seq <SEQ> \
     --stage "<STAGE>" \
     --notify-telegram
   ```
2. **Khi Giám đốc nhắn `OK` hoặc `/gui` trong Telegram:**
   - Hệ thống tự động kích hoạt cửa sổ Zalo Web (nick **`Apex Inspect`**), mở đúng nhóm **`Báo cáo CẢNG CÁI LÂN - APEX`** *(xác minh `Cương Bùi` hoặc `Apex Inspect` cầm key Trưởng nhóm)*.
   - Gửi trọn bộ 3 phần sạch sẽ:
     - **Phần 1 — Text liền mạch kèm 1 link Drive tổng:** Đưa toàn bộ text (kèm `Link Google Drive video mớn nước: https://...`) vào clipboard (`pbcopy`), focus `#richInput`, dán bằng `Meta+v`, chờ `0.5s` → `Enter`.
     - **Phần 2 — File PDF báo cáo:** Đính kèm `Báo cáo_<NN>_<VESSEL_SLUG>.pdf` → chờ upload 100% → gửi.
     - **Phần 3 — File PDF ảnh hồ sơ:** Đính kèm `Ảnh_Hồ_Sơ_<Ten_Tau>.pdf` → chờ upload 100% → gửi *(KHÔNG upload file `.mp4` lên Zalo Web)*.
   - Xác nhận lại lên Telegram: `"✅ Đã gửi hoàn tất sang nhóm Báo cáo CẢNG CÁI LÂN - APEX"`.
