# Phiếu I/O và quy trình AI Agent: `academic-defense`

> **Ticket:** S1-11, S1-13 · **Phụ trách:** M2 · **Cập nhật:** 31/12/2026

| File | Trả lời câu hỏi |
|---|---|
| `references/academic_defense/academic_defense_spec.md` (file này) | Nhận gì, trả gì, làm theo thứ tự nào, kiểm chứng ra sao, khi nào là xong |
| `references/academic_defense/academic_defense_design.md` | Slide phải được thiết kế thế nào |
| `references/academic_defense/profiles/<deck_type>.md` | Kiểu slide này trông thế nào, đi theo thứ tự nào, slide nào dùng bố cục nào, viết giọng nào. Chỉ đọc **đúng 1 file** |
| `styles/academic-defense.yaml` | Các giá trị cho máy đọc: font, cỡ chữ, lề, màu và thứ tự bố cục của từng kiểu |
| `layouts/academic_defense.py` | Bộ dựng: vẽ slide từ `slide_spec.json`. Agent chạy qua `scripts/pptx_adapter.py`, không cần đọc |

Đường dẫn trong phiếu tính từ `skills/slide-slop/`, trừ `.anti-slop/`, `core/`, `schemas/`, `contracts/` tính từ gốc repo.

**Khi có khác biệt, ưu tiên theo thứ tự:** yêu cầu của người dùng hoặc quy định của trường → YAML → file kiểu slide → hai file `.md`. Riêng phần kiểm chứng (mục 4) và nội dung cấm (mục 5) không ai được bỏ qua.

## 1. Dùng khi nào

| Mục | Giá trị |
|---|---|
| Mục đích | Bảo vệ đồ án, khóa luận, luận văn; báo cáo nghiên cứu; đọc bài báo |
| Người xem | Hội đồng, giảng viên, người cùng ngành. Họ đọc kỹ và hỏi lại |
| Ngôn ngữ | `vi`, `en` |
| Nguyên tắc gốc | Mỗi nhận định có bằng chứng. Mỗi con số truy được nguồn và điều kiện đo. Giọng văn khách quan. Mỗi slide giúp trả lời một câu hỏi nghiên cứu |

### 1.1. Chọn kiểu slide (`deck_type`)

| `deck_type` | Khi nào | Phụ lục |
|---|---|---|
| `thesis_defense` | Trình bày **việc của mình** trước người **chấm điểm** | Nên có |
| `research_talk` | Trình bày **việc của mình** cho người **cùng ngành** (hội nghị, seminar) | Nên có |
| `paper_review` | Trình bày bài báo **của người khác** | Không bắt buộc |

- Chọn theo prompt, rồi ghi vào **cấp ngoài cùng** của `slide_spec.json`: `"deck_type": "paper_review"`.
- Prompt không rõ thì hỏi đúng một câu: "Công trình này của bạn hay của người khác?" Nếu là của người dùng, hỏi thêm: "Trình bày để chấm điểm hay để chia sẻ?"
- Không đoán kiểu theo dạng file: một file bài báo có thể là bài của chính người dùng.

## 2. Input

### 2.1. Người dùng đưa gì

| Đầu vào | Bắt buộc | Dùng để làm gì |
|---|---|---|
| Câu lệnh (prompt) | Có | Mục đích, thời lượng, ngôn ngữ, yêu cầu riêng |
| Báo cáo hoặc bài báo của người dùng | Có với `GUARD`; nên có với `FIX` | Nguồn nội dung và số liệu duy nhất |
| Slide có sẵn (`.pptx`) | Có với `FIX` | Nội dung cần dựng lại (mục 3.1) |
| Dữ liệu gốc: file kết quả, log, bảng tính | Không | Kiểm tra số trong báo cáo có đúng không |
| Tên người trình bày, giảng viên, trường, ngày | Không | Bìa |
| Quy định của trường: thời lượng, số slide, mẫu | Không, nhưng **hỏi trước khi làm** với `thesis_defense` | Được ưu tiên hơn mọi con số trong hai file `.md` |
| Logo, template của trường | Không | Nhận diện. Không có thì bộ dựng tự vẽ giao diện của kiểu slide. Có template `.pptx` thì chạy `extract_template.py --inject-spec` trước khi dựng |

Người dùng **không** phải chuẩn bị file theo mẫu, không phải viết lại số liệu thành CSV.

### 2.2. Đưa vào `request.schema.json`

| Người dùng đưa | Trường | Ghi chú |
|---|---|---|
| Prompt | `brief` | |
| File báo cáo | `target_path` | `mode: GUARD`. Với `FIX`, trường này là file `.pptx` cần sửa |
| Thư mục dữ liệu gốc | `evidence_dir` | Chỉ điền khi có dữ liệu gốc thật. Không trỏ vào chính báo cáo |
| Phong cách | `style_id: academic-defense` | Đã biết style thì ghi thẳng. Câu lệnh chỉ có "luận văn" hoặc "thesis" hiện chưa được router nhận ra |

```json
{
  "mode": "GUARD",
  "output_type": "slide",
  "output_format": "pptx",
  "language": "vi",
  "style_id": "academic-defense",
  "brief": "Làm slide bảo vệ đồ án, nói 15 phút",
  "target_path": "bao_cao.pdf"
}
```

### 2.3. Định dạng file

Repo **chưa có code đọc báo cáo**. Agent đọc bằng khả năng của công cụ đang chạy.

| Định dạng | Cách xử lý |
|---|---|
| `.md`, `.txt`, `.csv` | Đọc trực tiếp |
| `.pdf`, `.docx` | Đọc nếu công cụ hỗ trợ. Sau khi đọc, kiểm tra lại từng bảng và công thức sẽ đưa lên slide |
| Không đọc được, bảng bị vỡ cột, file scan mờ | Dừng. Xin bản khác hoặc xin người dùng dán bảng đó. **Không đoán số** |

### 2.4. Nội dung tối thiểu

| Báo cáo thiếu | Agent làm |
|---|---|
| Bài toán hoặc mục tiêu | **Dừng, hỏi** |
| Phương pháp | **Dừng, hỏi** |
| Kết quả | **Hỏi:** bảo vệ đề cương hay đã có kết quả? Nếu là đề cương thì thay phần Kết quả bằng kế hoạch đánh giá |
| Khoảng trống nghiên cứu, hạn chế, hướng tiếp theo | Làm tiếp, bỏ phần đó, ghi vào báo cáo bàn giao. Không tự viết |
| Lý do, ý nghĩa của một kết quả | Làm tiếp. Slide chỉ nêu mức chênh và phạm vi. Ghi vào báo cáo bàn giao để người dùng bổ sung. Không tự nghĩ ra lý do |
| Phụ lục | Tự lập từ bảng đầy đủ và cấu hình chi tiết **đã có trong báo cáo**. Nên có với `thesis_defense` |
| Số lần chạy, nghĩa của `±` | Làm tiếp, ghi vào báo cáo bàn giao. Không tự thêm (design, mục 5.5) |
| Tài liệu tham khảo | Làm tiếp, ghi nguồn là tên báo cáo. Không tự tìm trích dẫn thay |
| Thời lượng | Mặc định 15 phút |
| Tên, trường, giảng viên, logo | Để trống, ghi vào báo cáo bàn giao |
| Ngày trình bày | Hỏi cùng lúc với các câu khác. Để trống thì `pptx_adapter.py` tự điền **ngày dựng slide** lên bìa; khi đó phải báo người dùng |

Khi phải hỏi, gom tất cả vào **một lần hỏi**.

## 3. Quy trình `GUARD` (tạo mới)

Các cổng chung trong `SKILL.md` (xét sơ đồ, hỏi lại, chống bịa số) vẫn phải chạy. Bảng dưới là phần thêm cho style này.

| # | Giai đoạn | Agent phải làm | Kết quả | Chưa được đi tiếp nếu |
|---|---|---|---|---|
| 1 | Nhận yêu cầu | Lập request (2.2), gọi `style-router`, đọc YAML và hai file `.md`. Chọn `deck_type` (1.1), đọc file kiểu slide đó | `.anti-slop/routing_plan.json` | Chưa rõ style hoặc kiểu slide, hoặc không mở được file |
| 2 | Đọc nguồn | Đọc **toàn bộ** báo cáo, gồm phụ lục và chú thích bảng. Ghi lại câu hỏi nghiên cứu, đóng góp, điều kiện thực nghiệm, hạn chế | Hiểu nội dung | Thiếu phần phải dừng hỏi ở 2.4 |
| 3 | Lập bảng bằng chứng | Với mỗi nhận định và con số dự định dùng: ghi vị trí trong nguồn, điều kiện đo, trạng thái kiểm chứng (mục 4). Tìm chỗ mâu thuẫn trong báo cáo | Danh sách bằng chứng | Còn số chưa rõ vị trí |
| 4 | Dựng mạch lập luận | Viết **một câu chính cho mỗi slide**. Nối từng câu hỏi nghiên cứu với slide kết quả và câu kết luận tương ứng (design, mục 1), theo thứ tự trong file kiểu slide. Với slide có số liệu, tìm trong báo cáo **lời giải thích** và **hàm ý** của nó | Dàn ý | Có slide không viết được câu chính, hoặc câu hỏi chưa có câu trả lời |
| 5 | Chọn bố cục | Với từng slide, chọn `layout` và các trường theo nội dung (design, 4.2). Ghi `composition` cho các slide cần điểm nhấn (design, 4.4), theo gợi ý của file kiểu slide; slide khác để bộ dựng chọn. Đọc lại cả dãy để kiểm tra nhịp (design, 4.5). Viết đủ chi tiết cho từng slide (design, 2.5 và 8.1), trang công thức có `symbols` (design, 6.1). Rồi viết spec, gồm cả lời nói và hỏi đáp (design, mục 10). Chạy `scripts/check_anti_fabrication.py` để so số với nguồn | `.anti-slop/slide_spec.json`, `.anti-slop/anti_fab_report.json` | JSON sai schema, kết quả là `BLOCKED`, hoặc có slide chỉ gồm hình mà không có lời giải thích |
| 6 | Dựng | Với mỗi công thức: ghi LaTeX vào `math_latex`, chạy `scripts/render_math_png.py`, có PNG thì điền `math_png_path`. Sau đó chạy `scripts/pptx_adapter.py --spec … --out …`, đọc `warnings` trả về và sửa spec cho tới khi hết cảnh báo sửa được | `.anti-slop/output.pptx` | Có cảnh báo chưa xử lý |
| 7 | Tự kiểm tra | Xuất ảnh, xem **từng** slide. Đối chiếu lại từng số với nguồn, không dùng trí nhớ. Chấm theo mục 8 | `.anti-slop/slop_findings.json` | Còn lỗi `CRITICAL` |
| 8 | Bàn giao | Báo trạng thái và những điểm cần người dùng xem (7.3) | Báo cáo ngắn trong câu trả lời | |

Nếu một slide không đạt ở bước 7, quay lại bước 4 hoặc 5. **Không thu nhỏ chữ để nhét vừa.**

### 3.1. `FIX`: người dùng đưa sẵn slide

Cách làm là **đọc slide cũ rồi dựng một file mới** theo style này (`SKILL.md`, Workflow `FIX`). File cũ giữ nguyên.

| # | Agent phải làm | Lưu ý |
|---|---|---|
| 1 | Chép file cũ vào `.anti-slop/backup/`. Chạy `extract_spec_from_pptx.py` để lấy chữ, bảng, ảnh, ghi chú. Xem ảnh của **từng** slide | So bản trích với ảnh: công thức, số liệu biểu đồ và chữ trong SmartArt dễ bị thiếu hoặc sai. Thiếu gì thì chép tay |
| 2 | Liệt kê lỗi, đề xuất slide nào giữ, viết lại, gộp, tách, bỏ. **Chờ người dùng duyệt** | Hỏi cùng lúc: có báo cáo gốc không, có giữ template cũ không |
| 3 | Lập spec từ nội dung đã duyệt, rồi làm tiếp từ bước 5 của `GUARD`. Nguồn để so số là báo cáo; không có báo cáo thì lưu chữ của slide cũ thành `.md` để so | Công thức viết lại bằng LaTeX, so từng ký hiệu với ảnh |
| 4 | So hai bản: số nào của slide cũ không còn thì phải có lý do | Ghi vào báo cáo bàn giao |

- Khi dùng chữ của slide cũ làm nguồn, `check_anti_fabrication.py` báo nhầm ba chỗ. Chỉ sửa **cách ghi**, không đổi số:
  - Tên phần có số mà slide cũ không có (`1. Đặt vấn đề`): bỏ số.
  - Bảng ghi `%` ở tên hàng hoặc cột: slide cũng ghi vậy, `macro F1 (%) 98,52`, không ghi `98,52%`.
  - Quy trình: chép đúng thứ tự thấy trong ảnh, nối bằng `→`. Ảnh không cho thấy thứ tự thì hỏi, không tự nối.
- **Số trong slide cũ không mặc định là đúng.** Có báo cáo thì đối chiếu. Không có thì xử lý như số chỉ có trong prompt (mục 4.3).
- Slide cũ không ghi nguồn, lý do, hạn chế thì **không tự thêm**. Để bộ dựng cảnh báo, rồi báo người dùng bổ sung.
- Giữ template của trường: chạy `extract_template.py --input <slide cũ> --inject-spec …`, rồi dựng như bình thường.
- Báo trước cho người dùng những thứ sẽ mất: hiệu ứng, video, SmartArt, vị trí tự kéo tay.
- Chỉ cần sửa một, hai lỗi nhỏ và giữ nguyên thiết kế thì không dựng lại: dùng `fix_slide_inplace.py` như `SKILL.md` quy định, hoặc đưa danh sách lỗi để người dùng tự sửa trong PowerPoint.

## 4. Kiểm chứng số liệu và nhận định

### 4.1. Ba trạng thái

| Trạng thái | Điều kiện | Được đưa lên slide? |
|---|---|---|
| **Đã xác minh** | Số trong báo cáo **khớp với dữ liệu gốc** người dùng đưa (`evidence_dir`), cùng điều kiện đo | Có, kèm nguồn |
| **Chỉ trích dẫn** | Tìm thấy trong báo cáo hoặc bài báo ở vị trí cụ thể, nhưng không có dữ liệu gốc để kiểm tra | Có, kèm nguồn chỉ rõ bảng, hình hoặc mục |
| **Chưa đủ bằng chứng** | Không tìm thấy trong nguồn; nguồn tự mâu thuẫn; đọc không rõ; chỉ có trong prompt | **Không**, trừ các trường hợp ở 4.3 |

- Không có `evidence_dir` thì **không số nào** được ghi là "đã xác minh". `SKILL.md` gọi chung các số này là `UNVERIFIED`. Phiếu này tách chúng thành "chỉ trích dẫn" và "chưa đủ bằng chứng".
- "Chỉ trích dẫn" nghĩa là slide **đúng với báo cáo**. Nó không chứng minh báo cáo đúng.
- Nhận định bằng lời cũng có ba trạng thái như trên.

### 4.2. Số tự tính

- Chỉ tính từ số đã có trong nguồn, cùng điều kiện đo và cùng đơn vị.
- Trạng thái của kết quả bằng trạng thái **thấp nhất** trong các số đầu vào.
- `source_citation` ghi "tính từ Bảng …". Phép tính ghi trong `speaker_notes`.
- Không tính trung bình qua các bộ dữ liệu nếu báo cáo không làm vậy.

### 4.3. Trường hợp đặc biệt

| Trường hợp | Agent làm |
|---|---|
| Nguồn ghi hai giá trị khác nhau cho cùng một số | Không chọn thay. Hỏi người dùng. Nếu phải giao ngay: dùng giá trị trong bảng chi tiết, ghi rõ vị trí, nêu mâu thuẫn trong notes và báo cáo |
| Số chỉ có trong prompt | Hỏi nguồn. Người dùng xác nhận là số của họ thì ghi "Số liệu do người trình bày cung cấp" |
| Báo cáo trích số của công trình khác | Ghi cả hai: "[7], dẫn lại trong báo cáo, Bảng 2". Không ghi như thể đã đọc [7] |
| Số chỉ đọc được bằng mắt từ biểu đồ | Ghi "khoảng" và "đọc từ Hình …". Không dùng để tính tiếp |
| Dữ liệu gốc khác với báo cáo | Lỗi `SLIDE-FACT-01`. Dừng slide đó, báo cả hai giá trị |

### 4.4. Ghi trạng thái ở đâu

Hệ thống chưa có file riêng cho bằng chứng, nên dùng hai trường có sẵn:

- `source_citation`: vị trí cụ thể trong nguồn. Bộ dựng chuyển vào ghi chú người nói, **không hiện trên slide**. Nội dung của người khác vẫn phải có `[n]` nhìn thấy được trên slide (design, mục 7).
- `speaker_notes`: mỗi slide có số liệu kết thúc bằng khối dưới đây, sau phần `[Nói]` và `[Thời gian]` (design, mục 10). Người trình bày cũng dùng nó để trả lời câu hỏi.

```text
[Nguồn số liệu]
0.912 | accuracy, tập kiểm thử, 5 lần chạy | chỉ trích dẫn | Báo cáo, Bảng 4.2
3.1 điểm phần trăm | hiệu tuyệt đối | tự tính: (0.912 - 0.881) x 100 | từ Bảng 4.2
```

Số trong khối trên là ví dụ minh họa.

## 5. Giữ nguyên nội dung và những điều cấm

### 5.1. Phải giữ nguyên

| Loại | Quy tắc | Không được |
|---|---|---|
| Số liệu | Giữ đúng cách viết trong nguồn, kể cả số 0 cuối | `0.830` thành `0.83` |
| Đơn vị | Luôn đi cùng số. Phần trăm ghi rõ "tương đối" hoặc "điểm phần trăm" | "tăng 5%" mà không rõ loại |
| Điều kiện đo | Bộ dữ liệu, độ đo, cấu hình, số lần chạy đi cùng con số | "Đạt 0.912" |
| Độ bất định | Nguồn có `±`, khoảng tin cậy, p-value thì giữ | Chỉ ghi giá trị trung bình |
| Mức chắc chắn | Giữ "có thể", "chưa", "gần như", "trong phạm vi" | "gợi ý rằng" thành "chứng minh" |
| Công thức | Giữ ký hiệu, chỉ số, điều kiện | Đổi tên biến cho gọn |
| Tên, trích dẫn | Giữ tên mô hình, tác giả, năm, DOI, số `[n]` như trong báo cáo | Đánh số lại, tự sửa DOI |

### 5.2. Tuyệt đối không tự tạo

1. Số liệu, kết quả, ý nghĩa thống kê, số lần chạy, độ lệch chuẩn.
2. Trích dẫn, DOI, tên tác giả, tên hội nghị.
3. Khoảng trống nghiên cứu, đóng góp, hạn chế, hướng phát triển không có trong báo cáo.
4. Lý do giải thích kết quả mà báo cáo không nêu. Có thể **gợi ý trong báo cáo bàn giao**, không đưa lên slide.
5. Biểu đồ, hình, ảnh chụp giao diện trông như dữ liệu thật. Sơ đồ minh họa phải ghi "Minh họa".
6. Tên người trình bày, giảng viên, trường, logo.
7. Chi tiết phương pháp để "cho đủ bước".

Kiến thức chung chỉ được dùng để giải thích một khái niệm báo cáo đã nhắc tới, và không kèm số liệu.

## 6. Slop: lỗi phải bắt

Mức `CRITICAL` làm điểm tối đa còn 59, kết quả là `BLOCKED`. Mức `WARNING` trừ 8 điểm, có trần theo nhóm (`core/score_engine.py`).

### 6.1. Tám lỗi chung (`references/base_rules.yaml`)

| Mã | Mức | Với style này nghĩa là |
|---|---|---|
| `SLIDE-FACT-01` | `CRITICAL` | Số trên slide khác nguồn, hoặc thuộc loại "chưa đủ bằng chứng" |
| `SLIDE-MATH-02` | `CRITICAL` | Trên slide còn hiện nguyên `\frac`, `\sum`, `$…$` dạng chữ |
| `SLIDE-VIS-03` | `WARNING` | Có gradient |
| `SLIDE-FONT-04` | `WARNING` | Chữ nhỏ hơn mức của vai trò đó (design, mục 2) |
| `SLIDE-WORD-05` | `WARNING` | Quá 110 từ (cách đếm: design, mục 2.5) |
| `SLIDE-COPY-06` | `WARNING` | Có cụm từ trong `contracts/global_anti_slop.yaml`, hoặc emoji |
| `SLIDE-CITE-07` | `WARNING` | Có số liệu, bảng, biểu đồ, công thức nhưng `source_citation` trống; hoặc lấy của người khác mà trên slide không có `[n]` |
| `SLIDE-OVER-08` | `WARNING` | Chữ hoặc hình tràn khỏi khung, khỏi slide |

### 6.2. Lỗi riêng của slide học thuật

Mã `ACAD-xx` là đề xuất, chưa có trong `base_rules.yaml`. Tất cả ở mức `WARNING`. Cột "Nhóm" là `category` khi ghi vào `slop_findings.json`.

| Mã | Lỗi | Nhóm | Cách sửa |
|---|---|---|---|
| `ACAD-01` | Khẳng định quá bằng chứng: "vượt trội", "chứng minh", "luôn", "có ý nghĩa thống kê" mà nguồn không có căn cứ | `copy` | Thêm phạm vi và số liệu, hoặc nói nhẹ hơn |
| `ACAD-02` | Lẫn phần trăm tương đối với điểm phần trăm | `copy` | Tính lại từ hai số gốc, ghi rõ loại |
| `ACAD-03` | So sánh thiếu điều kiện đo hoặc khác điều kiện | `copy` | Bổ sung, hoặc bỏ so sánh |
| `ACAD-04` | Chỉ đưa kết quả có lợi | `copy` | Đưa trường hợp hòa, thua vào phần chính |
| `ACAD-05` | Biểu đồ gây hiểu sai: trục cột không từ 0, thiếu tên độ đo | `visual` | Theo design, mục 5 |
| `ACAD-06` | Công thức không được giải thích, hoặc thiếu nghĩa ký hiệu | `density` | Theo design, mục 6.1 |
| `ACAD-07` | Nguồn mơ hồ, `[n]` không có trong danh sách, nhận kết quả của người khác | `citation` | Ghi đúng tác giả và vị trí |
| `ACAD-08` | Đứt mạch: câu hỏi nghiên cứu không có câu trả lời, hoặc nguồn có hạn chế mà slide không nêu | `layout` | Bổ sung slide từ nguồn |
| `ACAD-09` | Giọng chủ quan hoặc khẩu ngữ: "thấy gì", "mấu chốt", "ấn tượng", "vượt trội"; lẫn nhận xét của người trình bày với kết quả của tác giả | `copy` | Theo design, mục 2.3 |
| `ACAD-10` | Slide sơ sài: nội dung dưới 68% chiều cao, ý chỉ có từ khóa | `density` | Thêm lý do, điều kiện, ví dụ từ báo cáo (design, mục 2.5), hoặc gộp slide |

Các quy tắc về nhịp và mật độ được bộ dựng báo dưới dạng **gợi ý** (`hint`). Agent phải sửa hoặc có lý do để giữ; còn quá 3 gợi ý thì chưa giao.

## 7. Output

### 7.1. File

| File | Nội dung |
|---|---|
| `.anti-slop/slide_spec.json` | Bản thiết kế, đúng `schemas/slide_spec.schema.json` |
| `.anti-slop/output.pptx` | Slide 16:9. Chữ, bảng, biểu đồ, công thức đều sửa được. Công thức không chuyển được thì là ảnh, kèm cảnh báo |
| `.anti-slop/anti_fab_report.json` | Kết quả so số trên slide với nguồn |
| `.anti-slop/slop_findings.json` | Danh sách lỗi, đúng `schemas/slop_findings.schema.json` |
| `.anti-slop/backup/*.bak` | Chỉ với `FIX` |

### 7.2. Trường của một slide

| Trường | Khi nào | Quy tắc |
|---|---|---|
| `title` | Luôn có | Tối đa 60 ký tự; `action_title` tối đa 90 |
| `subtitle` | Chỉ ở bìa và `section_divider` | Slide nội dung không vẽ trường này và bộ dựng cảnh báo (design, mục 2.2) |
| `title_kind` | Slide kết quả, thảo luận | `action_title`: tiêu đề là một kết luận. Các slide khác để mặc định `topic_title` |
| `section` | Mọi slide trừ bìa | Tên phần theo design, mục 1.1. Ví dụ `3. Phương pháp` |
| `layout` | Luôn có | Một trong: `cover`, `toc`, `section_divider`, `bullets`, `two_col`, `as_is_to_be`, `table`, `chart`, `metric_chart`, `hero_metric`, `cards`, `qa`, `milestone_timeline`, `references`, `appendix`, `closing`, hoặc `diagram_*` cho sơ đồ dựng sẵn |
| `composition` | Khi muốn một điểm nhấn cụ thể | Có hình, bảng, biểu đồ, `illustration`: `margin`, `mirror`, `full`, `spotlight`, `pillars`, `ledger` · Có `math_latex`: `anatomy`, `full`, `margin`, `spotlight` · Có bước hoặc mốc: `stairs`, `full` · Có `columns`: `versus` · Có số chính: `metrics`, `margin`, `full`, `statement` · Chỉ có chữ: `ledger`, `numbered`, `pillars`, `statement`. Nghĩa: design, 4.4. Bỏ trống thì bộ dựng tự chọn |
| `tone` | Khi muốn đổi màu nền của trang | `plain`, `tint`, `sand` (design, 3.2). Bỏ trống thì bộ dựng tự chọn. Không có tác dụng với `paper_review` |
| `side_notes` | `paper_review` | 1–3 ý `**Nhãn:** …` nằm ở lề của người đọc: cách đọc hình, nhận xét. Có trường này thì `bullets` nằm cạnh bằng chứng; không có thì `bullets` vào lề |
| `bullets` | Khi cần chữ | Tối đa 5 ý, mỗi ý 10–25 từ, dạng `**Nhãn:** Nội dung`. Slide có bằng chứng thì viết `**Kết quả:** …`, `**Giải thích:** …`, `**Hàm ý:** …`. Ý chỉ có một con số (`**Còn lại:** 84%`) được viết rất lớn |
| `columns` | `as_is_to_be`; `two_col` khi so các phương án | 2–3 khối: `[{"title": …, "bullets": […]}]`. Các điểm cùng thứ tự nằm ngang hàng nhau |
| `milestones` | `milestone_timeline` | 2–6 mốc: `[{"date": …, "title": …, "detail": …}]`. Mốc cần nhấn mạnh đặt `highlight: true` |
| `callout` | Khi có một câu cần nhớ | Một câu, dưới khoảng 90 ký tự. Là dải màu ở đáy trang; với `statement` là câu to nhất slide, cụm trong `**…**` có nền màu nhấn |
| `images` | Slide hình; bìa | `path`, `caption`. Tối đa 3 hình một slide, bìa 1 hình. `caption` là mô tả cho trình đọc màn hình, không hiện; slide có từ 2 hình thì là tên ngắn trên từng hình. Dùng ảnh gốc đủ lớn (design, 4.3) |
| `marks` | Hình có nhiều phần cần chỉ chỗ | `[{"x": 0.24, "y": 0.47}, …]`: mỗi ý một điểm, cùng thứ tự với `bullets`, tỷ lệ 0–1 tính từ góc trái trên của hình (design, 6.4) |
| `illustration` | Khái niệm khó, báo cáo không có hình; bìa | Một trong mười hai `type`: `distributions`, `mixtures`, `combine`, `curves`, `series`, `arcs`, `grid`, `exchange`, `shift`, `proportion`, `ranges`, `circles`. Trường của từng loại: design, 6.3. Không phải số thật thì ghi `note`. Bìa dùng thêm được `waves`, `lines` |
| `math_latex` | Slide công thức | Nguồn của công thức sửa được trên slide. Kèm `symbols` và `bullets` |
| `symbols` | Mọi slide có `math_latex` | `[{"symbol": "n_c", "meaning": "…", "shown_as": "…"}]`: LaTeX không có dấu `$`, viết giống trong công thức. Tới 4 ký hiệu thì có đường nối cùng màu (design, 6.2). `shown_as` không bắt buộc |
| `math_png_path` | Khi `render_math_png.py` tạo được PNG | Ảnh dự phòng. Ma trận và công thức nhiều dòng không có PNG là bình thường |
| `table` | Slide bảng | Xem bảng dưới |
| `chart` | Slide biểu đồ | Xem bảng dưới |
| `code_block` | Mã giả, thuật toán | Một chuỗi nhiều dòng, chỉ các dòng chính. Bản đầy đủ đưa vào phụ lục |
| `stages` | `diagram_pipeline`: chuỗi bước | 2–8 bước (nên 3–5): `[{"name": …, "detail": …, "highlight": true}]`. `name` 1–3 từ, `detail` 6–14 từ; nhiều ý thì dùng `bullets` của bước. Bước là đóng góp mới đặt `highlight` |
| `hero_metric` | Một con số đi kèm biểu đồ hoặc đứng riêng | `value`, `label`; `label` nêu điều kiện đo |
| `metrics` | Kết quả chính là 1–4 con số | `[{"value": "0.4943", "label": "RMSE ↓", "text": "nghĩa của độ đo", "math_latex": "…"}]`. `math_latex` ở đây là công thức nhỏ của độ đo, không bắt buộc |
| `quote` | Trích nguyên văn một câu | `text`, `author`. Chỉ khi cách dùng từ của tác giả là điều cần nói |
| `source_citation` | Slide có số liệu, bảng, biểu đồ, công thức, hình lấy lại | Chỉ rõ tới bảng, hình, công thức hoặc mục; không ghi số trang. Vào ghi chú người nói |
| `is_appendix` | Slide phụ lục | `true` |
| `speaker_notes` | Mọi slide chính | `[Nói]`, `[Thời gian]`, và `[Nguồn số liệu]` ở 4.4 nếu có số |

Chỉ dùng tên trường trong bảng này. Trường của style khác (`lead_message`, `body`, `left`, `right`, `timeline`…) không được vẽ, và bộ dựng cảnh báo kèm tên đúng.

`section_divider` lấy số phần từ `section`: ghi `3. Phương pháp` thì slide hiện số 3 lớn; `subtitle` là câu giới thiệu phần đó.

Bìa lấy thông tin từ `meta`: `presenter` (mỗi dòng dạng `Vai trò: Họ tên`, ngăn bằng `\n`, ví dụ `Người thực hiện: …\nNgười hướng dẫn: …`), `organization`, `subtitle`, `date_stamp` dạng `2026-12-29`. Bìa vẽ `images` nếu có, không thì `illustration`, không nữa thì họa tiết hình học. Template có ảnh bìa riêng thì dùng ảnh đó.

**Trường trong `table`**

| Trường | Ý nghĩa |
|---|---|
| `headers`, `rows` | Mọi hàng đủ số cột. Cột toàn số tự căn phải |
| `highlight_cells` | Ô mang màu nhấn: `[hàng, cột]`, đếm từ 0, không tính đầu bảng. Ví dụ `[[2, 1]]`. Ô ghi `?` tự được nhấn |
| `highlight_rows` | Cả hàng mang màu nhấn, nên chỉ một hàng. Ví dụ `[2]` |
| `bold_cells` | Ô in đậm: `[hàng, cột]`. Ví dụ `[[2, 1]]` |
| `total_row` | `true`: hàng cuối là tổng hoặc kết quả |

**Trường trong `chart`**

| Trường | Ý nghĩa |
|---|---|
| `type` | `column`, `bar`, `line`, `scatter`. Bỏ trống thì dùng cột; tên dài thì tự đổi sang cột ngang |
| `unit` | Tên độ đo và đơn vị, hiện phía trên biểu đồ |
| `better` | `up` hoặc `down`: cao hơn hay thấp hơn là tốt |
| `labels`, `values` | Một dãy số |
| `series` | Nhiều dãy: `[{"name": …, "values": […]}]`. Với `scatter` dùng `x` và `y` thay cho `values` |
| `highlight` | Tên nhãn hoặc tên dãy cần nhấn mạnh |
| `errors`, `error_label` | Khoảng sai số của từng giá trị và nghĩa của nó, ví dụ `± độ lệch chuẩn, 5 lần chạy`. Nhiều dãy thì `errors` nằm trong từng dãy |
| `number_format` | Khi cần giữ đúng số chữ số thập phân của nguồn, ví dụ `0.00` |
| `x_label` | Tên trục ngang |
| `x_log`, `y_log`, `lines` | Chỉ cho `scatter`: trục logarit, nối các điểm |

### 7.3. Trạng thái bàn giao

| Trạng thái | Điều kiện |
|---|---|
| **Hoàn chỉnh** | Mọi slide đạt 8.1, cả bộ đạt 8.2 |
| **Bản nháp** | Không có lỗi `CRITICAL`, nhưng còn điểm chưa đạt. Phải liệt kê từng điểm |
| **Chưa giao được** | Còn lỗi `CRITICAL`, hoặc thiếu nội dung phải hỏi |

Báo cáo bàn giao gồm sáu mục, bỏ mục nào trống: (1) trạng thái và lý do; (2) số "chưa đủ bằng chứng" đã bị loại; (3) mâu thuẫn trong báo cáo gốc; (4) phần thiếu cần người dùng bổ sung; (5) điều chưa kiểm tra được; (6) phần AI đã làm, để người dùng khai báo nếu trường yêu cầu.

## 8. Khi nào là xong

### 8.1. Một slide hoàn chỉnh

1. Viết được câu chính của slide trong một câu, và người xem nhận ra câu đó trong khoảng 5 giây.
2. Mọi số trên slide có trạng thái "đã xác minh" hoặc "chỉ trích dẫn", kèm điều kiện đo.
3. `source_citation` có khi có số liệu, bảng, biểu đồ, công thức hoặc hình lấy lại. Nội dung của người khác có `[n]` trên slide.
4. Tiêu đề không nói rộng hơn bằng chứng trên slide. `layout` khớp với loại nội dung, `composition` làm nổi đúng điều cần nhớ (design, mục 4).
5. Dùng cỡ chữ chuẩn (design, mục 2.1); chỗ nào phải xuống cỡ thấp nhất thì thử rút gọn trước. Không quá 110 từ, trang không trống, đủ nội dung bắt buộc của loại slide đó (design, 8.1). Chữ trong hình chép lại đọc được.
6. Có diễn giải đi cùng số liệu, bảng, biểu đồ. Trang công thức có nghĩa của mọi ký hiệu (design, 6.1). Có đúng một tiêu điểm. Giọng văn khách quan (design, mục 2.3).
7. Không tràn, không đè, không cụt chữ. Kiểm tra bằng ảnh xuất ra, không chỉ bằng code.
8. Bỏ slide này đi thì mạch lập luận bị hổng. Nếu không hổng, chuyển nó vào phụ lục hoặc xóa.

### 8.2. Cả bộ hoàn chỉnh

1. Đi theo trình tự ở design, mục 1.1. Chỉ đọc lần lượt các tiêu đề vẫn hiểu được lập luận.
2. Mỗi câu hỏi nghiên cứu có ít nhất một slide kết quả và một câu trả lời ở Kết luận.
3. Kết quả bất lợi và hạn chế trong nguồn có mặt ở phần chính.
4. Mọi `[n]` trên slide có trong Tài liệu tham khảo, và ngược lại. Đủ checklist trong file kiểu slide.
5. Cùng một đại lượng có cùng tên, ký hiệu, màu và số chữ số thập phân trên mọi slide.
6. Số slide hợp với thời lượng nói (design, mục 1). Nhịp bố cục đạt design, mục 4.5; diện mạo đúng mục 2 của file kiểu slide.
7. Mọi tiêu chí ở 8.3 từ 1 điểm trở lên; `evidence` và `data_honesty` phải đạt 2.

### 8.3. Chấm chất lượng

Truyền sáu tiêu chí này vào `judge_scores` của `compute_score()`. Bỏ trống thì phần này được 0 điểm và kết quả là `PENDING_JUDGE`.

| Tiêu chí | 0 | 1 | 2 |
|---|---|---|---|
| `argument` | Các slide rời rạc | Có mạch, còn bước nhảy | Câu hỏi → phương pháp → bằng chứng → trả lời liền mạch |
| `evidence` | Có nhận định không nguồn | Có nguồn nhưng chưa chỉ tới bảng hoặc mục | Mọi nhận định truy được tới vị trí cụ thể |
| `clarity` | Phải đọc notes mới hiểu | Hiểu được nhưng phải đọc hết chữ | Nhìn vào là thấy ý chính |
| `visual` | Lệch hàng, chật, hoặc toàn chữ | Gọn nhưng đều đều, slide nào cũng một kiểu | Bố cục phục vụ nội dung, có điểm nhấn rõ, slide đậm và thoáng xen nhau |
| `data_honesty` | Biểu đồ hoặc câu chữ gây hiểu sai | Đúng nhưng thiếu điều kiện hoặc trường hợp bất lợi | Đủ điều kiện, đủ trường hợp hòa và thua |
| `defense_ready` | Không trả lời được câu hỏi thường gặp | Có chuẩn bị nhưng thiếu số liệu | Có câu trả lời và số liệu dự phòng cho các câu hỏi khó |

Agent chấm sản phẩm của chính mình nên điểm này chỉ để tham khảo. Báo rõ là "tự chấm".

## 9. Hệ thống hiện làm được gì

Đã dựng thử và xem bằng PowerPoint ngày 31/12/2026: ba kiểu slide, mỗi kiểu không template và có template. `layouts/academic_defense.py` tự vẽ toàn bộ slide của style này.

### 9.1. Bộ dựng tự lo

- **Cỡ chữ và cỡ hình:** thử nhiều cách sắp xếp, chọn cách cho chữ lớn, hình lớn và trang đầy. Không vừa thì thu nhỏ để không tràn, **và luôn có cảnh báo**. Gặp cảnh báo này thì rút chữ hoặc tách slide.
- **Bố cục:** vẽ được mười hai `composition` (design, 4.4), tránh lặp lại bố cục vừa dùng. Mỗi kiểu slide có khung trang, bìa, màu và thứ tự bố cục riêng (YAML, `deck_types`). Cùng một nội dung, đổi `deck_type` thì ra một bộ khác hẳn.
- **Màu nền của trang** theo loại nội dung và theo phần của bài nói (design, 3.2).
- **Công thức:** sửa được trong PowerPoint. Tới 4 ký hiệu có đường nối cùng màu xuống lời giải nghĩa.
- **Hình minh họa:** mười hai loại, vẽ bằng khối của PowerPoint, có mô tả thay thế (design, 6.3). Số đánh trên hình bằng `marks` (design, 6.4).
- **Ảnh:** cắt viền trắng quanh ảnh, làm trong suốt nền trắng khi trang có màu, giữ đúng tỉ lệ.
- **Bảng, biểu đồ:** căn cột theo nội dung. Cột bắt đầu từ 0. Đường không bắt đầu từ 0 thì tự ghi chú.
- **Sửa được trong PowerPoint:** tiêu đề, chữ, bảng, biểu đồ, sơ đồ chuỗi bước, công thức, ký hiệu trong câu. Tiêu đề là ô tiêu đề thật. Font và màu được ghi vào theme của file.
- **Nguồn** của slide được chép vào ghi chú người nói. Slide Tài liệu tham khảo tự có thêm dòng "Hình trên slide: …" khi có hình lấy từ tài liệu.
- **Template của trường:** lấy màu của trường, giữ ảnh nền, chữ tránh hoa văn và logo (design, 4.6).
- **Bìa của `paper_review`** tự ghi "Trình bày bài báo", để không ai nhầm người trình bày với tác giả.
- Trường có dữ liệu mà không vẽ được thì nằm trong `warnings`.

### 9.2. Cảnh báo thường gặp

| Cảnh báo có chữ | Nghĩa là | Cách sửa |
|---|---|---|
| `deck_type … is missing or unknown` | Chưa chọn kiểu slide | Mục 1.1 |
| `shrunk to` | Chữ, bảng hoặc sơ đồ quá nhiều | Rút gọn, tách slide, đưa vào phụ lục |
| `NOT on the slide` | Có nội dung không được vẽ | Sửa dữ liệu theo lý do ghi kèm |
| `does not exist in this style` | Dùng tên trường của style khác | Đổi sang tên ghi trong cảnh báo |
| `title of … characters` | Tiêu đề quá dài (7.2) | Viết ngắn lại. Tiêu đề là một kết luận thì đặt `title_kind: "action_title"` |
| `… words, the limit is 110` | Slide quá nhiều chữ | Cắt bớt hoặc tách slide |
| `callout of … characters` | Câu chính quá hai dòng | Rút gọn |
| `meta.presenter is missing` | Bìa không cho biết ai trình bày | Hỏi người dùng, không tự điền |
| `missing meta.date_stamp` | Bìa đang ghi ngày dựng slide, không phải ngày trình bày | Hỏi người dùng ngày đúng |
| `the slide is empty` | Slide chỉ có tiêu đề | Bổ sung nội dung từ nguồn, hoặc xóa slide |
| `subtitle is NOT on the slide` | Slide nội dung có dòng phụ | Bỏ, hoặc chuyển điều kiện cần thiết vào một ý |
| `is not academic wording`, `the title is a question` | Giọng khẩu ngữ, chủ quan, hoặc tiêu đề là câu hỏi | Design, mục 2.3 |
| `is only in the notes` | Có nội dung của người khác nhưng trên slide không có `[n]` | Đặt `[n]` cạnh nội dung đó |
| `has no caption` | Hình thiếu mô tả cho trình đọc màn hình | Thêm `caption`; dòng này không hiện trên slide |
| `composition … does not suit this content`, `does not exist` | Bố cục không hợp với loại nội dung, hoặc sai tên | Chọn một tên ghi trong cảnh báo, hoặc bỏ trống |
| `tone … does not exist` | Sai tên | `plain`, `tint`, `sand` |
| `hint: content fills only …` | Slide còn trống | Thêm lý do, điều kiện, ví dụ từ báo cáo (design, 2.5), hoặc hình lớn hơn |
| `hint: the margin of the reader is empty` | `paper_review` chưa có ý nào ở lề | Thêm 1–2 `side_notes` |
| `hint: formula without symbols` | Công thức chưa giải nghĩa ký hiệu | Thêm `symbols` (design, 6.2). Công thức chỉ để nhắc lại thì giữ nguyên |
| `no line leads to it` | `symbol` không có trong công thức | Chép lại từng ký tự từ `math_latex` |
| `hint: slides … have the same composition and ground` | Trên 3 slide liền nhau giống nhau | Đổi `composition` hoặc `tone` (design, 4.5) |
| `hint: no slide stands out` | Cả bộ không có điểm dừng | Kết quả chính dùng `metrics`, kết luận dùng `statement` |
| `hint: … are text only` | Quá 1/3 slide chỉ có chữ | Thêm bằng chứng hoặc hình minh họa |
| `hint: … main slides explain a formula` | `research_talk` có quá nhiều công thức | Chuyển bớt vào phụ lục |
| `illustration … NOT on the slide` | Sai `type` hoặc thiếu dữ liệu | Sửa theo câu ghi kèm và design, 6.3 |
| `marks needs one {x, y}` | Số điểm không bằng số ý | Mỗi ý một điểm, giá trị 0–1 |
| `outside the table` | `highlight_cells`, `bold_cells` trỏ ra ngoài bảng | Đếm từ 0, không tính đầu bảng |
| `without explanation` | Bảng, biểu đồ, công thức đứng một mình | Thêm `**Kết quả:**`, `**Giải thích:**` từ báo cáo |
| `raw LaTeX left in text` | Công thức gõ như chữ, hoặc lệnh không hỗ trợ | Đặt giữa hai dấu `$`, hoặc đổi cách viết |
| `formula in text is only …pt` | Công thức nằm trong một ý quá hẹp nên bị thu nhỏ | Đưa thành `math_latex` của một slide riêng, hoặc viết ngắn lại |
| `formula is only …pt` | Công thức nhỏ hơn 26pt | Xuống dòng bằng `aligned`, hoặc tách |
| `without source_citation` | Có số liệu, công thức mà thiếu nguồn | Mục 4.4 |
| `cited but not in the references slide` | `[n]` không khớp danh sách | Sửa một trong hai phía |
| `blurry at this size` | Ảnh ít điểm ảnh so với cỡ trên slide | Xuất lại ảnh lớn hơn |
| `not found, or not a picture` | Sai đường dẫn, hoặc file không phải ảnh | Sửa đường dẫn. Chưa có ảnh thì bỏ khỏi slide |
| `template_pptx without template_profile` | Chưa phân tích template nên chưa biết vùng an toàn | Chạy `extract_template.py --inject-spec` |
| `the template has dark content slides` | Style này viết chữ tối | Xin bản template nền sáng |
| `in a paper_review` | Viết như thể bài báo là của mình | Đổi chủ ngữ thành tác giả |

### 9.3. Chưa làm được

| Việc | Hiện trạng | Agent phải làm |
|---|---|---|
| Lấy hình từ PDF, DOCX | Chưa có code | Dùng công cụ sẵn có, hoặc xin người dùng file ảnh |
| Sơ đồ không phải chuỗi bước (`diagram_*` khác `diagram_pipeline`, `diagram_timeline`) | Dùng bộ vẽ chung, chữ 9–14pt, có cảnh báo | Ưu tiên hình của báo cáo hoặc `diagram_pipeline` |
| Biểu đồ hộp, bản đồ nhiệt | Không vẽ | Dùng hình của báo cáo hoặc bảng |
| Hình minh họa ngoài mười hai loại ở design, 6.3 | Không vẽ | Dùng hình của báo cáo, hoặc `diagram_pipeline` |
| Đặt `marks` đúng chỗ | Bộ dựng không hiểu nội dung hình | Xem ảnh hình trước, dựng thử, xem lại rồi chỉnh toạ độ |
| Dấu thập phân trong biểu đồ | PowerPoint hiện `98.5` hay `98,5` theo cài đặt vùng của máy đang mở | Báo người dùng khi bàn giao, nếu slide tiếng Việt |
| Bản HTML | Chỉ là bản xem trước đơn giản: chưa vẽ `composition`, `tone`, `columns`, `milestones`, `symbols`, `metrics`, `side_notes`, `illustration`; chỉ dùng bảng màu chung | Giao `.pptx` |
| Kiểm tra số | `check_anti_fabrication.py` chỉ nhận nguồn dạng chữ (`.md`, `.txt`, `.csv`) và **không kiểm tra công thức** | Lưu phần chữ của báo cáo thành `.md` trước. Tự đối chiếu công thức và điều kiện đo |
| Nhãn đứng ngay trước số 100 | `check_anti_fabrication.py` hiểu `**Dữ liệu:** 100 lớp` là "×100" và báo lỗi | Đảo câu: `**Dữ liệu:** Còn 100 lớp` |
| Chấm bằng `check_slide_slop.py` | Còn báo nhầm hai lỗi với style này: `SLIDE-FONT-04` (so mọi chữ với một mức 20pt, trong khi tên phần và nhãn biểu đồ nhỏ hơn có chủ ý) và `SLIDE-CITE-07` (tìm nguồn trên slide, trong khi nguồn nằm ở ghi chú) | Xem từng lỗi, bỏ qua hai loại báo nhầm này và ghi rõ trong báo cáo bàn giao. Lỗi `CRITICAL` vẫn phải sửa |

Kiểm bộ dựng sau khi sửa code: `python skills/slide-slop/evals/academic_defense/verify_academic_defense.py`.

## 10. Đề xuất cần duyệt

| # | Đề xuất | Lý do | Ai quyết định |
|---|---|---|---|
| 1 | Đặt trục biểu đồ cột từ 0 trong `pptx_adapter.py` | `academic-defense` đã tự xử lý, các style khác vẫn còn lỗi | Người giữ `pptx_adapter.py` |
| 2 | `check_slide_slop.py`: đọc `font_pt` theo vai trò thay cho một `min_font_pt` chung, và tìm nguồn cả trong ghi chú khi `show_footer: false` | Đang trừ nhầm điểm của style này (mục 9.3) | M1 |
| 3 | Code đọc `.docx`, `.pdf` | Kết quả đang phụ thuộc vào công cụ AI. Cần thêm thư viện | Lead |
| 4 | Thêm "luận văn", "luận án", "thesis", "bài báo khoa học" vào `style_registry.yaml` | Router đang không nhận ra | Lead |
| 5 | Thêm `ACAD-01` đến `ACAD-10` vào `base_rules.yaml` | Để máy và người dùng chung một bộ mã | Lead |
| 6 | Trong `SKILL.md`: đổi `source_content` thành `target_path` | `request.schema.json` không có `source_content` | Lead |
