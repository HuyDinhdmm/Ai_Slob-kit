# Tiêu chuẩn thiết kế: `academic-defense`

> **Phụ trách:** M2 · **Cập nhật:** 31/12/2026 · Đọc cùng `academic_defense_spec.md` và `styles/academic-defense.yaml`

File này nói slide **phải trông và lập luận thế nào**, dùng chung cho cả ba kiểu slide. Phần riêng của từng kiểu (diện mạo, thứ tự slide, bố cục nào cho slide nào) nằm ở `profiles/<deck_type>.md`. Bộ dựng tự lo được phần nào thì xem spec, mục 9.

Ba câu hỏi để quyết định mọi lựa chọn thiết kế:

1. Người xem cần tin điều gì sau slide này?
2. Bằng chứng nào làm họ tin?
3. Cách trình bày nào giúp họ thấy bằng chứng đó nhanh nhất?

## 1. Mạch lập luận và cấu trúc nội dung

**Nguyên tắc:** bộ slide đi từ đầu đến cuối theo trình tự của một nghiên cứu. Khi bài gốc có thứ tự hợp lý thì giữ thứ tự đó.

### 1.1. Trình tự chuẩn

| Phần (`section`) | Vai trò | Tỷ lệ thời gian |
|---|---|---|
| 1. Giới thiệu | Bối cảnh → vấn đề → câu hỏi nghiên cứu | 10–15% |
| 2. Công trình liên quan | Đã có gì, còn thiếu gì, nghiên cứu này khác ở đâu | 5–10% |
| 3. Phương pháp | Ý tưởng → cách làm → dữ liệu, độ đo, điều kiện thực nghiệm | 25–30% |
| 4. Kết quả | Bằng chứng cho từng câu hỏi, theo thứ tự của báo cáo | 35–40% |
| 5. Thảo luận | Ý nghĩa, đóng góp, hạn chế, phạm vi áp dụng | 10% |
| 6. Kết luận | Trả lời câu hỏi nghiên cứu, hướng tiếp theo | 5% |
| Tài liệu tham khảo, Phụ lục | Tra cứu, trả lời câu hỏi | Không tính giờ |

- **"Công trình liên quan" đứng trước Phương pháp,** kể cả khi bài báo đặt nó gần cuối. Người nghe cần biết đã có gì mới hiểu được điểm mới. Phần này quá ngắn thì gộp vào Giới thiệu.
- **Trong phần Kết quả, giữ thứ tự của bài gốc.** Chỉ đổi khi slide trước dùng khái niệm mà slide sau mới giải thích.
- Phần nào báo cáo không có thì bỏ, và đánh số lại cho liền nhau.
- Tỷ lệ thời gian là gợi ý. Trường hoặc hội nghị có quy định riêng thì theo quy định đó.

Căn cứ: hướng dẫn của [Đại học Illinois](https://courses.physics.illinois.edu/PHYS496/sp2022/Lectures/JCTemplate.pdf) (vấn đề → công trình trước → điểm mới → phương pháp → kết quả → kết luận → nhận xét), [Đại học Cape Town](https://www.cs.uct.ac.za/mit_notes/research_methods/pdfs/chp17.pdf) (công trình liên quan trước phần của mình). Không có một chuẩn chung bắt buộc cho mọi trường. Riêng việc đặt Nhận xét vào Thảo luận, trước Kết luận, là lựa chọn của style này để buổi nói kết thúc ở câu trả lời.

### 1.2. Bắt buộc

- **Một slide, một ý chính, đủ chi tiết để tự hiểu.** Viết câu chính ra trước khi chọn bố cục. Cần hai câu chính thì tách hai slide. Quanh câu chính phải có lý do, điều kiện hoặc ví dụ (mục 2.5).
- **Nối câu hỏi với câu trả lời.** Mỗi câu hỏi nghiên cứu có slide kết quả riêng, và được nhắc lại bằng đúng từ ngữ đó ở Kết luận.
- **Đóng góp của người trình bày phải tách rõ** khỏi phần kế thừa từ người khác.
- **Thứ tự trong một slide:** tiêu đề → bằng chứng (hình, bảng, công thức) → diễn giải. Không có dòng phụ dưới tiêu đề, không có chú thích dưới hình (mục 2.2).
- **Đưa số ra thì phải giải thích.** Slide kết quả có hai hoặc ba ý có nhãn: `**Kết quả:**` là điều đo được, `**Giải thích:**` là lý do nguồn nêu, `**Hàm ý:**` là điều suy ra trong phạm vi của nguồn.
- **Lý do phải lấy từ báo cáo.** Báo cáo không nêu lý do thì bỏ ý "Giải thích" và ghi vào báo cáo bàn giao. Không tự nghĩ ra lý do.
- **Tổng quan trước, chi tiết sau.** Vẽ toàn cảnh phương pháp trước khi vào công thức.
- **Khái niệm mới phải được giải thích trước khi dùng.** Từ viết tắt ghi đầy đủ ở lần đầu.

### 1.3. Số slide chính theo thời lượng (kiểu `thesis_defense`; hai kiểu còn lại xem file kiểu slide)

| Thời gian nói | Slide nội dung (không tính bìa, mục lục, trang ngăn phần, cảm ơn, tài liệu tham khảo, phụ lục) |
|---|---|
| 10 phút | 8–10 |
| 15 phút | 11–14 |
| 20 phút | 14–18 |
| 30 phút trở lên | 18–25 |

### 1.4. Ngoại lệ

- Slide mục lục (`toc`): có với `thesis_defense`. Với `research_talk` chỉ dùng khi nói từ 20 phút. `paper_review` không cần. Nêu 3–6 phần chính, mỗi phần kèm một câu ngắn.
- Trang ngăn phần (`section_divider`): chỉ dùng khi nói từ 30 phút, hoặc người dùng yêu cầu. Bài ngắn thì dòng tên phần là đủ.
- Slide "Cảm ơn": chỉ dùng khi người dùng yêu cầu. Nên dừng ở Kết luận trong lúc hỏi đáp để hội đồng còn nhìn thấy nội dung.
- Báo cáo có cấu trúc riêng do trường quy định: theo trường.

### 1.5. Lỗi cần tránh

Chép nguyên đoạn văn từ báo cáo. Dành nhiều slide cho kiến thức nền hơn cho kết quả. Kể theo trình tự thời gian làm việc. Kết quả xuất hiện trước khi người xem biết độ đo là gì.

## 2. Chữ trên slide

**Nguyên tắc:** cỡ chữ cho biết mức quan trọng. Người ngồi cuối phòng vẫn đọc được mọi chữ trên slide.

### 2.1. Cỡ chữ của từng phần

**Bộ dựng tự chọn cỡ lớn nhất còn vừa trang.** Cỡ thấp nhất là giới hạn khi nội dung không thể rút gọn hoặc tách slide. Số nằm ở `font_pt` trong YAML.

| Phần | Lớn nhất (pt) | Thấp nhất (pt) | Kiểu |
|---|---|---|---|
| Tiêu đề slide, `thesis_defense` | 32 | 28 | Đậm |
| Tiêu đề slide, `research_talk` | 41 (một dòng) | 28 | Đậm |
| Tiêu đề slide, `paper_review` | 27, trong lề của người đọc | 21 | Đậm, tối đa 4 dòng |
| Tên phần, phía trên tiêu đề (`section`) | 24 | 16 | Đậm, một dòng, nhỏ hơn tiêu đề ít nhất 2pt. Tên dài thì tự nhỏ lại, nên đặt tên phần ngắn |
| Nội dung: ghi chú, hàng, bước, cột so sánh | 26 | 20 | Thường; nhãn đậm |
| Nội dung của slide chỉ có chữ và ít chữ | 30 | 28 | Tự phóng to để trang không trống |
| Ghi chú trong lề của người đọc (`paper_review`) | 22 | 18 | Thường; nhãn đậm |
| Dải câu chính (`callout`) | 22 | 18 | Đậm, trên mảng màu |
| Bảng trong phần chính | 28 | 18 | Đầu bảng và tên hàng đậm |
| Bảng trong phụ lục | 22 | 16 | Như trên |
| Nhãn, trục, chú giải của biểu đồ và hình minh họa | 20 | 16 | Thường; giá trị đậm |
| Công thức chính | 84 | 26 | Cambria Math |
| Số chính (`metrics`) | 110 | 60 | Đậm |
| Câu kết luận cả trang (`statement`) | 54 | 32 | Đậm |
| Tài liệu tham khảo | 24 | 16 | Thường |

- **Có template của trường thì chữ nội dung vẫn dùng 26 → 20.** Chỉ tiêu đề nhỏ hơn một chút (`thesis_defense` 29 → 25, `research_talk` 36 → 26, `paper_review` 25 → 19) để nằm gọn trong dải màu.
- Gặp cảnh báo `shrunk to` thì **rút gọn hoặc tách slide**, không giao bản đã bị thu nhỏ. Cỡ 24 là mức tối thiểu hội nghị [JSM](https://ww2.amstat.org/meetings/jsm/2025/presentationtips.cfm) yêu cầu cho nội dung; các con số còn lại là lựa chọn của style này.
- **Chữ nằm trong hình chép từ báo cáo** chỉ lớn lên khi hình lớn lên. Chữ trong hình còn nhỏ hơn khoảng 12pt thì: có số liệu → dựng lại bằng `chart`; hình nhiều khung → cắt lấy khung cần nói; còn lại → `composition: full` và nói tên trục trong `bullets`.

### 2.2. Những dòng không đưa lên slide

Slide của style này **không có chân slide**. Không có lựa chọn nào để bật lại các dòng sau:

| Dòng | Thay bằng |
|---|---|
| Dòng nguồn ở cuối slide | Ghi đủ ở `source_citation`; bộ dựng chuyển vào ghi chú người nói |
| Số trang | Không có. Khi nói hoặc trả lời, gọi tên mục: "mục 3", "Phụ lục B" |
| Dòng phụ dưới tiêu đề (`subtitle`) ở slide nội dung | Một ý có nhãn, tên trục hoặc đầu bảng. Chỉ bìa và trang ngăn phần có `subtitle` |
| Chú thích dưới hình | `caption` là mô tả cho trình đọc màn hình, không hiện. Slide có từ hai hình thì `caption` thành tên ngắn phía trên từng hình |
| Cột mục lục chạy dọc mép slide | Tên phần phía trên tiêu đề là đủ. Cột này chiếm chỗ của nội dung và lặp lại ở mọi trang |

Bỏ dòng nguồn **không có nghĩa là bỏ trích dẫn**: xem mục 7.

### 2.3. Giọng văn khách quan

Slide nêu điều đo được, phạm vi của nó và ai nói. Không nêu cảm nhận.

| Tránh | Nên dùng |
|---|---|
| Thấy gì | Kết quả |
| Vì sao | Giải thích (của tác giả) |
| Mấu chốt | Kết quả chính |
| Điểm mới | Đóng góp |
| Cách thường làm | Phương pháp tham chiếu |
| Là gì | Định nghĩa |
| Nếu chỉ nhớ một điều | Kết luận chính |
| Bài báo khác các bài trước ở đâu? | So sánh với công trình trước |
| Vượt trội, ấn tượng, đột phá, rất tốt | Con số, kèm điều kiện đo |
| Chứng minh rằng (khi chỉ có thực nghiệm) | Cho thấy, trong phạm vi… |

- **Tách ba loại nội dung bằng nhãn:** điều đo được (`Kết quả`), điều tác giả giải thích hoặc phỏng đoán (`Giải thích của tác giả`, `Giả thuyết`), điều người trình bày nhận xét (`Nhận xét`).
- Tiêu đề không đặt dạng câu hỏi. Câu hỏi nghiên cứu nằm trong nội dung slide thì được.
- Giữ đúng mức chắc chắn của nguồn: "có thể" không thành "là".
- Bộ dựng cảnh báo các từ thường gặp trong bảng trên. Nó không hiểu nghĩa câu, nên Agent vẫn phải đọc lại.

### 2.4. Quy tắc viết

**Bắt buộc**

- Một font duy nhất: Arial. Chỉ dùng hai độ đậm: thường và đậm.
- **Tiêu đề chủ đề** (`topic_title`): một dòng, tối đa 60 ký tự.
- **Tiêu đề kết luận** (`action_title`, dùng cho slide kết quả): một câu đủ chủ ngữ và vị ngữ, tối đa 90 ký tự, được xuống hai dòng.
- Cả bộ dùng chung một cỡ tiêu đề. Tiêu đề không có dấu chấm cuối.
- Mỗi ý có nhãn: `**Nhãn:** nội dung`. Nhãn 1–4 từ. Nội dung là câu ngắn đủ nghĩa, 10–25 từ. Tối đa 5 ý, không có ý con cấp hai.
- Căn trái mọi đoạn chữ. Khoảng cách dòng 1.0–1.15.
- In đậm tối đa 1 cụm từ trong mỗi ý, chỉ cho từ mang nghĩa chính.

**Ngoại lệ:** công thức dùng font toán học (Cambria Math). Chữ nghiêng chỉ dùng cho tên bài báo và tên biến. Bìa được xuống hai dòng.

**Lỗi cần tránh:** thu nhỏ chữ để nhét vừa; viết hoa toàn bộ cả câu; gạch chân; chép nguyên đoạn văn của báo cáo; một chữ rơi xuống dòng cuối.

### 2.5. Đủ chi tiết: slide phải tự giải thích được

Người xem mở lại file sau buổi nói vẫn phải hiểu slide. Slide chỉ có một hình và hai cụm từ là **chưa xong**.

| Loại slide | Số từ nên có | Ít nhất phải có |
|---|---|---|
| Có hình, bảng, biểu đồ | 35–60 | Bằng chứng và 2–3 ý: đọc hình thế nào, số nói gì, trong điều kiện nào |
| Công thức | 25–60 | Công thức thật lớn và nghĩa của **mọi** ký hiệu; thêm cách đọc hoặc một ví dụ số |
| Chỉ có chữ | 50–80 | 3–5 ý, mỗi ý có lý do hoặc ví dụ |
| Một đến bốn con số lớn | 35–60 | Con số, điều kiện đo, mốc so sánh, phạm vi |
| Kết luận | 45–75 | Câu trả lời, con số chính, giới hạn |

- **Giới hạn trên là 110 từ mỗi slide chính** (`max_words_per_slide`). Quá thì bộ dựng cảnh báo `the limit is 110`. Đếm mọi chữ trừ tên phần; ô bảng và chữ trong hình minh họa không đếm. Phụ lục và tài liệu tham khảo không đếm.
- **Trang đầy được đo bằng chiều cao, không bằng số từ.** Nội dung chiếm dưới 68% vùng dùng được thì bộ dựng nhắc `content fills only …`.
- **Mỗi ý trả lời hai câu:** *điều gì* và *vì sao*, hoặc *điều gì* và *trong điều kiện nào*. Ý chỉ có một danh từ thì chưa đủ.

| Thiếu | Đủ | Đã thêm gì |
|---|---|---|
| "**Dữ liệu:** Bộ X" | "**Dữ liệu:** Bộ X gồm 5,000 chuỗi, mỗi chuỗi 100 ngày, 5 đặc trưng" | Quy mô, cấu trúc |
| "**LSTM:** Ghi nhớ chuỗi" | "**LSTM:** Đọc chuỗi trạng thái đã qua và dự đoán trạng thái tiếp theo" | Đầu vào, việc làm, đầu ra |
| "**Kết quả:** Tốt hơn" | "**Kết quả:** RMSE giảm từ a xuống b trên tập kiểm thử" | Độ đo, hai giá trị, tập dữ liệu |
| "**Hạn chế:** Dữ liệu ít" | "**Hạn chế:** Chỉ thử trên một bộ dữ liệu, nên chưa biết kết quả ở vùng khí hậu khác" | Ảnh hưởng tới kết luận |
| "**Tiền xử lý:** Điền giá trị thiếu" | "**Tiền xử lý:** Điền tạm ô thiếu bằng trung bình có trọng số của các ngày gần đó, để mạng có đầu vào đầy đủ" | Cách làm, mục đích |

**Slide còn trống thì thêm theo thứ tự này,** lấy từ báo cáo, không tự nghĩ ra:

1. Lý do hoặc cơ chế mà báo cáo nêu.
2. Điều kiện: bộ dữ liệu, cấu hình, số lần chạy.
3. Một ví dụ số trong báo cáo, hoặc phép tính lại từ số của báo cáo (ghi "Ví dụ").
4. Một hình minh họa khái niệm (`illustration`, mục 6.3).
5. Vẫn trống thì gộp với slide bên cạnh. **Không** thêm câu chung chung như "Đây là hướng nghiên cứu quan trọng".

Số trong hai bảng trên chỉ là ví dụ về cách viết.

## 3. Màu sắc

**Nguyên tắc:** gam trung tính sáng nhưng **tương phản mạnh**. Màu làm bằng nền trang và mảng lớn, không làm bằng khung viền. Trên mỗi slide, mắt phải tới đúng một chỗ trước tiên.

### 3.1. Bảng màu của ba kiểu slide

| Tên trong YAML | Dùng cho | `thesis_defense` | `research_talk` | `paper_review` |
|---|---|---|---|---|
| `background` | Trang nền trắng (`tone: plain`) | `#FDFCF9` | `#FCFCF7` | `#FFFFFF` |
| `accent_tint` | Cả trang màu nhạt (`tone: tint`); lề của người đọc | `#DCE8F1` xanh nhạt | `#DBEAD6` lục nhạt | `#F7E1D5` hồng đất |
| `highlight_tint` | Cả trang màu cát (`tone: sand`) | `#F9E8C3` | `#FBE0CB` | `#D3EAE6` |
| `accent` | **Mảng đậm:** nửa trang, dải câu chính, đầu bảng, vòng số | `#2F6488` xanh lam | `#47754A` xanh lá | `#A0563A` đất nung |
| `highlight` | **Một chỗ cần nhìn trước:** ô bảng, cột chính của biểu đồ, vạch tiêu đề | `#E2B457` vàng đất | `#E8A06C` cam đào | `#77B5AD` xanh ngọc |
| `accent_soft`, `accent_mid` | Hình vẽ, cột biểu đồ không cần nhấn, đầu bước, đường kẻ hàng | `#6E9CBC`, `#AECBDF` | `#82AD7D`, `#AFCFA7` | `#D69C80`, `#EDC2AC` |
| `accent_ink`, `highlight_ink` | Nhãn và ký hiệu trên nền sáng | `#23557A`, `#78500E` | `#356238`, `#8A4313` | `#874327`, `#1C635D` |
| `key` | Nhãn trên mảng đậm | `#FFE2A0` | `#FFD9B8` | `#FFE0CF` |

Agent **không ghi mã màu** trong `slide_spec.json`. Muốn đổi màu trang thì dùng `tone` (3.2); muốn nhấn thì dùng `highlight` của từng loại nội dung (3.3).

### 3.2. `tone`: màu nền của cả trang

| `tone` | Nền | Hợp với |
|---|---|---|
| `plain` | Trắng ngà | Ảnh chụp, hình của báo cáo có nền trắng, bảng nhiều số |
| `tint` | Màu nhạt cùng gam với `accent` | Sơ đồ, ý tưởng, công thức |
| `sand` | Màu nhạt cùng gam với `highlight` | Công thức cốt lõi, con số chính, ví dụ |

Không ghi `tone` thì bộ dựng tự chọn:

- `thesis_defense`: trang công thức và trang số chính màu `sand`; hình `combine`, `curves`, `exchange` và chuỗi bước không có ghi chú màu `tint`; còn lại trắng.
- `research_talk`: **mỗi phần của bài nói một màu nền**, lần lượt `sand`, trắng, `tint`; trang công thức `tint`, trang số chính `sand`, trang chỉ có chữ màu trắng.
- `paper_review`: phần bên phải luôn trắng, vì màu đã nằm ở lề của người đọc. `tone` không có tác dụng.
- Phụ lục luôn trắng, trừ khi ghi `tone`. Template có khung riêng (mục 4.6) luôn trắng.

Ghi `tone` khi muốn đổi nhịp, ví dụ ba trang công thức `sand` liền nhau thì trang giữa ghi `tint`.

### 3.3. Một chỗ cần nhìn trước

| Nội dung | Cách nhấn | Thành |
|---|---|---|
| Bảng | `highlight_cells: [[1, 2]]`, hoặc `highlight_rows: [0]` | Ô hoặc hàng nền `highlight`, chữ đậm. Ô ghi `?` tự được nhấn |
| Biểu đồ | `highlight`: tên nhãn hoặc tên dãy | Cột `highlight`, các cột khác `accent_soft` |
| Chuỗi bước | `highlight: true` ở bước là đóng góp mới | Đầu bước nền `accent`, chữ trắng |
| Hình minh họa | `highlight: true` ở phần cần nhìn (mục 6.3) | Màu `highlight` |
| Con số | `metrics`, hoặc một ý chỉ có số: `**Còn lại:** 84%` | Chữ rất lớn |
| Câu cần nhớ | `callout` | Dải màu chạy hết bề ngang ở đáy trang |

Mỗi slide nhấn **một, nhiều nhất hai** chỗ. Bốn ô vàng trong một bảng thì không ô nào nổi.

### 3.4. Bắt buộc

- **Biểu đồ nhấn mạnh (mặc định):** thứ cần nhìn dùng `highlight`, mọi thứ còn lại dùng `accent_soft`. Các nhóm ngang hàng thì không ghi `highlight`, khi đó chúng cùng một màu.
- **Một đối tượng giữ một màu** trên cả bộ slide.
- Ý ngang hàng nhau thì bằng nhau: cùng cỡ chữ, cùng bề rộng cột. Không tô đậm riêng một cột để trang trí.
- Không dùng màu làm tín hiệu duy nhất. Luôn kèm nhãn chữ, vì có người khó phân biệt màu.
- Tương phản chữ và nền từ 4.5. Nhãn đậm từ 18pt trên mảng đậm từ 4.

**Ngoại lệ:** ảnh chụp và hình trong báo cáo giữ màu gốc.

### 3.5. Màu của trường

Có `template_pptx` hoặc `brand.palette_override: {"accent": "#…", "accent_secondary": "#…"}` thì **màu của trường thay cho màu của kiểu slide**. Bộ dựng lấy hai màu đó rồi tự tính cả bảng ở 3.1 theo cùng một công thức: màu chính quá nhạt thì làm đậm lên cho đủ tương phản, màu phụ quá tối thì làm sáng lên để đặt được chữ đen. Hai màu của trường gần giống nhau thì màu nhấn lấy của style.

**Lỗi cần tránh**

| Lỗi | Vì sao là slop | Thay bằng |
|---|---|---|
| Gradient, glow, đổ bóng | Trang trí, không mang nghĩa | Màu phẳng |
| Mỗi ý một khung, mỗi khung một màu | "Đóng khung" khắp trang, mắt không biết nhìn đâu | Chữ để thoáng, ngăn bằng vạch màu ngắn hoặc khoảng trắng |
| Nền xám, đen, hoặc màu trầm cho cả trang | Nặng, khó đọc khi phòng sáng | Ba nền ở 3.2; mảng đậm chỉ cho nửa trang hoặc trang kết luận |
| Chữ xám nhạt trên nền màu nhạt | Người ngồi xa không đọc được | Chữ `text` cho nội dung, `accent_ink` cho nhãn |
| Đỏ là xấu, xanh lá là tốt | Có người không phân biệt được | Mũi tên ↑ ↓ và chữ |

## 4. Bố cục

**Nguyên tắc:** mỗi slide là **một bằng chứng thật lớn và chữ để thoáng quanh nó**. Chọn theo hai bước: **nội dung** quyết định trường nào được ghi (4.2), **điều muốn người xem nhớ** quyết định `composition` (4.4).

### 4.1. Khung trang của ba kiểu slide (16:9, 13.333 × 7.5 in)

```text
 thesis_defense           research_talk            paper_review
 ┌────────────────────┐   ┌────────────────────┐   ┌──────┬─────────────┐
 │▌Tên phần           │   │ Tên phần           │   │██████│             │
 │▌Tiêu đề 32pt       │   │ TIÊU ĐỀ 41pt       │   │█Tiêu█│             │
 │                    │   │░░░░░░░░░░░░░░░░░░░░│   │█đề███│  BÀI BÁO:   │
 │  BẰNG CHỨNG   Ý 1  │   │░ BẰNG CHỨNG ░ Ý 1 ░│   │░░░░░░│  hình, bảng,│
 │               Ý 2  │   │░░░░░░░░░░░░░░ Ý 2 ░│   │░Lời ░│  công thức  │
 │████ callout ███████│   │▒▒▒▒ callout ▒▒▒▒▒▒▒│   │░đọc ░│▒▒ callout ▒▒│
 └────────────────────┘   └────────────────────┘   └──────┴─────────────┘
```

| Vùng | `thesis_defense` | `research_talk` | `paper_review` |
|---|---|---|---|
| Dấu hiệu | Vạch vàng ở mép trái, cao bằng tiêu đề | Tiêu đề rất lớn, cả trang đổi màu theo phần | Lề của người đọc rộng 4.17 in bên trái |
| Nội dung | Trái, phải 0.65; từ 1.44 đến 7.19 | Trái, phải 0.65; từ 1.58 đến 7.19 | Từ 4.58 đến 12.92; từ 0.35 đến 7.19 |
| `callout` | Dải `accent` hết bề ngang, cao 0.81 (hai dòng: 0.98) | Dải `highlight`; trên nền `sand` là `accent` | Dải `highlight` ở phần bên phải |

Vị trí tiêu đề do bộ dựng giữ cố định. Lật slide mà tiêu đề nhảy chỗ là lỗi.

### 4.2. Chọn nội dung cho slide

Tìm dòng **đầu tiên** khớp với câu chính của slide. `layout` là tên loại slide; bộ dựng nhìn vào **các trường có dữ liệu** để vẽ.

| Mã | Câu chính là… | `layout` và trường đi kèm |
|---|---|---|
| B1 | Một đến bốn con số quan trọng | `hero_metric` kèm `metrics` và 2–3 ý có nhãn |
| B1b | Một con số có bối cảnh so sánh | `metric_chart`: `chart` và `hero_metric` |
| B2 | So sánh độ lớn, xu hướng | `chart` |
| B3 | Cần giá trị chính xác, hoặc nhiều độ đo | `table` |
| B4 | Ý nghĩa của công thức | `two_col`: `math_latex` và `symbols` (mục 6.1) |
| B4b | Công thức áp dụng vào số cụ thể | `two_col`: `table`, `chart` hoặc `illustration` kèm `math_latex` |
| B5 | Cách một hệ thống hoạt động | `diagram_pipeline` nếu là chuỗi 2–8 bước (nên 3–5); hai, ba khối trao đổi với nhau: `illustration` `exchange`; còn lại `images` của báo cáo |
| B6 | Hai, ba phương án khác nhau ở đâu | `two_col` kèm `columns`, hoặc `table` |
| B6b | Trước và sau, cũ và mới | `as_is_to_be` kèm `columns` |
| B7 | Một khái niệm hoặc bối cảnh | `bullets` kèm `images` của báo cáo, hoặc kèm `illustration` (mục 6.3) |
| B8 | 2–5 ý ngang hàng (đóng góp, hạn chế) | `cards` |
| B9 | Câu hỏi và câu trả lời | `qa` |
| B10 | Chỉ có chữ, không thể vẽ | `bullets`, 3–5 ý |
| B11 | Việc diễn ra theo thời gian | `milestone_timeline` kèm `milestones` |

`toc`, `section_divider`, `references` có bố cục riêng. Mọi ý viết dạng `**Nhãn:** Nội dung`, viết hoa chữ đầu của nội dung.

**Hai bằng chứng trên một slide** chỉ khi chúng nói cùng một điều: bảng số và công thức tính ra nó, hình của bài và biểu đồ dựng lại, tỉ lệ chia dữ liệu và biểu đồ tỉ lệ thiếu. Bộ dựng tự xếp chồng hoặc xếp cạnh nhau, cách nào cho chữ và hình lớn hơn thì lấy. Từ ba bằng chứng trở lên thì tách slide; riêng `images` được tới 3 hình.

### 4.3. Hình và biểu đồ phải lớn

Bộ dựng thử tám mức cỡ cho bằng chứng và lấy mức lớn nhất mà chữ vẫn từ 20pt. Viền trắng quanh ảnh được cắt trước khi đặt. Agent giúp hình lớn hơn bằng cách:

| Muốn | Làm |
|---|---|
| Hình ngang lớn hơn | `composition: full`, 2 ý, không `callout` |
| Hình đứng hoặc vuông lớn hơn | `margin`, 2 ý ngắn |
| Biểu đồ có chữ to | Dựng bằng `chart` thay cho ảnh chụp biểu đồ, khi báo cáo có số |
| Hình của báo cáo nhiều khung | Cắt thành file riêng lấy đúng khung cần nói, hoặc tách thành hai slide |
| Không bị mờ | Lấy ảnh gốc rộng từ 1600 px. Dưới 80 dpi thì bộ dựng cảnh báo `blurry` |

### 4.4. Chọn `composition`: mười hai cách sắp xếp

`composition` là một trường của slide trong `slide_spec.json`. **Không ghi thì bộ dựng tự chọn:** nó thử lần lượt các bố cục theo thứ tự của kiểu slide trong YAML, chấm theo cỡ chữ, diện tích hình và độ đầy của trang, và tránh lặp lại bố cục vừa dùng. Agent chỉ ghi khi muốn một điểm nhấn cụ thể, thường là `spotlight`, `statement`, `mirror`, `numbered`, `pillars`.

`█` mảng đậm · `▒` mảng nhấn · `━` vạch màu ngắn phía trên ghi chú.

```text
 margin                  mirror                  full                    spotlight
 ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐  ┌───────────┬────────┐
 │ Tiêu đề            │  │ Tiêu đề            │  │ Tiêu đề            │  │ Tiêu đề   │████████│
 │ ┌──────────┐ Ý 1   │  │ Ý 1   ┌──────────┐ │  │ ┌────────────────┐ │  │           │█Ý 1████│
 │ │  BẰNG    │ …     │  │ …     │  BẰNG    │ │  │ │   BẰNG CHỨNG   │ │  │   BẰNG    │█…██████│
 │ │  CHỨNG   │       │  │       │  CHỨNG   │ │  │ └────────────────┘ │  │   CHỨNG   │████████│
 │ │          │ Ý 2   │  │ Ý 2   │          │ │  │ ━━━━━━   ━━━━━━    │  │           │█Ý 2████│
 │ └──────────┘ …     │  │ …     └──────────┘ │  │ Ý 1 …    Ý 2 …     │  │           │█…██████│
 └────────────────────┘  └────────────────────┘  └────────────────────┘  └───────────┴────────┘
 anatomy                 metrics                 ledger                  numbered
 ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐
 │ Tiêu đề            │  │ Tiêu đề            │  │ Tiêu đề            │  │ Tiêu đề            │
 │   γ·A + (1−γ)·B    │  │ 0.49     0.31      │  │ Nhãn 1   Nội dung  │  │ (1) Nhãn 1         │
 │   │  │     │       │  │ độ đo 1  độ đo 2   │  │ ────────────────── │  │     Nội dung       │
 │  ┌┘  │     └──┐    │  │ công thức nhỏ      │  │ Nhãn 2   Nội dung  │  │ (2) Nhãn 2         │
 │  γ   A        B    │  │ ━━━━━━   ━━━━━━    │  │ ────────────────── │  │     Nội dung       │
 │ nghĩa nghĩa  nghĩa │  │ Ý 1 …    Ý 2 …     │  │ Nhãn 3   Nội dung  │  │ (3) Nhãn 3 …       │
 └────────────────────┘  └────────────────────┘  └────────────────────┘  └────────────────────┘
 pillars                 stairs                  versus                  statement
 ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐
 │ Tiêu đề            │  │ Tiêu đề            │  │ Tiêu đề            │  │████████████████████│
 │ ━━━━   ━━━━   ━━━━ │  │ ▷B1▷ ▶B2▶ ▷B3▷     │  │ ██ Cũ ███ ▒▒ Mới ▒▒│  │█ MỘT CÂU RẤT TO, ██│
 │ Ý 1    Ý 2    Ý 3  │  │ làm  làm  làm      │  │ · ý       · ý      │  │█ CỤM CHÍNH ▒▒▒▒ ███│
 │ …      …      …    │  │ gì   gì   gì       │  │ · ý       · ý      │  │████████████████████│
 │                    │  │ ━━━━━━   ━━━━━━    │  │ ━━━━━━   ━━━━━━    │  │█Ý 1 ███Ý 2 ███Ý 3 █│
 │                    │  │ Ý 1 …    Ý 2 …     │  │ Ý 1 …    Ý 2 …     │  │█…   ███…   ███…   █│
 └────────────────────┘  └────────────────────┘  └────────────────────┘  └────────────────────┘
```

| `composition` | Dùng được khi slide có | Dùng khi | Không dùng khi |
|---|---|---|---|
| `margin` | Hình, bảng, biểu đồ, hình minh họa, công thức, số | Bằng chứng vuông hoặc đứng, 2–3 ý. Bố cục thường dùng nhất | Hình rất ngang |
| `mirror` | Hình, bảng, biểu đồ, hình minh họa | Như `margin`, chữ bên trái. Đổi nhịp sau hai slide `margin`, hoặc người nghe cần đọc giải thích trước khi nhìn hình | |
| `full` | Mọi bằng chứng | Hình ngang, bảng nhiều cột, hai bằng chứng trên một slide | Trên 4 ý |
| `spotlight` | Hình, bảng, biểu đồ, hình minh họa, công thức | **Ví dụ có số**, kết quả cần dừng lại lâu. Nửa trang bên phải là mảng đậm chứa ý | Hai slide liền nhau; ý dài trên 30 từ |
| `anatomy` | `math_latex` và `symbols` | Trang công thức: đường nối dẫn từ từng ký hiệu xuống nghĩa của nó | Chưa có `symbols` |
| `metrics` | `metrics` hoặc `hero_metric` | Kết quả chính là 1–4 con số | |
| `ledger` | Các ý có nhãn; hoặc bằng chứng nhỏ kèm ý | Định nghĩa bài toán, hạn chế, tóm tắt: nhãn bên trái, nội dung bên phải | Các ý cần so theo chiều ngang |
| `numbered` | Chỉ có chữ | Câu hỏi nghiên cứu, câu hỏi thảo luận, các ý có thứ tự | Ý không có thứ tự và không cần gọi tên bằng số |
| `pillars` | Các ý có nhãn; hoặc bằng chứng kèm ý | 2–4 thành phần ngang hàng, mỗi cột một thành phần | Trên 4 ý |
| `stairs` | `stages`, `milestones` | Chuỗi bước. Trang trống nhiều thì bộ dựng tự chuyển sang xếp dọc | |
| `versus` | `columns` | Trước và sau, đóng góp và hạn chế, 2–3 phương án | Các bên không cùng loại |
| `statement` | `callout` và ý | Kết luận: một câu lớn trên nền đậm, cụm trong `**…**` có nền màu nhấn. Dùng 1 lần mỗi bộ | Có hình, bảng; câu dài hơn 25 từ |

- `paper_review` đưa ý vào lề của người đọc, nên `margin`, `mirror`, `spotlight` đều thành `full` ở phần bên phải.
- Slide tên "Kết luận", có `callout` và không quá 3 ý thì tự thành `statement`.
- Ghi một bố cục không hợp với nội dung thì có cảnh báo `does not suit this content` kèm các tên dùng được. Bố cục hợp nhưng không đủ chỗ thì bộ dựng lấy bố cục khác.

```json
{"section": "4. Kết quả", "layout": "chart", "composition": "spotlight",
 "title": "…", "title_kind": "action_title",
 "chart": {"…": "…"}, "bullets": ["**Kết quả:** …", "**Giải thích:** …"]}
```

### 4.5. Nhịp của cả bộ

| Quy tắc | Cách làm |
|---|---|
| Không quá 3 slide liền nhau cùng `composition` và cùng nền | Đổi `tone`, hoặc `margin` → `mirror` → `full` |
| Mỗi phần chính có một điểm dừng | `spotlight` cho ví dụ, `metrics` cho kết quả, `statement` cho kết luận |
| Không quá **1/3** slide chính chỉ có chữ | Thay bằng `illustration`, `table`, `stages` |
| `research_talk`: trang công thức không quá **1/4** số slide chính | Giữ công thức cần để hiểu điểm mới, còn lại vào phụ lục |
| Sau trang công thức là trang ví dụ | `anatomy` → `spotlight` với đúng công thức đó thay số |
| Câu hỏi nghiên cứu và Kết luận nối được với nhau | Cùng nhãn `Câu hỏi 1`, `Câu hỏi 2`, cùng thứ tự |

Đổi bố cục vì nội dung khác, không đổi chỉ để cho khác. Chuỗi slide so sánh trực tiếp (ba bộ dữ liệu, cùng một biểu đồ) thì giữ nguyên.

| Đơn điệu | Có điểm nhấn |
|---|---|
| Mọi slide: hình bên trái, chữ bên phải, nền trắng | `margin` → `anatomy` nền `sand` → `spotlight` cho ví dụ → `full` |
| Ba công thức liền nhau | Công thức → ví dụ số → công thức tiếp theo |
| Đóng góp viết thành 4 gạch đầu dòng | `pillars` hoặc `ledger`, mỗi đóng góp có nhãn và bằng chứng |
| Kết quả chính nằm trong một câu | `metrics`: con số 80–110pt, kèm điều kiện đo |
| Kết luận là danh sách ý | `statement`: một câu trả lời, ba ý ngắn bên dưới |

### 4.6. Khi giữ template của trường

Nội dung, bố cục và cỡ chữ giữ nguyên; chỉ khung và màu đổi theo trường.

| Template | Bộ dựng làm |
|---|---|
| Ảnh nền có một vùng trống lớn (thường gặp nhất) | Mọi trang giữ ảnh, phủ màu `tone` rất nhạt. `thesis_defense` có dải tiêu đề đậm trên cùng; `paper_review` có cột tiêu đề đậm bên trái, nằm **dưới** hoa văn của trường; nửa trang của `spotlight` dùng `accent_mid` với chữ đen; `callout` thành dải bo tròn nằm cạnh hoa văn |
| Có đầu trang, chân trang hoặc khung riêng | Mọi thứ nằm trong vùng an toàn, nền trắng, không chạm mép |
| Trắng, chỉ có font và màu | Như không có template, dùng màu của trường |

Bìa, trang ngăn phần và trang kết luận lấy ảnh của template nếu có; chữ đặt vào chỗ trống nhất của ảnh. Template nền tối không hợp với style này: có cảnh báo, và nên xin bản nền sáng.

**Lỗi cần tránh:** thu nhỏ nội dung vì có template; đè chữ lên logo hoặc hoa văn; tự vẽ lại logo.

## 5. Biểu đồ và bảng

**Nguyên tắc:** người xem phải rút ra được đúng kết luận mà số liệu cho phép, không hơn.

### 5.1. Chọn dạng

| Cần cho thấy | Dạng |
|---|---|
| So sánh các mô hình trên một độ đo | Cột ngang, xếp giảm dần |
| Thay đổi theo tham số có thứ tự, từ 4 điểm trở lên | Đường |
| Thay đổi theo tham số, 2–3 điểm | Cột đứng, giữ thứ tự tham số |
| Đánh đổi giữa hai đại lượng | Điểm phân tán |
| Kết quả qua nhiều lần chạy | Cột hoặc đường kèm khoảng sai số. Chỉ khi nguồn có dữ liệu |
| Ma trận nhầm lẫn | Hình lấy từ báo cáo, hoặc bảng các cặp hay nhầm nhất |
| Nhiều độ đo, hoặc khác biệt dưới 2% chiều dài trục | **Bảng** |
| Một con số | Số nổi bật kèm bối cảnh so sánh |

Không dùng: biểu đồ 3D, biểu đồ tròn, hai trục tung, radar.

### 5.2. Biểu đồ: bắt buộc

- **Cột luôn bắt đầu từ 0.** Đường được bắt đầu khác 0, nhưng phải có dòng "Trục tung không bắt đầu từ 0".
- Có tên độ đo, đơn vị, bộ dữ liệu và chiều tốt: "recall@20 ↑", "RMSE ↓".
- Tối đa 8 cột hoặc 4 đường. Nhiều hơn thì chọn lọc theo 5.4.
- Ghi giá trị trực tiếp lên cột; khi đó bỏ đường lưới. Nhiều điểm thì chỉ ghi điểm đầu, cuối và điểm được nhắc tới.
- Từ hai dãy trở lên thì có chú giải. Dãy được nhấn mạnh dùng màu nhấn, các dãy còn lại phân biệt bằng nét liền và nét đứt.
- Nguồn có độ lệch chuẩn thì vẽ khoảng sai số và ghi rõ đó là gì.

### 5.3. Bảng: bắt buộc

- Phần chính tối đa 7 hàng × 7 cột, chưa tính đầu bảng. Bảng lớn hơn đưa vào phụ lục.
- Số nằm giữa cột, chữ căn trái. Cùng một cột có cùng số chữ số thập phân **như trong nguồn**.
- Đơn vị và chiều tốt đặt ở đầu cột hoặc tên hàng, không lặp lại trong ô.
- Giá trị tốt nhất in đậm (`bold_cells`). Bằng nhau thì in đậm cả hai.
- **Ô cần nhìn trước** đặt vào `highlight_cells`, hoặc cả hàng vào `highlight_rows`. Một, hai ô mỗi bảng: giá trị mà tiêu đề nhắc tới.
- Hàng cuối là tổng hoặc kết quả thì ghi `total_row: true`.
- Dữ liệu thiếu ghi `?`: bộ dựng tự nhấn ô đó.
- Bộ dựng vẽ đầu bảng là dải đậm, giữa hai hàng là một đường mảnh, không kẻ khung.

### 5.4. Trung thực với số liệu

- Cắt bớt hàng thì ghi rõ: "5/12 mô hình, đầy đủ ở Phụ lục A".
- **Không được bỏ hàng có kết quả bằng hoặc tốt hơn phương pháp đề xuất.**
- Chỉ so sánh các số cùng bộ dữ liệu, độ đo, cách chia dữ liệu. Khác điều kiện thì ghi rõ hoặc không so.
- Chỉ viết "có ý nghĩa thống kê" khi nguồn có kiểm định.
- Khác biệt nhỏ và không có kiểm định thì viết "gần bằng", không viết "tốt hơn".

### 5.5. Độ tin cậy của thực nghiệm

Hội đồng và người cùng ngành thường hỏi bốn điều này. Tìm trong báo cáo cho mỗi kết quả chính:

1. Chạy bao nhiêu lần?
2. `±` là độ lệch chuẩn (SD) hay sai số chuẩn (SE)?
3. Có kiểm định thống kê không, tên là gì?
4. Mô hình so sánh được chạy lại, hay chép số từ bài khác?

Báo cáo có thì ghi cạnh số liệu. **Không có thì ghi vào báo cáo bàn giao, không tự thêm.** Khi chỉ có một lần chạy, chênh lệch nhỏ viết là "gần bằng".

**Lỗi cần tránh:** cắt trục cột; tô đậm mọi số; dán ảnh chụp bảng; để người xem tự tìm kết luận; vẽ xu hướng từ 2 điểm.

## 6. Nội dung toán học và hình minh họa

**Nguyên tắc:** công thức có mặt để giải thích phương pháp, không để tạo cảm giác phức tạp. Người xem phải hiểu nó *làm gì* trước khi đọc từng ký hiệu. Slide chỉ có công thức và một câu là **chưa xong**.

### 6.1. Một trang công thức gồm những gì

Trang công thức có **công thức rất lớn** (tới 84pt) và đường nối dẫn từ từng ký hiệu xuống nghĩa của nó.

| Phần | Ghi ở trường | Ví dụ cách viết |
|---|---|---|
| 1. Công thức làm gì | `title` | "Trọng số lớp tỷ lệ nghịch với số ảnh" |
| 2. Công thức | `math_latex` | |
| 3. Nghĩa của **mọi** ký hiệu mới | `symbols` | `n_c`: số ảnh của lớp $c$ trong tập huấn luyện |
| 4. Cách đọc thành lời, hoặc điều rút ra | `callout`, hoặc `bullets`: `**Cách đọc:** …` | "Lớp càng ít ảnh thì mỗi ảnh của lớp đó càng nặng trong hàm mất mát" |
| 5. Ví dụ số nhỏ | **Slide ngay sau**, `spotlight`; ngắn thì một ý `**Ví dụ:** …` | "$N = 1000$, $K = 10$: lớp có 50 ảnh nhận $w_c = 2$, lớp có 200 ảnh nhận $w_c = 0.5$" |

Có thể thêm ý `**Vai trò:**` (vì sao phương pháp cần bước này) hoặc `**Điều kiện:**` (khi nào công thức dùng được). Số công thức trong nguồn ghi ở `source_citation`.

- **Ví dụ số** lấy từ báo cáo, hoặc tính từ công thức với số nhỏ tự đặt và ghi rõ nhãn "Ví dụ". Tự tính thì ghi phép tính trong `speaker_notes`. Không để người xem nhầm nó là kết quả thực nghiệm.
- Mỗi slide một công thức chính, tối đa hai nếu công thức sau suy ra từ công thức trước (dùng `aligned`).
- Ký hiệu giống hệt báo cáo và thống nhất trên cả bộ slide. Vector, ma trận in đậm nếu báo cáo in đậm.
- Công thức trên slide sửa được trong PowerPoint. Ảnh PNG 300 DPI chỉ để dự phòng. Cỡ thấp nhất 26pt.
- Sau khi dựng, so công thức trên slide với công thức gốc: chỉ số trên, chỉ số dưới, dấu mũ, giới hạn tổng, dấu trừ.

### 6.2. `symbols`: giải nghĩa từng ký hiệu

```json
{"section": "3. Phương pháp", "layout": "two_col", "composition": "anatomy",
 "title": "…", "math_latex": "w_c = \\frac{N}{K \\, n_c}",
 "symbols": [{"symbol": "w_c", "meaning": "trọng số của lớp $c$ trong hàm mất mát"},
             {"symbol": "N", "meaning": "tổng số ảnh huấn luyện"},
             {"symbol": "K", "meaning": "số lớp"}, {"symbol": "n_c", "meaning": "số ảnh của lớp $c$"}],
 "callout": "Lớp càng ít ảnh thì mỗi ảnh càng nặng", "source_citation": "Báo cáo, công thức (5)"}
```

- `symbol` là LaTeX, **không** có dấu `$`, viết giống hệt trong `math_latex` để bộ dựng tìm được. Khác một ký tự thì có cảnh báo `no line leads to it`.
- `symbol` có thể là **cả một cụm**: `(1-\\gamma)\\,\\boldsymbol{\\mu}` chỉ một đường nối tới cả cụm. Cụm dài thì ghi thêm `shown_as`: chữ ngắn hơn đứng trên lời giải nghĩa.
- **Tới 4 ký hiệu thì có đường nối**, mỗi ký hiệu một màu ở cả công thức và lời giải nghĩa. Từ 5 đến 8 ký hiệu thì thành danh sách hai cột, không có đường nối. Nhiều hơn thì tách công thức.
- `meaning` nói **nghĩa trong bài toán**, không chỉ đọc tên: "mặt nạ: 1 nếu có quan sát, 0 nếu thiếu", không viết "biến mặt nạ". Có đơn vị hoặc khoảng giá trị thì ghi. 5–14 từ.

### 6.3. `illustration`: vẽ ý tưởng khi báo cáo không có hình

Dùng cho khái niệm khó hình dung bằng chữ. Bộ dựng vẽ bằng khối của PowerPoint nên sửa được.

| `type` | Cho thấy | Trường |
|---|---|---|
| `distributions` | Các phân phối nằm đâu, một giá trị rơi vào đâu | `curves`: 1–3 đường `{label, mean, sd, weight, highlight}`; hoặc `panels`: tối đa 3 ô `{title, curves}`; `marker`: `{x, label}`; `unit`; `sum: false` để không vẽ đường tổng |
| `mixtures` | Cùng một hỗn hợp thay đổi qua các thời điểm | `columns`: 2–5 thời điểm; `rows`: 1–3 hàng `{name, weights}`, mỗi thời điểm một danh sách 1–3 trọng số |
| `combine` | Hai ý tưởng ghép thành một | `parts`: đúng 3 phần `{name, text, sketch}` theo thứ tự A, B, kết quả; `sketch`: `mixture`, `mixtures`, `chain`, `curve`, `bars` |
| `curves` | Hình dạng của hàm, hoặc đường qua vài điểm | `panels`: 1–3 ô `{title, function, low, high}` hoặc `{title, points: [{x, y}]}`; `function`: `sigmoid`, `tanh`, `relu`, `exp_decay`, `gaussian`, `log` |
| `series` | Chuỗi thời gian có chỗ thiếu và phần phải dự báo | `rows`: 1–4 hàng `{name, values}` (`null` khi thiếu) hoặc `{name, missing}`; `past_label`, `future_label`: tên hai đoạn; `forecast: false` để bỏ phần dự báo |
| `arcs` | Các giá trị ở gần góp vào một giá trị cần tính | `nodes`: 3–7 nút `{name, label, weight}`, một nút có `target: true` |
| `grid` | Dữ liệu nào có, dữ liệu nào thiếu | `rows` 1–7 tên, `columns` 2–12 tên, `cells`: mỗi hàng một danh sách, ô thiếu ghi `null`; `legend`: `{observed, missing}` |
| `exchange` | Hai, ba khối trao đổi gì với nhau | `blocks`: `{name, detail, input, output, highlight}`; `links`: `{from, to, label}` giữa hai khối cạnh nhau, đếm từ 0 |
| `shift` | Cùng các nhóm, trước và sau một bước | `labels` 2–6 tên; `before`, `after`: `{label, values}` |
| `proportion` | Một tổng thể được chia thế nào | `unit`; `parts` 2–5 phần `{label, value, highlight}` |
| `ranges` | Dải giá trị đã thử, từ nhỏ nhất đến lớn nhất | `rows`: 1–5 hàng `{name, low, high, low_label, high_label}`; `ticks`: `{value, label}`. Tự dùng thang log khi dải trên 100 lần |
| `circles` | So độ lớn của 2–4 đại lượng | `items`: `{name, value, label}`; **diện tích** tỉ lệ với `value` |

```json
"illustration": {"type": "series", "note": "Minh họa, không phải số đo",
  "rows": [{"name": "Nhiệt độ", "missing": [4, 9]}, {"name": "Độ ẩm", "values": [80, null, 84, 82]}],
  "past_label": "Quá khứ, có chỗ thiếu", "future_label": "Cần dự báo"}
```

- **`note` bắt buộc khi hình không phải số thật:** ghi "Ví dụ minh họa: …". Số thật thì lấy từ báo cáo và ghi `source_citation`.
- Chỉ dùng khi hình **trả lời được câu "nó hoạt động thế nào?"**. Không dùng để lấp chỗ trống.
- Hình của báo cáo đã rõ thì dùng hình của báo cáo.
- Trên bìa, `illustration` là hình trang trí. Dùng được mọi loại ở trên và thêm `waves` (các đường cong mềm), `lines` (các đường dốc xuống). Không ghi thì bộ dựng vẽ họa tiết hình học.

### 6.4. `marks`: đánh số lên hình

Hình nhiều phần thì đánh số để lời giải thích chỉ đúng chỗ. `marks` là một trường của slide, mỗi ý một điểm, cùng thứ tự với `bullets`; `x`, `y` từ 0 đến 1, tính từ góc trái trên của hình.

```json
"images": [{"path": "…/lstm.png", "caption": "…"}],
"marks": [{"x": 0.24, "y": 0.47}, {"x": 0.37, "y": 0.45}, {"x": 0.66, "y": 0.42}],
"bullets": ["**Cổng quên:** …", "**Cổng vào:** …", "**Cổng ra:** …"]
```

Đặt điểm vào khoảng trống cạnh phần cần nói, không che chữ. Phải xem ảnh slide sau khi dựng để chỉnh lại toạ độ.

### 6.5. Viết LaTeX, thuật toán, chứng minh

- Dùng được: `\mathbf`, `\bm`, `\boldsymbol`, `\mathcal`, `\mathbb`, `\text`, `\textbf`, `\operatorname`, `\hat`, `\frac`, `\tfrac`, `\sum`, `\left( \right)`, `\lVert`, `\underbrace`.
- Ma trận, hệ, nhiều dòng: đặt trong `pmatrix`, `cases`, `aligned`. Không để `\\` đứng ngoài các khối này.
- Không dùng được: `\xrightarrow`, `\cancel`, `\newcommand` và một số ký hiệu hiếm. Chương trình sẽ báo tên lệnh bị lỗi.
- Gặp lệnh không dùng được thì đổi sang cách viết khác **cùng nghĩa**. Không có thì cắt ảnh từ báo cáo. **Không sửa toán học để dựng cho được.**
- **Ký hiệu trong câu chữ:** đặt giữa hai dấu `$`, ví dụ `$\alpha_N$`. Dùng được trong tiêu đề, `bullets`, `callout`, ô bảng. Số tiền như `$5` vẫn là chữ thường.
- **Thuật toán:** tối đa 8 bước, mỗi bước một dòng, đánh số. Chỉ rõ đầu vào, đầu ra và **bước nào là đóng góp mới**. Mã giả đầy đủ đưa vào phụ lục.
- **Chứng minh:** phần chính chỉ nêu định lý, điều kiện, ý tưởng trong 2–3 bước.

**Ngoại lệ:** slide phụ lục được bỏ ví dụ, nhưng vẫn phải giải thích ký hiệu.

**Lỗi cần tránh**

| Lỗi | Sửa |
|---|---|
| Công thức và một câu "Đây là công thức cập nhật trọng số" | Đủ các phần ở 6.1 |
| Ký hiệu nhồi vào một ý: "$N$: số ảnh; $K$: số lớp; $n_c$: …" | Mỗi ký hiệu một mục trong `symbols` |
| `meaning`: "tham số gamma" | "hệ số cân bằng giữa phần động và phần tĩnh, từ 0 đến 1" |
| Bốn slide công thức liền nhau | Giữ công thức cần để hiểu điểm mới, còn lại vào phụ lục |
| Gõ `e_u` hoặc LaTeX ngoài dấu `$` trong ô chữ | `$e_u$` |

## 7. Trích dẫn và bằng chứng

**Nguyên tắc:** người xem biết điều này của ai; người trình bày biết nó nằm ở đâu. Slide chỉ cần phần đầu, ghi chú giữ phần sau.

| Ở đâu | Ghi gì |
|---|---|
| Trên slide | `[n]` ngắn ngay cạnh nội dung lấy của người khác: trong tiêu đề, gạch đầu dòng hoặc ô bảng |
| `source_citation` (vào ghi chú người nói) | Vị trí cụ thể: `Báo cáo, Bảng 4.2` · `Kaplan và cộng sự [1], Hình 6` · `Tính từ [2], Bảng 4` |
| Slide Tài liệu tham khảo | Danh sách đầy đủ. Bộ dựng tự thêm một dòng ghi hình nào lấy từ tài liệu nào |

**Bắt buộc**

- **Không ghi số trang** trong trích dẫn. Dùng số hình, bảng, công thức hoặc mục, vì số trang đổi theo phiên bản.
- Hình, bảng, số của người khác luôn phải có `[n]` nhìn thấy được. Thiếu thì bộ dựng cảnh báo `only in the notes`. Với `paper_review`, bài đang trình bày là `[1]`, đã có tên ở bìa nên không phải lặp lại trên từng slide.
- Nói về việc của người khác thì chủ ngữ là họ: "Các tác giả đề xuất", không viết "chúng tôi".
- Slide Tài liệu tham khảo chỉ gồm các mục có `[n]`, giữ đúng số thứ tự trong báo cáo. Mỗi mục có tác giả, tên bài, nơi công bố, năm, DOI hoặc arXiv **nếu báo cáo có**.
- Dùng một kiểu trích dẫn thống nhất, theo kiểu của báo cáo.

Căn cứ: [ANU](https://www.anu.edu.au/students/academic-skills/research-writing/presentations/structure) yêu cầu ghi nhận hình và số liệu của người khác, trích dẫn trên slide viết ngắn, và có slide danh sách tài liệu ở cuối.

**Lỗi cần tránh:** "theo nhiều nghiên cứu"; dán nguyên danh sách 40 tài liệu; URL trần; dùng hình của người khác mà cả bộ slide không ghi ở đâu.

## 8. Thiết kế từng loại slide

Cột "Bố cục" dùng mã ở 4.2; `composition` cho từng slide xem file kiểu slide. Báo cáo không có nội dung cho loại nào thì bỏ loại đó (spec, mục 2.4).

| Slide | Trả lời câu hỏi | Bố cục | Lỗi hay gặp |
|---|---|---|---|
| **Bìa** | Đề tài gì, của ai? | Riêng của từng kiểu (file kiểu slide, mục 2) | Quá nhiều logo, tự đặt lại tên đề tài |
| **Mục lục** | Buổi nói gồm những phần nào? | Riêng (`toc`) | Liệt kê mọi mục con |
| **Giới thiệu** | Vấn đề gì, quan trọng với ai? | B7 | Mở đầu chung chung như "Ngày nay…" |
| **Khoảng trống nghiên cứu** | Cách hiện có còn thiếu gì? | B6, B6b, hoặc B3 | Chê công trình khác mà không có nguồn; tự nghĩ ra khoảng trống |
| **Mục tiêu, câu hỏi nghiên cứu** | Bài này sẽ trả lời gì? | B8 hoặc B9 | Mục tiêu là việc làm ("tìm hiểu…") thay vì câu hỏi |
| **Tổng quan phương pháp** | Ý tưởng chính là gì? | B5 | Sơ đồ quá 7 khối; không chỉ ra phần mới |
| **Công thức, thuật toán** | Bước then chốt làm gì? | B4, mục 6 | Chép cả trang suy dẫn |
| **Thiết lập thực nghiệm** | Vì sao kết quả đáng tin? | B3 | Liệt kê mọi tham số; dùng độ đo mà không giải thích |
| **Kết quả chính** | Câu hỏi 1 được trả lời thế nào? | B1, B2, B3 | Tiêu đề "Kết quả"; chỉ đưa số mà không nói rút ra gì |
| **Kết quả so sánh, bóc tách** | Hơn ở đâu, nhờ thành phần nào? | B3, B2 | Chỉ khoe chỗ thắng |
| **Thảo luận** | Vì sao, và có nghĩa gì? | B6, B7 | Lặp lại số; suy đoán như sự thật |
| **Hạn chế** | Kết quả không áp dụng được ở đâu? | B8, B6 | "Do thời gian có hạn…"; giấu xuống phụ lục |
| **Kết luận** | Câu hỏi được trả lời ra sao? | B9 | Đưa ra thông tin mới; chỉ kể việc đã làm |
| **Tài liệu tham khảo** | Nguồn ở đâu? | B10 | Danh sách không khớp `[n]` |
| **Phụ lục** | Nếu bị hỏi thêm thì sao? | B3, B4 | Đổ mọi thứ còn thừa vào |

### 8.1. Nội dung phải có trên từng loại slide

Đủ mọi mục ở cột "Bắt buộc" rồi mới tới cột "Nên thêm". Báo cáo không có mục nào thì bỏ mục đó và ghi vào báo cáo bàn giao.

| Slide | Bắt buộc | Nên thêm để đủ chi tiết |
|---|---|---|
| **Bìa** | Tên đề tài đầy đủ, người trình bày, ngày | Giảng viên, đơn vị |
| **Mục lục** | 3–6 phần, tên trùng với `section` | Mỗi phần một câu 5–10 từ nói phần đó trả lời gì |
| **Giới thiệu** | Một tình huống cụ thể; đầu vào và đầu ra của bài toán | Nguyên nhân của khó khăn, hệ quả nếu không giải quyết, một ví dụ có số |
| **Khoảng trống** | Hướng đã có kèm `[n]`; điểm chưa giải quyết | Hệ quả của điểm đó, hướng của bài này |
| **Câu hỏi nghiên cứu** | 1–3 câu hỏi có đánh số, trả lời được bằng bằng chứng | Mỗi câu ghi đo bằng độ đo nào, trên dữ liệu nào |
| **Ý tưởng, thành phần** | Tên từng thành phần và việc nó làm | Đầu vào, đầu ra của từng thành phần; vì sao cần kết hợp |
| **Tổng quan phương pháp** | Chuỗi bước có đầu vào, đầu ra; phần mới đặt `highlight` | Mỗi bước một `detail` 6–14 từ: nhận gì, làm gì, đưa ra gì |
| **Công thức** | Các phần ở mục 6.1, và một slide ví dụ thay số ngay sau | Vai trò trong phương pháp, khi nào công thức không dùng được |
| **Thiết lập thực nghiệm** | Dữ liệu và quy mô, cách chia, độ đo, mô hình so sánh | Tỉ lệ thiếu, cấu hình ảnh hưởng kết quả, số lần chạy |
| **Kết quả chính** | Tiêu đề là kết luận kèm phạm vi; bằng chứng; **Giải thích** hoặc **Hàm ý** | Mức chênh so với mốc, điều kiện đo, trường hợp ngoại lệ |
| **So sánh, bóc tách** | Đủ mô hình so sánh, gồm trường hợp hòa và thua | Thành phần nào tạo ra khác biệt, bao nhiêu |
| **Thảo luận** | Giải thích có trong báo cáo | Trường hợp không như mong đợi |
| **Hạn chế** | 1–4 hạn chế, mỗi cái kèm **ảnh hưởng tới kết luận** | Hướng xử lý mà báo cáo nêu |
| **Kết luận** | Từng câu hỏi kèm câu trả lời và một con số | Giới hạn của kết luận, hướng tiếp theo nối với một hạn chế |
| **Phụ lục** | Một việc mỗi slide: bảng đầy đủ, ví dụ tính tay, cấu hình, câu hỏi dự đoán | Một ý nói cách đọc bảng |

### 8.2. Tiêu đề

**Tiêu đề slide kết quả là một kết luận có phạm vi**, và đặt `title_kind: "action_title"`. Người nghe nhớ một câu kết luận kèm bằng chứng tốt hơn một nhãn chủ đề kèm gạch đầu dòng. Tiêu đề **không được nói rộng hơn bằng chứng trên chính slide đó**: biểu đồ chỉ có một cấu hình thì tiêu đề không được viết "ở cả ba cấu hình".

| Loại slide | Chưa tốt | Tốt hơn | Vì sao |
|---|---|---|---|
| Kết quả | "Kết quả thực nghiệm" | "Mô hình A hơn B ở cả ba cấu hình (tập X)" | Nói được kết luận và phạm vi |
| Kết quả hòa | "Mô hình A vượt trội" | "Trên tập Y, A chỉ ngang B về F1" | Đúng với số liệu |
| Khái niệm | "LSTM" | "LSTM ghi nhớ lịch sử của chuỗi" | Nói vai trò trong bài |
| Công thức | "Công thức (5)" | "Trọng số lớp tỷ lệ nghịch với số ảnh" | Nói công thức làm gì |
| Phương pháp | "Kiến trúc" | "Ba khối của mô hình đề xuất" | Biết kiến trúc của cái gì |
| Ví dụ | "Ví dụ" | "Ví dụ: lớp 50 ảnh nặng gấp bốn lớp 200 ảnh" | Thấy ngay kết quả của ví dụ |

## 9. Thống nhất nhưng không đơn điệu

| Giữ cố định trên cả bộ | Được thay đổi theo nội dung |
|---|---|
| Vị trí tên phần, tiêu đề | `layout` và `composition` |
| Font, cỡ chữ theo vai trò, bảng màu, nghĩa của màu nhấn | Màu nền của trang (`tone`) |
| Kiểu bảng, kiểu biểu đồ, kiểu bước trong sơ đồ | Loại bằng chứng: hình, bảng, công thức, số lớn, hình minh họa |
| Tên, ký hiệu, màu của từng đối tượng | Mức dày hay thoáng |

Nhịp của bố cục: mục 4.5. Thêm hai điều:

- Slide chỉ có chữ không đứng liền nhau.
- Slide mang kết quả quan trọng nhất phải có điểm nhấn mạnh nhất: `metrics` khi là con số, `spotlight` khi là bảng hoặc biểu đồ.

**Lỗi cần tránh:** mỗi biểu đồ một kiểu; đổi màu của cùng một đối tượng; thêm biểu tượng, ảnh minh họa chung chung.

### Xem lại cả bộ trước khi giao

1. Ghép ảnh mọi slide thành một trang. Có slide nào lạc kiểu, hoặc một dãy slide trông giống hệt nhau không?
2. Thu ảnh còn khoảng 1/4. Còn đọc được tiêu đề và thấy **một** tiêu điểm trên mỗi slide không? Có slide nào gần như trống không?
3. Đọc riêng các tiêu đề. Có thành một lập luận không?
4. Chuyển ảnh sang đen trắng. Biểu đồ còn phân biệt được không?

## 10. Lời nói và hỏi đáp

**Nguyên tắc:** slide là bằng chứng, lời nói là lập luận. Chữ trên slide không lặp lại lời nói.

### 10.1. `speaker_notes` của mỗi slide chính

```text
[Nói] 2–4 câu nói thành lời: ý chính, chỉ vào đâu trên slide, câu nối sang slide sau.
[Thời gian] 1:00
[Nguồn số liệu]
(mỗi số một dòng, cách ghi ở spec, mục 4.4)
```

- Lời nói chỉ dùng nội dung có trong báo cáo, theo đúng quy tắc chống bịa như chữ trên slide.
- Mỗi slide từ 0:30 đến 2:00. Tổng thời gian không vượt thời lượng, và chừa lại khoảng 10%.
- Slide bìa, phụ lục và tài liệu tham khảo không cần `[Thời gian]`.

### 10.2. Hỏi đáp

- Mỗi hạn chế, mỗi lựa chọn thiết kế, mỗi kết quả sát nhau thường sinh ra một câu hỏi. Với `thesis_defense` thì nên có slide `qa` trong phụ lục (cách lập: `profiles/thesis_defense.md`, mục 5).
- Câu trả lời lấy từ báo cáo và chỉ tới slide có bằng chứng. Gọi bằng tên mục (`mục 2`, `Phụ lục B`), **không ghi số slide**, vì số đổi khi thêm bớt slide.
- Câu hỏi mà báo cáo không trả lời được thì ghi vào báo cáo bàn giao. **Không soạn câu trả lời thay người trình bày.**

## 11. Để ai cũng đọc được

- Mỗi slide có tiêu đề thật và không trùng nhau, vì trình đọc màn hình đi theo tiêu đề. Bộ dựng tự đặt.
- Mỗi hình cần `caption`: loại hình, hai trục, xu hướng chính. Bộ dựng dùng nó làm mô tả thay thế (alt text), không hiện trên slide.
- Khi nói, đọc thành lời nội dung chính của hình, vì có người không nhìn rõ.
- Màu không phải tín hiệu duy nhất (mục 3).
