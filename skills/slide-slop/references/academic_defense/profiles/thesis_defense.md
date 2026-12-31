# Kiểu slide: Bảo vệ công trình (`thesis_defense`)

> **Đọc cùng:** [academic_defense_spec.md](../academic_defense_spec.md), [academic_defense_design.md](../academic_defense_design.md)
> **Dùng cho:** bảo vệ đồ án, khóa luận, luận văn, luận án; báo cáo môn học có chấm điểm
> **Người nghe:** hội đồng. Họ đã có báo cáo, sẽ hỏi lại và cho điểm

## 1. Nguyên tắc

- **Chứng minh mình đã làm và hiểu việc mình làm.** Mỗi lựa chọn quan trọng (dữ liệu, mô hình, độ đo, ngưỡng) đi kèm một lý do lấy từ báo cáo.
- **Tách rõ phần mình làm** với phần dùng lại của người khác. Đề tài nhóm thì nêu ai làm phần nào, nếu báo cáo có ghi.
- **Mỗi câu hỏi nghiên cứu có một đường đi khép kín:** câu hỏi → slide kết quả → câu trả lời ở Kết luận, dùng cùng một từ ngữ.
- **Nói hạn chế trước khi bị hỏi.** Hạn chế nằm ở phần chính, kèm ảnh hưởng tới kết luận, không giấu xuống phụ lục.
- **Slide phải đứng được một mình.** Hội đồng mở lại slide lúc hỏi đáp; slide chỉ có từ khóa thì không trả lời được.
- **Nên có phụ lục** để trả lời câu hỏi. Bộ dựng nhắc khi thiếu.
- **Quy định của trường đứng trước file này.** Hỏi thời lượng, số slide, mẫu slide trước khi làm.

## 2. Diện mạo: trang trắng ngà, tiêu đề có vạch vàng, ví dụ nằm trên nửa trang đậm

Hội đồng vừa nghe vừa lật báo cáo, nên slide phải **chặt chẽ, đọc được từ xa** và tách rõ đâu là lý thuyết, đâu là ví dụ.

| Thành phần | Thiết kế |
|---|---|
| Màu | Xanh lam và vàng đất trên nền trắng ngà. Trang công thức và trang số chính nền màu cát |
| Bìa | Trái: trường và ngày, tên đề tài, vạch vàng rồi tới người thực hiện, người hướng dẫn. Phải: mảng xanh có hình trang trí (`illustration` `waves`, `lines`, hoặc ảnh của đề tài) |
| Tiêu đề | 32pt, vạch vàng ở mép trái cao bằng tiêu đề. Tên phần 24pt phía trên, trùng với mục lục |
| Dấu hiệu nhận biết | **`spotlight`: nửa trang bên phải là mảng xanh đậm** chứa lời giải thích. Dùng cho **ví dụ có số**, để hội đồng nhận ra ngay "đây là ví dụ" |
| Bố cục thường dùng | `margin` cho hình và bảng, `anatomy` cho công thức, `stairs` cho chuỗi bước, `metrics` cho kết quả |
| Câu chính (`callout`) | Dải xanh đậm hết bề ngang ở đáy trang |
| Độ dày | 40–80 từ mỗi slide. Hội đồng đọc kỹ, nên đủ lý do và điều kiện |
| Có template của trường | Dải tiêu đề đậm trên cùng theo màu của trường, ảnh nền giữ nguyên (design, 4.6) |

## 3. Luồng slide (nói 15 phút, 11–14 slide nội dung)

Cột `composition` ghi "tự chọn" thì để trống trong spec.

| # | Slide | `layout` · `composition` | Nội dung phải có |
|---|---|---|---|
| 1 | Bìa | `cover` | Tên đề tài đúng như báo cáo. `meta.presenter`: `Người thực hiện: …\nNgười hướng dẫn: …` |
| 2 | Mục lục | `toc` | 3–6 phần, tên trùng với `section`. Mỗi phần một câu 5–12 từ: phần đó trả lời gì |
| 3 | Bài toán | `bullets` kèm `table`, `images` hoặc `illustration` · `spotlight` hoặc tự chọn | Tình huống cụ thể nhìn thấy được; **Đầu vào**, **Yêu cầu**, **Đầu ra**; vì sao khó |
| 4 | Câu hỏi nghiên cứu | `qa` · `numbered` | `**Câu hỏi 1:** …`: hỏi gì, đo bằng độ đo nào, trên dữ liệu nào |
| 5 | Công trình liên quan | `as_is_to_be` · `versus`; từ 3 công trình thì `table` · `full` | Trái: cách hiện có kèm `[n]` và điểm còn thiếu. Phải: hướng của đề tài. `bullets`: hệ quả của điểm thiếu |
| 6 | Phương pháp, toàn cảnh | `diagram_pipeline` · `stairs` | 3–5 bước, mỗi `detail` 6–14 từ. Bước là đóng góp đặt `highlight: true`. Hai ý ở dưới: phần nào tự làm, phần nào dùng lại |
| 7 | Phương pháp, phần then chốt (2–3 cặp slide) | Công thức: `two_col` · `anatomy`. Ngay sau là ví dụ: `table`, `chart` hoặc `illustration` · `spotlight` | Công thức và nghĩa của mọi ký hiệu (design, 6.1); ví dụ thay số vào đúng công thức đó |
| 8 | Thiết lập thực nghiệm | `table` · tự chọn, hoặc `illustration` `proportion` kèm `chart` | Dữ liệu và quy mô, cách chia, độ đo, mô hình so sánh, cấu hình; **Lý do** của cách chia hoặc cách lọc |
| 9 | Kết quả chính | Con số: `hero_metric` kèm `metrics`. Bảng, biểu đồ: `table`, `chart` · `spotlight` | Bằng chứng, **Giải thích**, **Phạm vi**. Trả lời Câu hỏi 1 |
| 10 | Kết quả còn lại (2–3 slide) | `table`, `chart` · `margin`, `mirror`, `full` luân phiên | Mỗi câu hỏi ít nhất một slide, gồm cả chỗ hòa và thua |
| 11 | Đóng góp và hạn chế | `two_col` kèm `columns` · `versus`; chỉ có hạn chế thì `cards` · `ledger` | Trái: đóng góp, mỗi cái kèm bằng chứng. Phải: hạn chế, mỗi cái kèm ảnh hưởng |
| 12 | Kết luận | `bullets` có `callout` · `statement`, hoặc `qa` · `numbered` | Từng câu hỏi kèm câu trả lời và một con số. Để slide này trên màn hình khi hỏi đáp |
| 13 | Tài liệu tham khảo, phụ lục | `references`, `table`, `qa` | Không tính giờ. Bảng đầy đủ, ví dụ tính tay, cấu hình, câu hỏi dự đoán |

**Đổi mục 4–10 theo loại đề tài:**

| Loại đề tài | Thay đổi |
|---|---|
| Nghiên cứu, thực nghiệm | Giữ như bảng trên |
| Xây dựng hệ thống | Câu hỏi → yêu cầu đo được. Phương pháp → kiến trúc, luồng dữ liệu, lý do chọn công nghệ. Kết quả → ảnh giao diện thật có `marks`, kết quả kiểm thử, yêu cầu nào đạt và chưa đạt |
| Lý thuyết | Phương pháp → định nghĩa, giả thiết. Kết quả → định lý, ý chính của chứng minh, một ví dụ nhỏ. Chứng minh đầy đủ ở phụ lục |

## 4. Cách viết

Giọng của người đã làm và chịu trách nhiệm về từng con số: khẳng định vừa đủ bằng chứng, nêu lý do cho lựa chọn, nói thẳng giới hạn. Số và tên trong các bảng dưới chỉ là ví dụ về cách viết.

### 4.1. Theo từng loại slide

| Slide | Tránh | Nên dùng | Vì sao |
|---|---|---|---|
| **Bài toán** | "Ngày nay, AI phát triển rất mạnh" | "**Đầu vào:** Ảnh chữ viết tay 96x96, một chữ mỗi ảnh. **Khó khăn:** Nhiều chữ chỉ khác nhau một nét" | Vào thẳng bài toán, có đầu vào và chỗ khó |
| **Câu hỏi** | "Tìm hiểu về học sâu" (việc đã làm) | "**Câu hỏi 1:** Mô hình nhỏ đạt macro F1 thế nào so với mô hình lớn, trên cùng tập kiểm thử?" | Trả lời được bằng một con số |
| **Công trình liên quan** | "Các nghiên cứu trước còn nhiều hạn chế" | "[3] cần dữ liệu đầy đủ ở mọi thời điểm, nên không dùng được khi cảm biến mất tín hiệu" | Nói rõ của ai, thiếu gì, dẫn tới điều gì |
| **Lựa chọn thiết kế** | "Chúng em dùng mô hình A" | "**Lý do chọn A:** Ít tham số nhất trong ba mô hình đạt yêu cầu tốc độ" | Hội đồng luôn hỏi "vì sao chọn cái này" |
| **Phần tự làm** | "Hệ thống gồm 4 khối" | "**Tự xây dựng:** Khối lọc và khối chấm điểm. **Dùng lại:** Mô hình nhận dạng của [2], không huấn luyện lại" | Tách công sức của mình |
| **Công thức** | "Đây là công thức trọng số lớp" | "**Cách đọc:** Lớp càng ít ảnh thì mỗi ảnh càng nặng. **Ví dụ:** Lớp có 50 ảnh nặng gấp bốn lớp có 200 ảnh" | Người nghe hiểu mà không cần tự dịch ký hiệu |
| **Thiết lập** | "Chia dữ liệu 70/15/15" | "**Cách chia:** 70% huấn luyện, 15% kiểm định, 15% kiểm thử, giữ nguyên tỷ lệ lớp ở cả ba tập để so sánh công bằng" | Có cả cách làm và lý do |
| **Kết quả** | "Kết quả thực nghiệm" (tiêu đề) | "Mô hình A đạt F1 cao hơn B trên tập X, nhưng huấn luyện lâu hơn" | Tiêu đề là kết luận, nêu cả mặt bất lợi |
| **Diễn giải** | Bảng kết quả đứng một mình | Bảng, kèm "**Giải thích:** Đường nối tắt giúp gradient truyền qua nhiều lớp" và "**Hàm ý:** A phù hợp khi đủ tài nguyên tính toán" | Hội đồng cần thấy người làm hiểu kết quả |
| **Kết quả sát nhau** | "A vượt trội so với B" | "A hơn B 0.2 điểm phần trăm, một lần chạy, nên coi là gần bằng" | Không nói quá bằng chứng |
| **Hệ thống** | "Hệ thống hoạt động tốt" | "Đạt 8/10 yêu cầu. Chưa đạt: thời gian phản hồi khi trên 100 người dùng, xuất báo cáo PDF" | Kiểm tra được |
| **Hạn chế** | "Do thời gian có hạn nên còn thiếu sót" | "Chỉ thử trên một tập dữ liệu, nên chưa biết kết quả ở tập khác" | Nói rõ ảnh hưởng tới kết luận |
| **Hướng tiếp theo** | "Sẽ cải tiến mô hình trong tương lai" | "Thử thêm hai tập dữ liệu để kiểm tra kết luận về độ chính xác" | Nối với một hạn chế đã nêu |
| **Kết luận** | "Đề tài đã hoàn thành các mục tiêu đề ra" | "**Câu hỏi 1:** Mô hình nhỏ đạt 98.3, mô hình lớn 98.5 macro F1, chênh 0.2 điểm" | Trả lời đúng câu đã hỏi, bằng số |

### 4.2. Nhãn nên dùng

| Muốn nói | Nhãn |
|---|---|
| Bài toán | `Đầu vào`, `Yêu cầu`, `Đầu ra`, `Nguyên nhân`, `Hệ quả` |
| Phương pháp | `Lý do chọn`, `Tự xây dựng`, `Dùng lại`, `Cơ chế`, `Vai trò`, `Cách đọc`, `Ví dụ` |
| Thực nghiệm | `Dữ liệu`, `Cách chia`, `Độ đo`, `Điều kiện`, `Cấu hình` |
| Kết quả | `Kết quả`, `Giải thích`, `Hàm ý`, `Phạm vi`, `Ngoại lệ` |
| Kết luận | `Câu hỏi 1`, `Câu hỏi 2`, `Hạn chế`, `Hướng tiếp theo` |

Không dùng nhãn chung chung: `Nội dung`, `Thông tin`, `Lưu ý`, `Điểm nổi bật`.

### 4.3. Khuôn câu

Điền bằng nội dung của báo cáo. Thiếu một chỗ trống thì bỏ phần đó, không tự điền.

- Kết quả: `[Mô hình] đạt [giá trị] [độ đo] trên [tập], [cao/thấp] hơn [mô hình so sánh] [mức chênh]`
- Giải thích: `[Cơ chế] nên [hệ quả quan sát được]`
- Hàm ý: `Trong [điều kiện], nên chọn [phương án] vì [lý do]`
- Hạn chế: `Chỉ [phạm vi đã làm], nên chưa biết [điều chưa kết luận được]`
- Lý do chọn: `Chọn [phương án] vì [tiêu chí], dù [điểm yếu]`

### 4.4. Lời nói (`speaker_notes`)

Slide giữ con số và lý do; lời nói kể đường đi. Mở đầu bằng câu nối với slide trước, chỉ vào chỗ được nhấn trước tiên, kết thúc bằng câu dẫn sang slide sau. Xưng hô theo người dùng yêu cầu; không rõ thì "em" khi nói, còn trên slide không xưng hô.

| Tránh | Nên dùng |
|---|---|
| Đọc lại các ý trên slide | "Bảng này trả lời câu hỏi thứ nhất. Mời thầy cô nhìn ô màu vàng: chênh lệch chỉ là …" |
| "Như thầy cô thấy trên slide" | "Cột bên phải cho biết vì sao: …" |

## 5. Chuẩn bị hỏi đáp

Lập một slide phụ lục `qa` với 3–5 câu hỏi. Tìm câu hỏi ở bốn chỗ:

1. Mỗi hạn chế trong báo cáo.
2. Mỗi lựa chọn thiết kế: vì sao dùng dữ liệu, mô hình, độ đo, ngưỡng này.
3. Mỗi kết quả sát nhau, thua, hoặc chỉ chạy một lần.
4. Mỗi con số khác nhau giữa hai chỗ trong báo cáo.

Câu trả lời **lấy từ báo cáo** và nêu tên mục hoặc phụ lục có bằng chứng (không ghi số slide). Báo cáo không có câu trả lời thì không đưa câu hỏi đó lên slide, mà ghi vào báo cáo bàn giao để người trình bày tự chuẩn bị.

| Tránh | Nên dùng |
|---|---|
| "**Vì sao dùng macro F1?** Vì phổ biến" | "**Vì sao dùng macro F1?** Dữ liệu lệch lớp; macro F1 tính các lớp như nhau, accuracy thì nghiêng về lớp nhiều ảnh (mục 4)" |

## 6. Kiểm trước khi giao

**Nội dung**

- [ ] Mỗi câu hỏi nghiên cứu có slide kết quả và có câu trả lời ở Kết luận, cùng từ ngữ?
- [ ] Mỗi lựa chọn quan trọng có lý do, và lý do đó có trong báo cáo?
- [ ] Phần tự làm và phần dùng lại được tách rõ?
- [ ] Mỗi slide công thức có đủ `symbols`, và có ví dụ số ngay sau?
- [ ] Hạn chế nằm ở phần chính và nói rõ ảnh hưởng?
- [ ] Không slide chính nào chỉ có từ khóa, không còn gợi ý `content fills only`?

**Hình thức**

- [ ] Tên phần trên slide trùng với mục lục?
- [ ] Các ví dụ có số nằm trên `spotlight`, kết luận là `statement`? Không quá 3 slide liền nhau cùng bố cục và cùng nền?
- [ ] Mỗi slide nhấn đúng một chỗ, và đó là điều cần nhớ nhất?
- [ ] Hình và biểu đồ là phần lớn nhất của slide, chữ trong hình đọc được?

**Hỏi đáp**

- [ ] Phụ lục có bảng đầy đủ, cấu hình chi tiết và slide hỏi đáp?
- [ ] Tổng thời gian trong `speaker_notes` không vượt thời lượng được nói?
