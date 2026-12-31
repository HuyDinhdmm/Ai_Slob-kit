# Kiểu slide: Đọc bài báo (`paper_review`)

> **Đọc cùng:** [academic_defense_spec.md](../academic_defense_spec.md), [academic_defense_design.md](../academic_defense_design.md)
> **Dùng cho:** trình bày bài báo **của người khác** ở nhóm đọc bài, seminar, môn học
> **Người nghe:** bạn cùng nhóm, giảng viên. Họ muốn hiểu bài và biết bài đáng tin đến đâu

## 1. Nguyên tắc

- **Công trình là của tác giả.** Chủ ngữ là "các tác giả" hoặc tên họ. Không viết "chúng tôi đề xuất"; bộ dựng cảnh báo cụm này.
- **Tách ba loại nội dung bằng nhãn,** để người nghe biết câu nào của ai:
  1. Điều đo được: `Kết quả`
  2. Điều tác giả giải thích hoặc phỏng đoán: `Giải thích của tác giả`, `Giả thuyết`
  3. Điều người trình bày nhận xét: `Nhận xét`
- **Đi từ đầu đến cuối bài.** Phần Kết quả giữ thứ tự các mục của bài báo.
- **Giải thích thay vì chép lại.** Một hình đúng trọng tâm, có lời chỉ dẫn cách đọc, tốt hơn năm hình của bài.
- **Người chưa đọc bài phải theo được.** Ký hiệu, độ đo, tên bộ dữ liệu được giải thích ở lần đầu xuất hiện.
- Phụ lục không bắt buộc.

## 2. Diện mạo: lề của người đọc bên trái, bài báo bên phải

Người nghe cần thấy **hình của bài báo thật lớn** và biết câu nào là của tác giả, câu nào là của người trình bày. Trang chia hai phần cố định:

```text
 ┌──────────┬────────────────────────────┐
 │██████████│                            │   Lề của người đọc (4.17 in):
 │█ Tiêu đề █│                            │     tiêu đề ngắn trên mảng đất nung,
 │██████████│   Hình, bảng, công thức    │     dưới là cách đọc hình và nhận xét (side_notes)
 │░░░░░░░░░░│   của bài báo              │
 │░ Cách đọc│                            │   Phần bài báo (nền trắng):
 │░ Nhận xét│                            │     bằng chứng, và ý của tác giả (bullets)
 │░░░░░░░░░░│▒▒ callout ▒▒▒▒▒▒▒▒▒▒▒▒▒▒▒▒│
 └──────────┴────────────────────────────┘
```

| Thành phần | Thiết kế |
|---|---|
| Màu | Đất nung và xanh ngọc; phần bài báo luôn nền trắng để hình không bị đổi màu |
| Bìa | Nhãn "Trình bày bài báo", tên bài, tác giả bài báo ngay dưới tên. Người trình bày nằm riêng ở phần trắng phía dưới, để không lẫn với tác giả. `images`: một hình của bài |
| Tiêu đề | Tới 27pt, tối đa 4 dòng, nằm trong lề. Viết ngắn: "Ba quy luật lũy thừa" |
| `side_notes` | 1–3 ý của **người trình bày**: `Cách đọc`, `Hình 1 [1]`, `Nhận xét` |
| `bullets` | Ý của **tác giả**, nằm cạnh hoặc dưới bằng chứng. Slide không có `side_notes` thì `bullets` tự vào lề |
| Bố cục | Bộ dựng chọn theo hình: hình ngang ở trên, ý ở dưới; công thức là `anatomy`; tóm tắt và nhận xét là `ledger` |
| Độ dày | 40–80 từ mỗi slide |

**Tách đúng hai bên:**

| Chưa tốt | Tốt | Vì sao |
|---|---|---|
| Lề ghi "Loss giảm đều theo dữ liệu" | Lề ghi "**Cách đọc:** Đường thẳng trên thang log là quy luật lũy thừa" | Kết quả là của tác giả, cách đọc là của người trình bày |
| Lề để trống, mọi ý nằm bên phải | Một ý chỉ cách đọc hình nằm ở lề | Người nghe biết nhìn vào đâu trước |
| `bullets` ghi "**Nhận xét:** Thiếu khoảng tin cậy" | Đưa ý đó vào `side_notes` | Không lẫn nhận xét với nội dung bài |

## 3. Luồng slide (nói 20 phút, 12–16 slide nội dung)

| # | Slide | Số slide | `layout` · `composition` | Nội dung phải có |
|---|---|---|---|---|
| 1 | Bìa | 1 | `cover` | Tên bài báo; `subtitle` là tác giả, nơi và năm đăng; `meta.presenter` là người trình bày |
| 2 | Tóm tắt nghiên cứu | 1 | `cards` · `ledger` | Bốn hàng: **Vấn đề**, **Phương pháp**, **Kết quả chính** (có số), **Hàm ý**. Mỗi hàng 12–22 từ. Lề: bài này là gì, đăng ở đâu |
| 3 | Câu hỏi nghiên cứu | 0–1 | `qa` · `numbered` | `**Câu hỏi 1:** …`, kèm tác giả trả lời bằng thí nghiệm nào |
| 4 | Công trình liên quan | 1 | `table`; hai công trình: `as_is_to_be` · `versus` | Kết quả trước đó kèm `[n]`, bài này khác ở đâu, vì sao khác biệt đó quan trọng |
| 5 | Khái niệm cần biết trước | 0–2 | `illustration`, `images` hoặc `math_latex` | Chỉ phần bài dùng tới; định nghĩa và một ví dụ nhỏ |
| 6 | Phương pháp | 2–4 | `images` (hình kiến trúc của bài) hoặc `diagram_pipeline`; công thức: `two_col` · `anatomy` | Hình trước, công thức sau, đủ nghĩa ký hiệu (design, 6.1) |
| 7 | Thiết lập thực nghiệm | 1 | `table`, hoặc `illustration` `proportion` kèm `chart` | Dữ liệu, quy mô, mô hình so sánh, độ đo và nghĩa của nó |
| 8 | Kết quả, theo thứ tự của bài | 3–6 | `bullets` kèm `images`; có thể thêm `chart` dựng lại số chính | Lề: cách đọc hình. Phải: **Kết quả**, **Giải thích của tác giả**, **Phạm vi** |
| 9 | Kết quả quan trọng nhất của bài | 1 | `hero_metric` kèm `metrics`, hoặc `images` lớn kèm `callout` | Một câu kết luận kèm "theo các tác giả", điều kiện đo |
| 10 | Đóng góp và hạn chế tác giả nêu | 1 | `two_col` kèm `columns` · `versus` | Trái: đóng góp kèm bằng chứng. Phải: hạn chế kèm vị trí trong bài |
| 11 | Nhận xét của người đọc | 0–1 | `cards` · `ledger`, hoặc `columns` · `versus` | Tách khỏi slide 10. Mỗi nhận xét: thấy gì trong bài, ở đâu, ảnh hưởng gì |
| 12 | Kết luận | 1 | `bullets` · `statement` | Một câu trả lời của bài; ba ý: Kết quả, Phạm vi, Nhận xét |
| 13 | Câu hỏi để thảo luận | 1 | `qa` · `numbered` | 2–3 câu hỏi mở, mỗi câu dựa trên một chỗ cụ thể của bài |

## 4. Cách viết

Giọng của người dẫn đọc: nói rõ ai khẳng định, dựa vào đâu, đúng trong phạm vi nào. Không khen, không chê; chỉ ra bằng chứng. Số và tên trong các bảng dưới chỉ là ví dụ về cách viết.

### 4.1. Theo từng loại slide

| Slide | Tránh | Nên dùng | Vì sao |
|---|---|---|---|
| **Chủ ngữ** | "Chúng tôi huấn luyện 400 mô hình" | "Các tác giả huấn luyện hơn 400 mô hình [1]" | Việc của tác giả, không phải của người trình bày |
| **Tóm tắt** | "Bài báo nói về scaling của mô hình ngôn ngữ" | "**Vấn đề:** Với ngân sách tính toán cố định, nên tăng tham số hay tăng dữ liệu?" | Người nghe biết bài trả lời câu hỏi gì |
| **Đánh giá** | "Bài báo rất hay, kết quả ấn tượng" | "**Đóng góp:** Ước lượng bằng ba phương pháp độc lập, cho kết quả gần nhau" | Nêu lý do đáng tin thay cho lời khen |
| **Công trình trước** | "Khác với các bài trước" | "[2] kết luận nên tăng tham số nhanh hơn dữ liệu; bài này kết luận hai đại lượng tăng gần bằng nhau" | Thấy đúng điểm hai bài bất đồng |
| **Khái niệm** | "FLOPs: số phép tính" | "**FLOPs:** Tổng số phép tính khi huấn luyện, dùng làm thước đo ngân sách. Hai mô hình cùng FLOPs thì tốn chi phí gần như nhau" | Định nghĩa kèm cách bài dùng nó |
| **Công thức** | "Công thức (2) của bài" | "**Cách đọc:** Loss gồm phần không giảm được, phần do mô hình nhỏ và phần do thiếu dữ liệu" | Người nghe nhớ ba phần, không nhớ ký hiệu |
| **Hình của bài** | Dán hình, đọc lại chú thích | "**Cách đọc:** Mỗi đường là một ngân sách, đáy đường là cỡ mô hình tốt nhất" | Hình của bài báo thường quá dày để tự hiểu |
| **Kết quả** | "Mô hình lớn luôn tốt hơn" | "Theo các tác giả (2020), trong dải đã khảo sát, loss giảm khi tăng số tham số" | Giữ phạm vi và người khẳng định |
| **Giải thích** | "Vì lịch học khác nhau" | "**Giải thích của tác giả:** [2] dùng cùng một lịch học cho mọi mô hình, nên đánh giá thấp mô hình học ít token" | Biết lời giải thích là của ai |
| **Phỏng đoán** | "Điều này chứng minh…" | "**Giả thuyết:** Các tác giả cho rằng dữ liệu lặp lại làm lệch kết quả, chưa kiểm chứng" | Giữ mức chắc chắn của bài |
| **Hạn chế** | "Bài còn nhiều hạn chế" | "**Hạn chế tác giả nêu:** Ở quy mô lớn chỉ có hai lần huấn luyện để so sánh (mục 5)" | Có vị trí để người nghe mở ra xem |
| **Nhận xét** | "Theo tôi thì chưa thuyết phục" | "**Nhận xét:** Không thấy số lần chạy lại, nên chưa biết chênh lệch 0.3 điểm có ổn định không" | Thấy gì, ảnh hưởng gì |
| **Mâu thuẫn trong bài** | Tự chọn một số | "**Nhận xét:** Tóm tắt ghi 67.5%, Bảng 6 ghi 67.6%. Slide dùng số của Bảng 6" | Trung thực, người nghe kiểm tra được |
| **Câu hỏi thảo luận** | "Mọi người nghĩ sao về bài này?" | "**Thảo luận 1:** Kết luận có đổi không khi phải học lặp lại cùng một dữ liệu?" | Câu hỏi cụ thể mới có người trả lời |
| **Nguồn** (`source_citation`) | "Nguồn: arXiv" | "Hoffmann và cộng sự [1], Bảng 3" | Tìm lại được đúng chỗ |

### 4.2. Nhãn nên dùng

| Nội dung của ai | Nhãn | Động từ đi kèm |
|---|---|---|
| Tác giả, đo được | `Kết quả`, `Kết quả chính`, `Ngoại lệ`, `Điều kiện` | đo được, đạt, thấp hơn, cao hơn |
| Tác giả, suy ra | `Giải thích của tác giả`, `Giả thuyết`, `Hàm ý`, `Hạn chế tác giả nêu` | cho rằng, giải thích, giả định |
| Người trình bày | `Nhận xét`, `Cách đọc`, `Ví dụ`, `Thảo luận 1` | không thấy, chưa rõ, cần kiểm tra |

Một slide có cả ý của tác giả và nhận xét của người đọc thì nhận xét đứng cuối.

### 4.3. Khuôn câu

Điền bằng nội dung của bài. Thiếu một chỗ trống thì bỏ phần đó, không tự điền.

- Kết quả: `Trên [dữ liệu], [mô hình của tác giả] đạt [giá trị], [mô hình so sánh] đạt [giá trị] ([Bảng/Hình])`
- Giải thích: `Các tác giả cho rằng [cơ chế], vì [bằng chứng trong bài]`
- So với bài trước: `[n] kết luận [A] trong điều kiện [X]; bài này kết luận [B] trong điều kiện [Y]`
- Nhận xét: `Không thấy [thông tin] trong bài, nên chưa kết luận được [điều gì]`
- Cách đọc hình: `Trục ngang là [..], trục dọc là [..]; mỗi [đường/điểm] là [..]; nhìn vào [chỗ nào]`

### 4.4. Lời nói (`speaker_notes`)

Slide có hình của bài: nói **cách đọc hình** trước, rồi mới nói kết quả. Chuyển từ ý của tác giả sang ý của mình thì nói thành lời: "Đến đây là kết quả của tác giả. Phần sau là nhận xét của tôi."

## 5. Nhận xét của người đọc

Hạn chế **do tác giả tự nêu** thì ghi vị trí trong bài. Nhận xét **của người đọc** phải đủ ba điều kiện:

1. Kiểm tra được trong bài, hoặc trong một tài liệu đã thật sự mở ra đọc. Ví dụ: thiếu số lần chạy, thiếu mô hình so sánh, hai mô hình được đo ở điều kiện khác nhau, chữ và bảng ghi hai số khác nhau.
2. Bắt đầu bằng "Nhận xét:" trên slide.
3. Được liệt kê trong báo cáo bàn giao để người trình bày duyệt, vì họ là người phải bảo vệ nhận xét đó.

Không nhận xét về động cơ của tác giả. Không chép lại hạn chế tác giả đã nêu rồi gọi là nhận xét của mình.

**Sáu chỗ nên kiểm tra để có nhận xét cụ thể:** (1) số lần chạy và khoảng sai số; (2) mô hình so sánh có được chỉnh tham số công bằng không; (3) dữ liệu kiểm thử có lẫn vào dữ liệu huấn luyện không; (4) kết luận có rộng hơn dải đã khảo sát không; (5) số trong phần chữ có khớp với bảng không; (6) có đủ thông tin để làm lại thí nghiệm không. Bài đã nói rõ thì không nêu.

**Nghiên cứu ra sau bài báo.** Bài đã cũ thì kết luận có thể đã thay đổi.

- Không tự thêm bài khác từ trí nhớ.
- Tra cứu được thì đề xuất 1–3 bài trong báo cáo bàn giao, kèm mã arXiv hoặc DOI, câu kết luận liên quan và vị trí của nó. Người dùng đồng ý mới đưa lên slide, dưới nhãn `Nghiên cứu sau đó [n]`.
- Chưa kiểm tra thì ghi vào báo cáo bàn giao: "chưa xem các nghiên cứu sau năm …".
- Kết luận còn phụ thuộc thời điểm thì tiêu đề ghi rõ của ai, năm nào.

## 6. Kiểm trước khi giao

**Của ai**

- [ ] Bìa phân biệt rõ tác giả bài báo và người trình bày?
- [ ] Không có câu nào khiến người nghe tưởng đây là việc của người trình bày?
- [ ] Lời giải thích kết quả là của tác giả, hay đã ghi "Nhận xét:"?
- [ ] Phân biệt được hạn chế tác giả tự nêu với nhận xét của người đọc?
- [ ] `source_citation` của mọi hình, bảng, công thức ghi rõ số hiệu trong bài gốc?

**Nội dung**

- [ ] Mỗi hình của bài có một ý nói cách đọc hình?
- [ ] Mỗi slide công thức có đủ `symbols`, và có cách đọc hoặc vai trò?
- [ ] Phần Kết quả theo đúng thứ tự của bài? Đổi chỗ thì có lý do?
- [ ] Kết luận nằm trong phạm vi thực nghiệm của bài?
- [ ] Mỗi slide có ít nhất một ý ở lề của người đọc?

**Hình thức**

- [ ] Hình của bài báo là khối lớn nhất trên mọi slide kết quả, chữ trong hình đọc được?
- [ ] Mỗi bảng nhấn một, hai ô, và đó là giá trị mà slide nói tới?
- [ ] Tiêu đề trong lề không quá 3 dòng? Kết luận là `statement`?
