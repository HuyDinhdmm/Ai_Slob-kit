# Profile: Báo Cáo Số Liệu & Phân Tích (`data_report`)

> **Áp dụng cùng:** [jp_corporate_rules.md](../jp_corporate_rules.md)  
> **Dùng cho:** `分析・評価報告書` · `ベンチマーク検証報告` · `市場・データ調査報告` (`8–20` trang + Appendix)  
> **Quy tắc tiêu đề:** **Bắt buộc là câu nhận định / `So What`** (`claim_with_so_what`). Cấm tuyệt đối tiêu đề chỉ đọc lại tên biểu đồ (`〇〇の推移`, `モデル別精度一覧`).

---

## 1. Nguyên Tắc Cốt Lõi (Trung Thực Dữ Liệu + 1 Biểu Đồ = 1 Kết Luận)
- **Không tự ước lượng/vẽ số không có trong nguồn:** mọi con số phải truy vết được về `.csv`/`.json` hoặc nguồn trích dẫn; chưa kiểm chứng gắn `【要確認】` / `UNVERIFIED`.
- **Khớp số đa tầng:** trang tóm tắt làm tròn gọn (~2 chữ số có nghĩa), số chính xác đặt ở bảng Phụ lục; tổng các nhóm con **bắt buộc khớp mẫu `n`** (lệch do làm tròn phải ghi chú `※端数処理により合計が100%にならない場合あり`).
- **Tách điều kiện đo minh bạch:** không giấu điều kiện làm đảo chiều kết luận vào Phụ lục; trang `測定条件` đứng ngay đầu thân bài.
- **Trích dẫn biểu đồ PDF/nguồn ngoài:** giữ nguyên ảnh gốc làm lớp nền, thêm mũi tên/khung khoanh/nhãn kết luận bằng **đối tượng native PPTX riêng** để chỉnh sửa được.

---

## 2. Luồng Slide Chuẩn (`8–20` trang)

1. **表紙 (`cover`):** Tiêu đề báo cáo + `基準日（YYYY年MM月DD日時点）` + trạng thái dữ liệu (**`実績` / `暫定` / `速報`**) + đơn vị lập. Ẩn `Page 1/N` và `出典`.
2. **全体サマリー・論点マップ (`summary_horensou` / `toc`):** *(Bắt buộc khi `≥ 10` trang; `< 10` trang bỏ qua mục lục)* tối đa 8 dòng kết luận chính kèm số trang dẫn chiếu (`→ P.4`, `→ P.7`) + thứ tự khớp 100% trang thân bài.
3. **調査範囲・測定条件 (`profile_table`):** Bảng khóa chặt điều kiện đo: giai đoạn (`対象期間`), cỡ mẫu (**`n=...`**), đối tượng (`対象`), tiêu chí loại trừ (`除外条件`), định nghĩa chỉ số (`指標定義`).
4. **主要分析スライド（1チャート＝1スライド＋So What） (`table_chart`):**
   - *Cột Trái (`55–60%`):* 1 biểu đồ duy nhất (chọn đúng loại: 100% thanh chồng cho `構成比`, cột ngang giảm dần cho `項目比較`, cột dọc/đường cho `時系列`, Waterfall cho `積み上げ`, trục `0–100%` cho tỷ lệ có trần).
   - *Cột Phải (`38–42%`):* `So What` (Ý nghĩa nghiệp vụ + Hành động gợi ý) khóa thẳng hàng 3 đường chuẩn (`y_title`, cạnh trên, `y_bottom`).
   - *Chuẩn đồ thị:* tiêu đề trục 1 dòng phía trên (`指標名・単位・期間`), trục Y tiếng Nhật **nằm ngang ở đỉnh**, **`凡例` góc trên phải**, số liệu gắn trực tiếp lên điểm/cột, vùng vi phạm ngưỡng tô nền `6–8%`.
5. **比較マトリクス (`alternatives_matrix`):** Dùng `◎ / ○ / △ / ×` kèm `凡例`; **bắt buộc đưa cả trục mà phương án khác/đối thủ mạnh hơn** để đảm bảo tính khách quan.
6. **要因分解・現行比 (`chart` / `table_chart`):** Phân rã nguyên nhân (Waterfall cộng dồn khớp tổng) + so sánh `現行比` đầy đủ mọi chiều.
7. **提言・ネクストアクション (`action_plan`):** Khuyến nghị gắn ngưỡng số cụ thể, mức ưu tiên, người phụ trách và hạn kiểm chứng.
8. **参考資料 (`appendix_divider` → `appendix`):** Bảng số thô chưa làm tròn, công thức toán xuất PNG `300 DPI` (0 raw LaTeX), ghi chú nguồn trích dẫn đầy đủ (`出典`).

---

## 3. Mẫu Câu Chuẩn vs. Lỗi Cấm

| Tránh (Slop / Thiếu khách quan) | Nên dùng (Chuẩn phân tích Nhật) |
|---|---|
| `モデル別Recall@20と応答速度の推移` *(chỉ đọc tên biểu đồ)* | `Hybrid方式はBM25比+19.3ptを達成しつつSLA 200ms未満を唯一満たす` |
| Cắt trục tung từ `75%` đến `95%` để cột trông cao gấp 4 lần | Vẽ đủ trục `0%–100%` cho tỷ lệ có trần; nếu cần soi chênh lệch thì dùng biểu đồ hiệu số (`差分`) |
| Thứ tự dòng bảng từ trên xuống ngược thứ tự tầng cột chồng | Đồng bộ 100% thứ tự nhóm giữa bảng, biểu đồ và `凡例` |
| Giấu cỡ mẫu `n=18` ít ỏi ở dòng chữ nhỏ trang cuối | Ghi ngay `n=18（暫定値・統計的有意差は追加検証要）` ở `測定条件` và chân trang |

---

## 4. Checklist Kiểm Trước Khi Xuất
- [ ] 100% tiêu đề trang phân tích là câu nhận định `So What`, không phải tên biểu đồ?
- [ ] Có trang `測定条件` ghi rõ `n=...`, kỳ đo, loại trừ và trạng thái (`実績`/`暫定`/`速報`)?
- [ ] Mọi biểu đồ đều có trục Y ngang, `凡例` góc trên phải, không cắt trục `0–100%`, không viền hộp xám thừa?
- [ ] Mọi số liệu khớp 100% file nguồn CSV/JSON và tổng nhóm con khớp `n`?
- [ ] Mọi trang có số liệu đều có `出典` hoặc `※` điều kiện đo ở chân trang?
