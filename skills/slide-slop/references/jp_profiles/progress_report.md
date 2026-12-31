# Profile: Báo Cáo Tiến Độ & Định Kỳ (`progress_report`)

> **Áp dụng cùng:** [jp_corporate_rules.md](../jp_corporate_rules.md)  
> **Dùng cho:** `進捗報告書` · `週次定例報告` · `ステアリングコミッティ報告` (`5–10` trang + Appendix log)  
> **Quy tắc tiêu đề:** Trang bình thường dùng **`主語＋いまの状況`**; trang có trễ hạn hoặc rủi ro **bắt buộc `結論＋お願い（判断依頼）`**; cấm tiêu đề nhãn trống (`〇〇の状況`, `進捗について`).

---

## 1. Nguyên Tắc Cốt Lõi (Ho-Ren-So + Chênh Lệch Kỳ Trước)
- **Kết luận trạng thái ngay trang đầu sau Cover:** dùng thống nhất bộ 3 trạng thái kèm ký hiệu CUD: **`順調（○ / #0072B2）`**, **`注意（△ / #E69F00）`**, **`遅延（× / #D55E00）`**.
- **Giữ nguyên 100% khung bảng kỳ trước:** người quản lý Nhật so sánh báo cáo tuần này với tuần trước theo vị trí ô; chỉ **tô đậm hoặc gắn nhãn `前回差分` / `NEW` / `更新`** ở dòng có thay đổi.
- **Chứng cứ thật (`現物確認`):** không chỉ viết "đang chạy tốt" hay "đã đạt 90%"; gắn ảnh chụp màn hình, số lượng test pass/fail (`142/150件完了`), hoặc mã PR/ticket kiểm chứng.
- **Không đẩy câu hỏi mở cho cấp trên:** mọi mục tham vấn phải trình bày **`Phương án A / B` + `Khuyến nghị của nhóm` + `Cần duyệt gì trước ngày nào`**.

---

## 2. Luồng Slide Chuẩn (`5–10` trang)

1. **表紙 (`cover`):** Tên dự án + `週次進捗報告書（第N回）` + kỳ báo cáo (`YYYY年MM月DD日〜MM月DD日`) + ngày lập **`YYYY年MM月DD日`** + đơn vị lập. Ẩn `Page 1/N` và `出典`.
2. **進捗サマリー (`summary_horensou`):**
   - Trạng thái tổng thể (`順調 / 注意 / 遅延`) + 1–2 dòng kết luận ngắn (nêu ngay nếu có trễ/rủi ro, không kể lể bối cảnh trước).
   - Bảng tổng quan từng hạng mục giữ cố định cấu trúc tuần trước (`工程 / 計画 / 実績 / ステータス / 前回差分 / 備考`).
3. **全体スケジュール・WBS (`timeline`):** Biểu đồ Gantt `営業日基準` có đường dọc đánh dấu `本日（MM/DD）`, mốc `◆`, `凡例`, dư ≥ 1 cột trống bên phải mốc cuối, **tách rõ việc `自社担当` và `先方（貴社）担当`**.
4. **今週の実績・来週の予定:** Bảng (`table` / `table_chart`) công việc đã hoàn thành (kèm định lượng hoặc ảnh `現物確認`) cùng kế hoạch tuần tới; ghi rõ tỷ lệ đạt dựa trên đầu việc hoàn tất trọn vẹn (tránh kiểu "90% mãi không xong").
5. **課題・リスク管理表 (`risk_mitigation`):** **Chỉ liệt kê mục chưa đóng (`未決`)**; mục đã đóng chuyển sang Phụ lục hoặc xóa sau 1 kỳ báo cáo; tách riêng cột `優先度` / `内容` / `対応方針` / `担当` / `期限`.
6. **ご相談・ご確認事項 (`table` / `summary_horensou`):** *(Chỉ thêm trang này khi thật sự có việc cần quyết định; nếu chỉ "tiếp tục làm như kế hoạch" thì **bỏ qua trang này**.)* Gồm: Bối cảnh 1 dòng → Bảng so sánh `案A` vs `案B` → **`推奨案（案A）の承認可否（期限：MM/DD）`**.
7. **参考資料 (`appendix_divider` → `appendix`):** Log chi tiết, danh sách mục đã đóng (`クローズ済`), bằng chứng kiểm thử (`テスト結果詳細`).

---

## 3. Mẫu Câu Chuẩn vs. Lỗi Cấm

| Tránh (Slop / Mất tin cậy) | Nên dùng (Chuẩn Ho-Ren-So) |
|---|---|
| `進捗状況について` *(tiêu đề nhãn mơ hồ)* | `結合テストは計画比2営業日遅延：負荷試験の並行実施承認をお願いしたい` |
| `だいたい完了・なるべく早く対応します` | `対象20画面中18画面完了（残2画面は1/14 17:00完了予定・担当：佐藤）` |
| `API仕様変更の影響をどう進めればよいでしょうか？` | `API変更に対し案A（納期優先・仮実装）を推奨。1/12 15:00までに可否をご判断いただきたい` |
| `順調です（90%完了）` *(không có bằng chứng)* | `単体テスト 135/150件Pass（残15件は外部APIモック待ち・ログはP.8参照）` |

---

## 4. Checklist Kiểm Trước Khi Xuất
- [ ] Trang đầu tiên sau Cover đã nêu thẳng trạng thái (`順調/注意/遅延`) và phần chênh lệch `前回差分`?
- [ ] Khung bảng tiến độ giữ nguyên cấu trúc kỳ trước, không tự ý đổi thứ tự cột/dòng?
- [ ] Bảng `課題管理表` chỉ chứa mục **`未決`** và tách riêng cột `担当` với `期限`?
- [ ] Gantt đã tách việc `自社` vs `先方`, có mốc `本日` và `凡例`?
- [ ] Không có từ mơ hồ (`だいたい`, `なるべく早く`, `検討中` không hạn chót) và không có câu hỏi mở đẩy trách nhiệm?
