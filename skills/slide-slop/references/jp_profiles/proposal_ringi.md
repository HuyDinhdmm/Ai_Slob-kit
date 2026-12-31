# Profile: Đề Xuất & Trình Duyệt Ringi (`proposal_ringi`)

> **Áp dụng cùng:** [jp_corporate_rules.md](../jp_corporate_rules.md)  
> **Dùng cho:** `稟議資料` *(trình duyệt nội bộ — 12 trang)* · `社外向け提案書` *(đề xuất gửi khách — 11 trang)* · `企画書` *(đề án mới — 15 trang)*  
> **Quy tắc tiêu đề:** Câu kết luận / quyết định hoặc giá trị đề xuất (`conclusion_action`). Cấm tiêu đề mô tả chung chung.

---

## 1. Khóa Lập Trường (`internal` vs `external`)

| Hạng mục | Trình duyệt nội bộ (`internal` · `稟議`) | Đề xuất gửi khách (`external` · `提案書`) |
|---|---|---|
| **Người nhận Cover** | `〇〇部 決裁者 宛` / `経営会議 提出資料` (**cấm** `貴社`・`御中`) | `株式会社〇〇 〇〇部 御中` (văn viết dùng **`貴社`**, **cấm** `御社`) |
| **Xưng hô bản thân** | `起案部署：〇〇部` / `当社` | Thống nhất **1 từ** `当社` hoặc `弊社` xuyên suốt deck |
| **Tiêu đề trang tóm tắt** | Được dùng `承認申請`・`決裁依頼`・`決裁期限` | **Cấm** `承認申請` → đổi sang `ご提案要旨`・`ご検討事項` *(hỗ trợ khách làm Ringi ghi `提案書（貴社稟議検討用資料）`)* |
| **Nội dung cấm lọt** | Thiếu nguồn ngân sách / mã tài khoản | Biên lợi nhuận nội bộ, giá vốn, tên gọi `社内〇〇` lẫn `貴社〇〇`, mã nhóm nội bộ |

---

## 2. Luồng Slide Chuẩn (`11–12` trang + Phụ lục)

1. **表紙 (`cover`):** Tiêu đề rõ mục đích + ngày `YYYY年MM月DD日` + đơn vị/người lập + `決裁期限` *(nếu Ringi)* hoặc `〇〇御中` *(nếu gửi khách)* + nhãn bảo mật (`社外秘`/`機密`). Ẩn `Page 1/N` và `出典`.
2. **目次 (`toc`):** Bắt buộc khi `≥ 10` trang (`< 10` trang bỏ qua), thứ tự mục khớp 100% thứ tự trang thân bài.
3. **結論・決裁要旨 (`summary_horensou` — ĐẢO TẦNG):**
   - *Tầng trên (`50–60%` Body):* `件名・起案日・要旨` (1–2 câu nêu thẳng xin duyệt việc gì, tổng tiền bao nhiêu, lợi ích gì) + khung **4 yếu tố ngân sách**.
   - *Tầng dưới (`35–40%` Body):* **1 bảng ngang căn cứ** (`16–20pt`). **Cấm** đặt thẻ KPI khổng lồ (`≥ 28pt`) ở đầu trang trình duyệt.
4. **現状課題 (`bullets` / `table_chart`):** Nỗi đau định lượng có số liệu gốc (vd. `調査平均24分/件`) + tổn thất quy đổi giờ công/chi phí.
5. **提案内容・対象範囲:** Làm rõ sự thay đổi từ hiện trạng sang đề xuất + bảng/khối **`対象範囲 / 対象外`** (dùng `table`, `chevron_flow`, hoặc `as_is_to_be` nếu thật sự có đối chiếu 1–1).
6. **代替案比較 (`alternatives_matrix`):** Bảng so sánh **bắt buộc có phương án `現状維持` (không làm gì)** + tối thiểu 2 phương án ứng viên; dùng `◎ / ○ / △ / ×` kèm `凡例` + tô nền nhẹ dòng đề xuất; **bắt buộc hiển thị `現行比` cho mọi chiều** (kể cả phần chi phí tăng thêm, cấm cherry-picking).
7. **予算・費用内訳 (`budget_4elem`):** Đủ **4 yếu tố bắt buộc**:
   - **Tổng thực chi đúng kỳ hạn** (nêu rõ tính tròn tháng hay `日割り` nếu Pilot < 1 tháng),
   - **Thuế (`税抜` / `税込`)**,
   - **Chi phí ban đầu (`初期費用` — nếu 0 yên ghi rõ `0円`)**,
   - **Chi phí vận hành hàng tháng (`月額`)**, kèm đơn giá × số lượng, nguồn ngân sách (`予算区分`) và hạn hiệu lực báo giá (`見積有効期限`).
8. **費用対効果・ROI (`roi_effect`):** Quy đổi hiệu quả cụ thể (vd. giảm từ `24分` → `10分`, `人件費換算効果`, thời gian hoàn vốn `回収期間`) kèm công thức tính và giả định (`前提`).
9. **推進体制・決裁ルート (`process_swimlane`):** Vai trò từng bên + luồng phê duyệt (`起案 → 部門長 → 経理・法務 → 決裁`).
10. **リスクと対策 (`risk_mitigation`):** Bảng 5 cột (`リスク内容` / `影響度` / `対策` / `担当` / `期限`) — tách riêng `担当` và `期限`; bắt buộc **`期限 ≤ 開始日`**; mức `影響度` không mâu thuẫn tiêu chí chọn giải pháp.
11. **スケジュール・移行判断基準 (`timeline`):** Biểu đồ Gantt (`営業日基準`, tính đủ lịch nghỉ `年末年始`/`GW`/`お盆`, dư ≥ 1 cột phải, có `凡例`) + hộp **Tiêu chí Go/No-Go có ngưỡng số cụ thể** (vd. `Recall@20 ≧ 85%`, `調査時間 ≦ 10分`).
12. **参考資料・付録 (`appendix_divider` → `appendix`):** Trang ngăn riêng → `システム構成図` (kiến trúc), bảng dự toán chi tiết, và **Bảng Q&A dự kiến theo phòng duyệt (`経理` / `法務` / `情報セキュリティ` / `部門長`)**.

*(Bản `企画書` 15 trang chèn thêm phân tích thị trường `3C / SWOT` và `6W2H / 4P` giữa mục 4 và 5.)*

---

## 3. Mẫu Câu Chuẩn vs. Lỗi Cấm

| Tránh (Slop / Dễ bị trả hồ sơ) | Nên dùng (Chuẩn Nhật) |
|---|---|
| `パイロット予算295,000 JPY/月の承認` *(thiếu tổng kỳ, thuế, phí đầu kỳ)* | `パイロット総額 29.5万円（税抜・1ヶ月分固定／初期費用0円・月額29.5万円）の承認` |
| `Dense比 -22.4%で低コスト` *(giấu chi phí tăng so với hiện tại)* | `現行BM25比 +17.5万円/月（+145.8%）、一方で調査工数58%削減により月額換算42万円の効果` |
| `高水準を維持し調査時間を短縮` *(Go/No-Go mơ hồ)* | `Recall@20 ≧ 85%・応答速度 P95 < 200ms・調査時間 ≦ 10分/件（現行24分）` |
| `詳細は別紙参照` *(không nêu tiền ở bản chính)* | Nêu khung tổng tiền + 4 yếu tố ngay ở bản chính, bảng chi tiết dòng mục đưa vào `付録` |
| `移行提案します` / `御社専用VPC` | `移行を提案します` / `貴社専用VPC` |

---

## 4. Checklist Kiểm Trước Khi Xuất
- [ ] Trang Tóm tắt đã đưa **quyết định + tổng tiền** lên tầng trên, không dùng thẻ KPI `≥ 28pt`?
- [ ] Đủ **4 yếu tố tiền** (tổng kỳ + `税抜/税込` + `初期費用` + `月額`) và dùng `円`/`万円`?
- [ ] Bảng so sánh có phương án **`現状維持`** và đủ **`現行比`** cho cả chi phí lẫn hiệu quả?
- [ ] Mọi `期限` của điều kiện tiên quyết & rủi ro đều **`≤ 開始日`** và không rơi vào `年末年始`/`GW`/`お盆`?
- [ ] Tiêu chí Go/No-Go có ngưỡng số cụ thể và Phụ lục có bảng Q&A cho `経理・法務`?
