# Profile: Báo Cáo Sự Cố & Postmortem (`incident_report`)

> **Áp dụng cùng:** [jp_corporate_rules.md](../jp_corporate_rules.md)  
> **Dùng cho:** `障害報告書` *(gửi khách — làm rõ phạm vi ảnh hưởng & trách nhiệm)* · `ポストモーテム` *(nội bộ — học hỏi không đổ lỗi)*  
> **Phân 3 nấc:** **`第一報`** *(~4 trang, báo nhanh)* · **`中間報`** *(cập nhật)* · **`最終報`** *(6–10 trang, đầy đủ nguyên nhân gốc & phòng ngừa)*

---

## 1. Nguyên Tắc Cốt Lõi (Không Đổ Lỗi Cá Nhân + Tách Cứng Tạm Thời / Triệt Để)
- **Tách rạch ròi bản gửi khách (`external`) vs. nội bộ (`internal`):**
  - *Bản gửi khách (`障害報告書`):* lời xin lỗi trang trọng, ảnh hưởng dịch vụ/SLA, nguyên nhân kỹ thuật đã lọc nội bộ, đối sách & mốc hoàn thành. **Cấm tuyệt đối** lộ địa chỉ IP nội bộ, link Slack/Jira nội bộ, tên cá nhân gây lỗi, PII hoặc mục hồi cứu `Good/Bad/Lucky`.
  - *Bản nội bộ (`ポストモーテム`):* văn hóa **Blameless (không đổ lỗi cá nhân)**; cấm câu truy cứu cá nhân (`なぜ確認しなかったのか`, `担当者のミス`).
- **Cấm dừng phân tích ở `ヒューマンエラー` (lỗi con người):** luôn đào tiếp sang lỗ hổng hệ thống/quy trình (`システム脆弱性` — thiếu kiểm tra tự động, thiếu guard rail, cảnh báo chậm).
- **Tách cứng `暫定対策` (tạm thời) và `恒久対策` (triệt để)**, và **khóa múi giờ `JST (UTC+9)`** xuyên suốt từ tóm tắt đến từng dòng timeline.

---

## 2. Luồng Slide Chuẩn (`最終報`: `6–10` trang; `第一報`: trang 1–4)

1. **表紙 (`cover`):** Tên sự cố + nấc báo cáo (**`第一報` / `中間報` / `最終報`**) + mức độ nghiêm trọng (`Severity / 重要度`) + trạng thái (`対応中` / `暫定復旧` / `完全復旧`) + ngày lập **`YYYY年MM月DD日`**. Ẩn `Page 1/N` và `出典`.
2. **要約・結論（3行要約） (`summary_horensou`):** Đúng 3 khối ngắn gọn: **(1) 発生事象と影響範囲** → **(2) 直接原因・根本原因** → **(3) 復旧状況と再発防止の要点**.
3. **基本情報・影響範囲 (`profile_table`):** Bảng khóa đủ: `発生日時` / `検知日時` / `復旧日時` (**đều ghi `YYYY年MM月DD日 HH:MM JST`**), `総影響時間`, `本番環境への影響有無`, số user / đơn hàng / tỷ lệ SLA ảnh hưởng, mã ticket *(nếu nội bộ)*.
4. **対応タイムライン (`timeline`):** Bảng theo phút **`MM/DD HH:MM JST`** (`時刻` / `事象・対応内容` / `検知・判断`) + hộp chỉ số **TTX** (`TTDetect` phát hiện / `TTMitigate` giảm thiểu / `TTRecovery` khôi phục).
5. **原因分析（5 Whys / なぜの木）:** Tách rõ **`トリガー` (tác nhân kích hoạt bất khả kháng)** vs. **`システム・プロセスの脆弱性` (điểm yếu kiểm soát được)**; trình bày bằng bảng phân rã (`table`) hoặc chuỗi nhân quả (`chevron_flow` / `bullets`) dẫn tới lỗ hổng hệ thống.
6. **暫定対策 vs. 恒久対策:** Đối chiếu rõ **`暫定対策`** (đã làm gì để khôi phục nhanh & ngày giờ xong) và **`恒久対策`** (cơ chế tự động chặn tái diễn) bằng bảng so sánh hoặc bố cục 2 cột mở.
7. **再発防止策・水平展開 (`risk_mitigation`):** Bảng phân đúng **4 nhóm (`予防` phòng ngừa / `検出` phát hiện / `緩和` giảm nhẹ / `修正` sửa lỗi)** + dòng **`水平展開`** (rà soát các hệ thống tương tự); tách riêng cột `担当` / `期限` / `状態（チケット）`.
8. **振り返り（Good / Bad / Lucky） *(chỉ bản nội bộ)*:** Ghi nhận điểm xử lý tốt, điểm nghẽn phát hiện/cảnh báo và yếu tố may mắn tránh hậu quả nặng hơn.
9. **参考資料 (`appendix_divider` → `appendix`):** Sơ đồ đường lỗi (`障害箇所構成図`), log/biểu đồ giám sát **đã ẩn thông tin nhạy cảm**.

---

## 3. Mẫu Câu Chuẩn vs. Lỗi Cấm

| Tránh (Slop / Đổ lỗi / Hứa suông) | Nên dùng (Chuẩn Postmortem Nhật) |
|---|---|
| `原因：作業者の確認漏れ（ヒューマンエラー）` | `直接原因：設定値誤入力。根本原因：本番反映前の自動スキーマ検証・dry-run機構の欠如` |
| `二度と起こらないよう二重確認を徹底する` *(hứa suông)* | `CIパイプラインにJSON Schema検証と自動ロールバックを組み込み（予防・期限：1/20・担当：インフラG）` |
| `14:05 発生 → 14:40 復旧` *(thiếu ngày/múi giờ hoặc lệch tóm tắt)* | `2026年12月20日 14:05 JST 発生 〜 14:40 JST 復旧（影響時間：35分）` |
| `なぜデプロイ前に気づかなかったのか` *(đổ lỗi)* | `アラート閾値が5分平均設定だったため検知に12分要した（検出改善対象）` |

---

## 4. Checklist Kiểm Trước Khi Xuất
- [ ] Khớp 100% mốc giờ (`発生・検知・復旧`) giữa Cover, Tóm tắt, Bảng ảnh hưởng và Timeline, tất cả đều có **`JST`**?
- [ ] Phân tích nguyên nhân không dừng ở `ヒューマンエラー` và không dùng ngôn ngữ đổ lỗi cá nhân?
- [ ] Đã tách cứng `暫定対策` vs `恒久対策` và đủ 4 nhóm phòng ngừa (`予防/検出/緩和/修正`) + `水平展開`?
- [ ] Không có lời hứa suông kiểu `確認を徹底`; mọi hành động đều có cơ chế kỹ thuật, `担当` và `期限`?
- [ ] Nếu gửi khách (`external`): đã xóa sạch IP nội bộ, link Slack, tên cá nhân, PII và trang `Good/Bad/Lucky`?
