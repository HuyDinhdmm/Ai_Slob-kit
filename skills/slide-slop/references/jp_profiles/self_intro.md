# Profile: Giới Thiệu Bản Thân & Portfolio Xin Việc Nhật (`self_intro`)

> **Áp dụng cùng:** [jp_corporate_rules.md](../jp_corporate_rules.md)  
> **Dùng cho:** `自己紹介資料` · `自己PRプレゼン` · `カジュアル面談資料` · `職務経歴・ポートフォリオ資料`  
> **Phân biệt rõ:** Đây là **slide thuyết trình `16:9`** dùng trong `カジュアル面談` / `面接` / `インターン選考` để dẫn dắt hỏi đáp — **không** thay thế `履歴書` (mẫu JIS cố định có ngày sinh/địa chỉ) và **không** copy nguyên văn `職務経歴書`.

---

## 1. Chọn Chế Độ & Kiểu Cấu Trúc Theo Bối Cảnh

### 1.1. Số trang theo loại buổi gặp
| Chế độ | Khi nào dùng | Số trang | Trọng tâm |
|---|---|---:|---|
| **A. Bản ngắn (`compact`)** | `新卒選考` · `インターン自己紹介` (`1–3` phút) · `入社オンボーディング` | **`1–5` trang** *(1 phút: **đúng 1 trang**)* | Họ tên (`ふりがな`), ảnh chân dung sáng rõ, 1 `キャッチコピー`, 1–2 kinh nghiệm `ガクチカ` (STAR), điểm kết nối/sở thích, mục tiêu tham gia. |
| **B. Bản phỏng vấn / 面談 (`interview`)** | `中途転職` · `カジュアル面談` · `エンジニア面接` (`5–15` phút) | **`8–12` trang** (+ Appendix nếu cần) | Dòng thời gian sự nghiệp, kỹ năng thực chiến, **2–3 trang dự án trọng tâm**, `業務外アウトプット` (GitHub/Zenn/OSS), trục chọn việc (`転職の軸`) / đóng góp cho `貴社`, và mục `本日お話ししたいこと` *(nếu là `カジュアル面談`)*. |

### 1.2. Chọn thứ tự kinh nghiệm & khung trình bày dự án
- **Thứ tự sự nghiệp:**
  - *Đảo ngược mới → cũ (`逆編年体`):* mặc định cho `中途転職` (nhấn mạnh việc gần nhất sát vị trí ứng tuyển).
  - *Xuôi cũ → mới (`編年体`):* dùng cho `新卒` / người kinh nghiệm ngắn muốn thể hiện quá trình tích lũy.
  - *Theo mảng năng lực (`キャリア式`):* dùng khi chuyển việc nhiều lần — **bắt buộc** kèm bảng `在籍期間一覧` để không che giấu khoảng trống thời gian.
- **Khung mô tả dự án (chọn 1 theo loại công ty Nhật ứng tuyển):**
  - **Kiểu `Standard` (hợp SIer / Doanh nghiệp truyền thống):** `期間・業界` → `概要` → `チーム規模・役割` → **`担当工程`** (`要件定義・基本設計・詳細設計・実装・テスト・運用`) → `主な実績` → `開発環境` *(dự án cùng môi trường trong cùng công ty ghi `同環境のため省略`)*.
  - **Kiểu `STAR` (hợp Web / Product / Startup / Ngoại doanh):** `Situation` → `Task` → `Action` *(gồm **`技術選定理由`**)* → `Result` *(định lượng)*.

---

## 2. Quy Tắc Chống Slop & Trung Thực Hồ Sơ (Bắt Buộc)

- **Khóa kính ngữ Văn viết vs. Văn nói:** trên mặt slide **100% dùng `貴社`** (**cấm `御社`**); lời nói miệng trong `speaker_notes` mới dùng **`御社`** (tốc độ đọc tiếng Nhật `~300 ký tự / phút`).
- **Tách PII nhạy cảm khỏi slide:** **không** đưa ngày sinh, địa chỉ nhà, số điện thoại cá nhân, tình trạng hôn nhân lên slide trình chiếu (chỉ ghi `氏名 + ふりがな/カタカナ`, Email liên hệ, GitHub / Portfolio / Zenn / SpeakerDeck).
- **Kỷ luật bằng chứng số liệu (cấm bịa/phóng đại):**
  - *Số có tài liệu/công khai (`public` / `record`):* viết dạng khẳng định sau khi kiểm tra không vi phạm NDA.
  - *Số chỉ nhớ mang máng (`memory`) hoặc nghe kể:* **cấm gắn `約` / `およそ` rồi viết như số thật** (vd. cấm `約30%改善` nếu chỉ đoán) — dùng từ chỉ quy mô có khoảng (`複数部署`, `数十社`) hoặc gắn `【要確認】`.
- **Phân tách rõ vai trò cá nhân vs. thành tích nhóm (cấm nhận vơ):**
  - Nếu là chủ trì (`owner`): nêu rõ phạm vi tự quyết định và chịu trách nhiệm.
  - Nếu là thành viên (`member` / `team`): **ghi chủ ngữ kết quả là của team, rồi tách riêng phần bản thân trực tiếp đảm nhận** (tránh vỡ khi nhà tuyển dụng Nhật hỏi xoáy sâu).
- **Khóa tính nhất quán Tóm tắt ↔ Thân bài:** viết xong phần dự án/kinh nghiệm thật rồi mới rút ra `職務要約` và `自己PR` — **cấm** viết tính từ tự khen ở trang đầu mà thân bài không có dữ kiện chứng minh.
- **Khớp yêu cầu tuyển dụng trung thực:** đối chiếu `求人票` nhưng **cấm** bẻ chữ/thổi phồng phạm vi hoặc sửa khoảng trống `在籍期間`; yêu cầu chưa có kinh nghiệm thì để trống có chủ đích để trao đổi thẳng khi phỏng vấn.
- **Cấm thước đo kỹ năng ảo:** **cấm** thanh `%` (`Python 85%`) hay 5 sao (`★★★★☆`); chỉ liệt kê công nghệ đã dùng thật kèm tầng năng lực (`実務で自律開発可` / `実務利用` / `個人開発・検証`) + số năm/tháng, tách riêng `業務外アウトプット` (OSS, blog kỹ thuật, đăng đàn).
- **Bảo mật NDA & Thái độ chuyên nghiệp:** dự án công ty cũ phải ẩn tên khách hàng, số liệu nội bộ chưa công khai và hợp đồng theo kiểu giữ quy mô (`大手小売顧客`, `年間数億円規模`) kèm **`※守秘義務により一部抽象化`** (nếu ẩn tên vẫn đoán ra được thì **không đưa lên slide**); **cấm** nói xấu công ty cũ ở trang lý do chuyển việc.

---

## 3. Luồng Slide Chuẩn (`Chế độ B`: `8–12` trang)

1. **表紙 (`cover`):** Tiêu đề rõ mục đích (`自己紹介・ポートフォリオ資料` / `カジュアル面談資料`) + `株式会社〇〇 御中` *(nếu gửi riêng)* + Họ tên kèm **`ふりがな`** (vd. `グエン・バー・ナム`) + `YYYY年MM月DD日`. Ẩn `Page 1/N` và `出典`.
2. **プロフィール・経歴サマリー (`profile_table` / `timeline`):** Bảng gọn (`氏名・よみ` / `現職・職種` / `得意領域` / `資格・語学` ghi rõ năm đạt như `JLPT N2（2025年7月）` / link GitHub·Zenn·Portfolio) + dòng thời gian `在籍期間`. *(Nếu tên khoa/ngành dễ gây lạ với người Nhật, giải thích ngắn 1 dòng.)*
3. **保有スキルセット (`profile_table`):** Bảng công nghệ đã dùng thật (`言語・FW` / `クラウド・DB` / `開発工程・語学`) theo tầng năng lực thực tế + thời gian.
4. **代表実績・ポートフォリオ① — 全体像と役割:** Bối cảnh, `チーム規模・自分の担当範囲`, `担当工程` (hoặc Situation/Task) + **sơ đồ kiến trúc (`システム構成図`)** / ảnh màn hình thật (`bullets` + ảnh hoặc bảng tóm tắt) + `※守秘義務により一部抽象化` (hoặc link Demo/GitHub nếu dự án cá nhân).
5. **代表実績・ポートフォリオ② — 技術選定・課題解決と成果:** **`技術選定理由`** (tại sao chọn phương án này thay vì phương án khác) → khó khăn gặp phải → hành động của cá nhân → **kết quả có bằng chứng** (dùng `table` / `chevron_flow` / `chart`, tách rõ thành tích team vs cá nhân).
6. **業務外活動・アウトプット:** *(Tùy chọn, rất mạnh cho kỹ sư IT Nhật)* Bảng (`table`) hoặc danh sách gọn gồm dự án cá nhân, đóng góp OSS, bài kỹ thuật (Zenn/Qiita), slide đăng đàn (SpeakerDeck/LT).
7. **大切にしている価値観・強み:** 2–3 nguyên tắc làm việc rút trực tiếp từ thân bài + 1 bài học thật từ thất bại/sự cố (trình bày bằng `statement` / `bullets` có cấu trúc hoặc `table` — không ép 3 cột hộp giống nhau).
8. **転職の軸・貴社で貢献できること:** Trái = Trục chọn môi trường & thế mạnh đã chứng minh → Phải = Bài toán của `貴社` có thể đóng góp ngay + định hướng `3–5年後`. *(Với `カジュアル面談`: thêm khối **`本日お話ししたい・伺いたいこと`** gồm 2–3 câu hỏi chuẩn bị sẵn.)*
9. **まとめ・連絡先 (`closing`):** 1 câu tóm tắt cam kết + liên hệ (Email / GitHub / Portfolio) + lời cảm ơn trang trọng (không dùng emoji).

*(Với **Chế độ A — 1 trang `就活・インターン`**: gom 4 vùng trên 1 slide gồm Header cá nhân + `ふりがな` + ảnh chân dung / `キャッチコピー` / 1–2 `ガクチカ` theo STAR / `人柄・意気込み`.)*

---

## 4. Mẫu Câu Chuẩn vs. Lỗi Cấm

| Tránh (Slop / Dễ rớt phỏng vấn) | Nên dùng (Chuẩn tuyển dụng Nhật) |
|---|---|
| Trên slide viết `御社のプロダクトに共感` | Trên slide viết **`貴社のプロダクトに共感`** *(chỉ dùng `御社` khi nói trong `speaker_notes`)* |
| `Python 80% / React ★★★★☆` | `Python（実務2年・API設計〜運用を自律担当）／JLPT N2（2025年7月取得・業務報連相可）` |
| `解約率を約30%改善した` *(chỉ nhớ mang máng, nhận thành tích cả team)* | `5名チームでオンボーディング改修を推進し解約率改善に貢献。自身は計測基盤設計とAPI実装を担当` |
| Chụp ảnh màn hình/số doanh thu nội bộ công ty cũ | Đổi sang `大手小売向けEC（月間数十万PV規模）` + sơ đồ tổng quát + `※守秘義務により一部抽象化` |
| `前職は残業が多く評価に不満があったため転職` | `受託開発で培った品質担保力を活かし、貴社の自社プロダクトを中長期で改善する環境に挑戦したい` |

---

## 5. Checklist Kiểm Trước Khi Xuất
- [ ] Cover có **`ふりがな`**, ngày `YYYY年MM月DD日`, ẩn `Page 1/N`, và không lộ PII nhạy cảm (địa chỉ/SĐT/ngày sinh)?
- [ ] Toàn bộ mặt slide **100% dùng `貴社`** (0 chữ `御社`), không emoji, không thanh `%`/sao kỹ năng ảo?
- [ ] Mọi số liệu đều có bằng chứng thật (không dùng `約` che số phỏng đoán) và tách rạch ròi **vai trò cá nhân vs thành tích team**?
- [ ] Dự án công ty cũ đã ẩn thông tin NDA (`※守秘義務により一部抽象化`) và có đủ `担当工程` hoặc `技術選定理由`?
- [ ] Mọi điểm mạnh trong `要約・自己PR` đều có dẫn chứng cụ thể ở các trang dự án thân bài?
