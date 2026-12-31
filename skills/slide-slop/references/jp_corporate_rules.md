# Quy Chuẩn Nền — Phong Cách Slide Doanh Nghiệp Nhật (`jp-corporate`)

> **Tài liệu nền:** `skills/slide-slop/references/jp_corporate_rules.md` · **Phụ trách:** Nam (`M1`)  
> **Cấu hình & mã nguồn liên kết:** `styles/jp-corporate.yaml` · `layouts/jp_corporate.py` · `references/base_rules.yaml` · `references/pptx_font_rules.md`  
> **Nguyên tắc sử dụng:** Đọc file nền này trước, sau đó **nạp đúng 1 file profile tương ứng** trong `references/jp_profiles/` theo loại slide cần tạo/sửa. Không cố định cứng loại slide, logo, màu hay hình ảnh.

---

## 1. Định Danh & Kiến Trúc 3 Lớp Động

| Trường | Giá trị |
|---|---|
| **style_id** | `jp-corporate` |
| **Display name** | Japanese Corporate (`会社説明・進捗報告・分析報告・提案書・稟議資料・障害報告・自己紹介`) |
| **Ngôn ngữ** | • **Style Router:** nhận `ja` hoặc `vi` · **Slide đầu ra:** **100% thuần tiếng Nhật (`ja`)**, cấm trộn song ngữ trên cùng slide |
| **Đối tượng đọc** | Ban lãnh đạo, hội đồng duyệt *Ringi* (`稟議`), PM/CTO/SIer, khách hàng/đối tác hoặc hội đồng tuyển dụng doanh nghiệp Nhật; tài liệu tự đọc độc lập (*読ませる資料*), nắm trọng tâm trong 3 giây và chỉnh sửa được trực tiếp trên PowerPoint (*メンテナンス性*). |
| **Từ khóa Router (`triggers`)** | `nhật`, `japan`, `jp`, `お客様`, `ringi`, `稟議`, `ho-ren-so`, `horenso`, `sier`, `outsource`, `phụ lục`, `rủi ro`, `会社説明`, `会社紹介`, `採用ピッチ`, `進捗報告`, `報告書`, `提案書`, `報連相`, `分析報告`, `障害報告`, `ポストモーテム`, `自己紹介`, `ポートフォリオ`, `面接`, `就活`, `転職`, `社外秘`, `brse` |
| **Từ khóa loại trừ (`anti_triggers`)** | `pitch sân khấu`, `ted`, `10/20/30`, `minimal`, `keynote` |
| **Ưu tiên ghi đè (3 lớp)** | **1. Người dùng truyền vào (`slide_spec.json`)** > **2. Tài nguyên thương hiệu (`brand`)** > **3. File Profile loại slide (`jp_profiles/*.md`)** > **4. Quy chuẩn nền (`styles/jp-corporate.yaml`)** > **5. Mặc định an toàn (`pptx_adapter.py`)**. |

---

## 2. Đặc Tả Input & Output (`GUARD` + `FIX`)

- **`GUARD` (Tạo mới):**
  - *Bắt buộc:* nội dung nguồn (`.md` / `brief`) và chế độ chạy.
  - *Tùy chọn bổ sung động (thiếu tự fallback an toàn):* `deck_type` (nạp file trong `jp_profiles/`), lập trường (`internal` / `external`), trạng thái tài liệu (`案` / `暫定` / `確定`, hoặc `第一報` / `中間報` / `最終報`), ngày lập, đơn vị/người lập, mức bảo mật (`社外秘` / `機密（貴社限り）`), file template mẫu (`.pptx`/`.potx`/`.pdf`/ảnh qua `scripts/extract_template.py` với `template_mode`: `exact` | `hybrid` | `tokens_only`), logo (nền sáng / nền tối / biểu tượng), màu chủ đạo (`palette_override`), font thương hiệu (`font_override`), ảnh thực tế và thư mục số liệu đối chứng `.csv`/`.json` (thiếu thì gắn `UNVERIFIED` / `【要確認】`).
  - *Output:* file `.pptx` (`16:9`, 100% đối tượng native chỉnh sửa được, **cấm xuất ảnh nền phẳng**) + `.html` preview phụ (nếu yêu cầu) + `slop_findings.json` & Slop Score (`READY ≥ 90` hoặc `ACCEPTABLE 75–89`).
- **`FIX` (Sửa file có sẵn):**
  - *Bắt buộc:* đường dẫn file `.pptx` *(chính)* hoặc `.html` *(phụ)* tồn tại thật.
  - *Tùy chọn:* `deck_type`, `palette_override`, thư mục `.csv`/`.json` đối chứng số liệu, cờ bảo toàn dữ kiện gốc.
  - *Output:* bản backup `.bak` trong `.anti-slop/backup/` + báo cáo Slop Score (Trước) trình duyệt + file `.pptx` sửa in-place (giữ nguyên master/logo/số liệu thật) + Slop Score (Sau) & tóm tắt diff.

---

## 3. Thông Số Bắt Buộc & Khung Lưới 3 Tầng (`16:9`)

| Thông số | Quy chuẩn mặc định | Ghi đè theo Profile / Thương hiệu |
|---|---|---|
| **Tỷ lệ & Lề** | `16:9` (`13.333 × 7.5 in`) · lề trái/phải rộng **`x=0.60"`**, khoảng cách giữa các khối độc lập **`≥ 0.30"`**, lề trong textbox `15%`, khoảng thở vùng Body `20–35%` | Kế thừa template `.pptx` 16:9 nếu cung cấp |
| **Bảng màu (`70–25–5`)** | 70% nền trắng thuần `#FFFFFF` · 25% mực than `#25282A` / chữ phụ `#4A5056` / chú thích `#5B6068` / đường kẻ `#D4D8DA` · 5% màu nhấn fallback **Đỏ đô trầm (`#9B1C1C`)** (tối đa **1 yếu tố nhấn/slide**) · Contrast WCAG AA (`≥ 4.5:1` chữ, `≥ 3.0:1` nét) | **Ưu tiên màu chủ đạo hãng** qua `palette_override` / `brand_kit_path`; đa chuỗi/RAG dùng bảng màu an toàn mù màu CUD |
| **Font & Cỡ chữ** | **`BIZ UDPGothic`** (hoặc `Meiryo` / `BIZ UDGothic` — tránh lỗi Windows vẽ `Yu Gothic` thành `游ゴシック Light` mảnh yếu) cho `<a:ea>` + **`Arial`** cho `<a:latin>`, ghi cứng vào cả `theme1.xml` + `lang="ja-JP"` + `eaLnBrk="1" latinLnBrk="0" hangingPunct="1"` (*kinsoku*) · **tối thiểu `11pt`** (`cover 34–40pt`, `title 23–25pt` Bold, `lead 14pt`, `body 14–15pt`, `bảng 12–13pt`, `chú thích/footer 11pt`) | Đổi qua `font_override`; ưu tiên bản **Static TTF/OTF** trên Windows |
| **Mật độ Body** | **`≤ 120 từ quy đổi/slide`** (`≤ 300 ký tự JP`, không tính Header/Footer), tỷ lệ chữ Nhật cân bằng (`漢字 2–3 : ひらがな 7`), hạn chế dấu `、` trong ô bảng/sơ đồ | Siết/nới theo profile; tránh `泣き別れ` và `1文字改行` |
| **Header / Cover / Footer (4 vùng cố định)** | **Quy tắc Layout cố định:** Mọi trang nội dung (trừ `cover` và `closing`) **bắt buộc đủ 4 vùng**: **(1) Header (Tiêu đề 1 tầng cố định tọa độ + 1 đường kẻ mảnh)** → **(2) Key Message (`lead_message` 1 dòng tóm tắt)** → **(3) Body (Nội dung chính)** → **(4) Footer (`© Copyright` + số trang đơn `3`)**. Cấm thanh màu mép trên `y=0`, nhãn màu nhỏ trên đỉnh và gạch chân 2 màu kiểu AI | **Cover đa dạng theo nội dung (không ép cứng 1 mẫu `split`):** mặc định **`editorial`** (trắng tối giản kiểu Nhật cho báo cáo/đề xuất/kỹ thuật), **`minimal_band`** (dải dọc mảnh bên trái cho giới thiệu công ty), **`executive_band`** (dải chân đậm cho kế hoạch/kick-off), **`dark`** (Executive tối), chỉ dùng **`split`** khi có ảnh bìa thật hoặc người dùng yêu cầu; **ẩn số trang & `出典`**, **không lặp `日付`** trên trang nội dung |
| **Căn lề (`Alignment`)** | **Tiêu đề cột** có thể căn giữa hoặc căn trái, nhưng **mọi đoạn văn mô tả từ 2 dòng trở lên bắt buộc căn trái (`text-align: left`)** — cấm căn giữa đoạn văn dài nhiều dòng | Áp dụng cho mọi khối mô tả (MVV Value, Milestone, cột nội dung, thẻ thông tin); chỉ nhãn ngắn 1 dòng hoặc chữ trong vòng tròn KPI mới căn giữa |
| **Chống "mùi AI" & Bản địa PPTX** | **Nguyên tắc *"線に頼らず、余白で分ける"* (phân tách bằng khoảng thở & căn thẳng hàng, không nhốt chữ vào 2 hộp to rỗng):** `two_col` dùng bố cục 2 cột mở trên nền trắng có đường kẻ dọc mảnh (chỉ đóng khung co vừa khít nội dung cho `as_is_to_be`, tuyệt đối không kéo hộp rỗng chạm đáy slide); **không lặp `two_col`/`as_is_to_be` liên tiếp** (tối đa 1–2 trang/deck và chỉ dùng khi nguồn thật sự có đối chiếu 2 vế); **không dùng `diagram_matrix` (2×2) nếu thiếu góc phần tư** (so sánh 2–3 phương án phải dùng bảng `◎ / ○ / △ / ×`); câu đơn 1 dòng không gắn dấu bullet `・`; bảng `会社概要` bỏ header `項目｜内容`; `数字で見る` dùng vòng tròn thương hiệu hoặc số khổ lớn thuần typographic; dùng `○—○—●—●` cho `沿革` | Cấm `border-left`, `border-top` trên thẻ, thanh màu mép trên slide, 2 hộp bo góc full-height rỗng, ma trận 2×2 trống ô, thẻ 3 cột kèm icon tròn lặp lại, bảng giả, gradient, glow, emoji, khung viền xám quanh biểu đồ, xuất phẳng thành ảnh |

```text
+--------------------------------------------------------------------+
| 具体的なトピックタイトル（固定座標・1段ヘッダー）       [24pt Bold]   |
| ------------------------------------------------------------------ |
| リードメッセージ：本スライドの要点を1行で明示              [14pt]   |
| +----------------------------------------------------------------+ |
| | メイン領域（Body 72〜75% — nạp layout theo file Profile）      | |
| | ・Bảng / Biểu đồ / Ảnh thật / Sơ đồ Chevron / Gantt / MVV      | |
| | ・2 khối song song khóa thẳng hàng y_title · y_top · y_bottom   | |
| +----------------------------------------------------------------+ |
|               [Body底辺〜注記の余白：0.22〜0.45in]                  |
| ※ 補足・前提・用語説明・出典（chỉ hiện ở trang có số liệu/ảnh ngoài）|
| [Logo] © 正式法人名 / 氏名 ｜ 機密区分（nếu có）                 3  |
+--------------------------------------------------------------------+
```

---

## 4. Quy Tắc Ngôn Ngữ, Lập Trường, Nghiệp Vụ & Đồ Họa Hóa

### 4.1. Khóa lập trường (`internal` vs `external`)
- **Nội bộ (`internal`):** dùng `社内`, `当社`, `〇〇部 宛`, được dùng `承認申請`; **cấm tuyệt đối** `貴社` và `御中`.
- **Gửi ngoài (`external` — khách hàng, đối tác, nhà tuyển dụng):** dùng **`貴社`** trên slide văn viết (**cấm `御社`** — `御社` chỉ dùng khi nói miệng trong `speaker_notes`), `〇〇部 御中`, gọi tài liệu/hệ thống đối phương là `貴社〇〇` (cấm lẫn `社内〇〇`), thống nhất **1 từ** `当社` hoặc `弊社` (tài liệu cá nhân dùng `私`), ghi đầy đủ pháp nhân ở `作成元`/`©`; **cấm `承認申請`** trên tiêu đề gửi khách (đổi sang `ご提案`/`ご承認事項`); cấm lọt mã nhóm nội bộ, link Slack/nội bộ, PII hoặc placeholder (`TODO`/`〇〇`/`20XX`/`{{...}}`).

### 4.2. Ngôn ngữ Nhật, đơn vị, nhất quán nội dung & lọc mùi AI
- **Khớp 100% Tiêu đề ↔ Nội dung (`Title–Body Alignment`):** Mọi vế được nêu trong tiêu đề (vd. `AとB` như `創業背景と基本価値観`) **bắt buộc phải có nội dung tương ứng ngay trong chính slide đó**. Nếu slide chỉ trình bày MVV thì tiêu đề chỉ ghi `基本価値観（MVV）`, cấm ghi `創業背景と...` rồi đẩy bối cảnh thành lập sang slide khác.
- **Phiên âm Katakana cho tên người & Tiếng Anh không dấu cho địa chỉ ngoài Nhật:**
  - Mọi tên người không phải tiếng Nhật (CEO, đại diện, diễn giả, phụ trách — vd. `Lê Văn Hoàng`) trên slide tiếng Nhật **bắt buộc kèm phiên âm Katakana** (`レ・ヴァン・ホアン` hoặc `レ・ヴァン・ホアン（CEO）`) để người Nhật đọc được khi xưng hô/trao đổi.
  - **Địa chỉ văn phòng ngoài Nhật Bản** (vd. Hà Nội, Đà Nẵng) trên slide tiếng Nhật **bắt buộc viết bằng tiếng Anh không dấu** (vd. `Bac Ha C14 Building, To Huu, Dai Mo, Hanoi`) hoặc **phiên âm tiếng Nhật** — tuyệt đối cấm để nguyên chữ Việt có dấu (`Tòa nhà Bắc Hà...`, `Đà Nẵng`) vì người Nhật không đọc được và vi phạm quy tắc không trộn ngôn ngữ.
- **Cấm `表記揺れ` (kể cả đổi Katakana ↔ Kanji giữa các slide):** 1 khái niệm/giá trị cốt lõi chỉ dùng **đúng 1 cách viết xuyên suốt toàn deck** — không viết `プロフェッショナル / イノベーション` ở trang MVV rồi đổi sang `専門性 / 革新` ở bảng `会社概要` (tương tự: thống nhất `ベトナム語` cấm `越語`, `1ヶ月`/`1か月`, `ユーザー`/`ユーザ`, `当社`/`弊社`).
- **Không lặp metadata Cover:** Ở góc chân trang Cover, không lặp lại tên công ty trên 2 dòng liên tiếp (vd. `Kaopiz Holdings JSC` rồi ngay dưới lại `Kaopiz Holdings JSC / Kaopiz Inc.`).
- **Thống nhất hình thức:** không trộn `です・ます` và `だ・である` trong cùng loại khối; không trộn `和暦` và `西暦`; không lẫn `¥` và `円`; không dùng số/chữ Latin toàn giác (`全角英数字`).
- **Đơn vị & ngày tháng:** tiền tệ dùng **`円`/`万円`/`億円`** (chỉ dùng `JPY` khi so đa ngoại tệ); Cover & mốc trang trọng dùng **`YYYY年MM月DD日`**; *Taigen-dome* **không chấm `。`** cuối bullet; dấu `：` và `（）` toàn giác cho tiếng Nhật, `()` bán giác cho đơn vị ASCII; tách rõ trạng thái **`実績` / `見込み・暫定` / `案` / `要確認・継続審議`** và nhãn `抜粋`/`一部加工`.
- **Thuật ngữ kỹ thuật:** viết tắt tiếng Anh/chuyên ngành trên trang dành cho lãnh đạo hoặc HR phải kèm giải thích ngắn bằng tiếng Nhật phổ thông.
- **Từ/cụm mùi AI cấm:** `急速に変化する現代`, `画期的`, `革新的`, `シームレス`, `ソリューション`, `シナジー`, `フェーズ` *(→ `段階`/`工程`)*, `エグゼクティブサマリー` *(→ `要約・結論`)*, lạm dụng `強化/最適化/効率化`, lặp khuôn `3つの柱` nhiều trang, `〜と言っても過言ではない`, lạm dụng `〜させていただきます`, văn ghép cứng `移行提案します` *(→ `移行を提案します`)*, lộ tên khung `Situation/Complication`.
- **Quy chuẩn trích dẫn `出典 / ※` (đúng thực tế doanh nghiệp Nhật):**
  - **Bắt buộc ghi** ở trang có **số liệu nghiên cứu/báo cáo ngoài** (vd. `出典：経済産業省 DXレポート（2025年）`) hoặc **biểu đồ / KPI định lượng** (vd. `※2026年12月末時点・自社集計` để làm rõ mốc chốt dữ liệu).
  - **KHÔNG ghi** chú thích tự quy chiếu vô nghĩa kiểu `※ 会社紹介資料に基づく`, `出典：会社紹介資料`, `※ 入力資料に基づく` trên các trang mô tả dịch vụ, lịch sử, bảng cơ cấu, địa chỉ văn phòng hay trang kết (`closing`).
- **Cấm lộ đường dẫn / tên file nội bộ (`file-path slop`):** Tuyệt đối không in đường dẫn máy cục bộ (`D:\...`, `/Users/...`, `.anti-slop/...`) hay tên file đầu vào thô (`results.csv`, `source.md`, `slide_spec.json`, `*.pdf`, `*.pptx`, `*.xlsx`) lên bất kỳ vị trí hiển thị nào trên slide (tiêu đề, tiêu đề bảng, nội dung, kể cả dòng `出典` / `※`). Luôn viết bằng tên tài liệu/nguồn tự nhiên cho người đọc (vd. `社内PoC評価結果（2026年12月）`, `方式別の評価値`); nếu cần truy vết tên file gốc chỉ ghi trong `speaker_notes` hoặc log kiểm tra.

### 4.3. Nhất quán nghiệp vụ (`整合性`)
- Số liệu phải khớp nguồn CSV/JSON và khớp giữa mọi slide (trang tóm tắt làm tròn ~2 chữ số có nghĩa, số chính xác đặt ở Phụ lục).
- Hạn hoàn tất điều kiện tiên quyết phải **`期限 ≤ 開始日`** và tính kỳ nghỉ Nhật (`年末年始` `12/29–01/03`/`01/04`, `GW`, `お盆`).
- Mức độ ảnh hưởng rủi ro không được mâu thuẫn với tiêu chí chọn giải pháp.

### 4.4. Bố cục, Bảng, Biểu đồ & Gantt (*図解*)
- **Nội dung quyết định layout (Content-First):** Chỉ chọn `as_is_to_be`, `two_col`, `pillars_diagram`, `chevron_flow`, `timeline` hay `diagram_*` khi tài liệu nguồn thật sự có cấu trúc đó — **không** ép mọi file Word vào khuôn `as_is_to_be` hay `diagram_matrix` 2×2. Khi so sánh 2–3 phương án/công nghệ, dùng **bảng so sánh (`table`)** thay vì ma trận 2×2 bị bỏ trống ô.
- **Khóa 3 đường thẳng hàng** cho 2 khối song song (`y_title`, cạnh trên bảng = gạch dưới tiêu đề biểu đồ, và `y_bottom`); chuẩn phân tích đặt **Trái = Dữ kiện/Hiện trạng**, **Phải = So What/Đích đến** (dùng bố cục mở trên nền trắng, không đóng 2 hộp xám/trắng cao hết trang); không vẽ khung viền xám thừa quanh biểu đồ; cấm đặt banner kết luận ở đáy slide.
- **Bảng:** mỗi ô tối đa 1 số chính đậm (căn phải) + 1 dòng phụ so sánh; header lớn hơn body `≥ +2pt` và nằm gọn **1 dòng** (ưu tiên đường kẻ dưới hơn zebra); tách riêng cột `担当` và `期限`; ô không áp dụng điền `—` nền xám nhạt; ưu tiên cột đánh giá `◎ / ○ / △ / ×` kèm `凡例` + tô nhạt dòng phương án đề xuất.
- **Chọn biểu đồ chuẩn:**
  - *Cơ cấu (`構成比`):* thanh ngang xếp chồng 100% (biểu đồ tròn chỉ dùng khi 2–3 nhóm và tỷ trọng là thông điệp chính).
  - *So sánh hạng mục (`項目比較`):* cột ngang xếp giảm dần (≤ 12 cột, chỉ tô nổi 1 cột trọng tâm).
  - *Chuỗi thời gian (`時系列`):* cột dọc (≤ 6 cột) hoặc đường.
  - *Cộng dồn (`積み上げ`):* Waterfall hoặc cột chồng (cấm vẽ sơ đồ mũi tên cho phép tính cộng trừ).
  - *Tỷ lệ có trần (`進捗率`/`達成率`):* bắt buộc vẽ đủ trục **`0%–100%`**, không cắt trục.
  - Tiêu đề trục ghi 1 dòng ngay trên biểu đồ (`Tên chỉ số, Đơn vị, Giai đoạn`); tiêu đề trục Y tiếng Nhật **nằm ngang ở đỉnh trục Y** (cấm xoay dọc 90°); **`凡例` đặt góc trên phải** (không đặt đáy); tô nền nhạt (`6–8%`) vùng vi phạm ngưỡng; ghi số trực tiếp lên điểm/cột.
  - *Trích dẫn biểu đồ từ PDF/nguồn gốc:* giữ nguyên ảnh biểu đồ gốc làm nền, đặt chú thích/dải kết luận/mũi tên bằng **đối tượng native PPTX riêng** để sửa lại được.
- **Gantt / Timeline:** chia đều cột theo tuần/ngày (`営業日基準`); dư tối thiểu **1 cột trống bên phải mốc cuối** để nhãn `◆` không đè ngày lễ; bắt buộc có **`凡例`**; ghi tên kỳ nghỉ lên hàng tiêu đề trục; mọi thanh có nhãn ngày, việc `1営業日` có thanh ngắn kèm `◆`; tách rõ việc `自社` và `先方/他社`.

---

## 5. Tài Nguyên Thương Hiệu & Hình Ảnh Động

- **Logo (`ロゴ`):**
  - *Cover:* đặt theo template (trên trái hoặc dưới phải), không đè `〇〇御中`, nhãn bảo mật và ngày/pháp nhân.
  - *Trang nội dung:* góc trên phải Header hoặc dưới trái Footer, cao **`0.25–0.40 in`**, hỗ trợ tắt từng trang.
  - *Khoảng trống an toàn:* `1.0 × chiều cao logo` (tối thiểu `0.5×` trong Header hẹp; thiếu chỗ thì đổi sang bản biểu tượng `symbol_only`, không bóp dưới `24px` biểu tượng / `80px` chữ logo / `96px` khóa ngang).
  - *Biến thể:* tách riêng `logo.primary` (nền sáng), `logo.invert` (nền tối/ảnh có scrim — không tự đảo màu logo đa sắc), `logo.symbol_only`; khi co-branding với khách đặt logo khách cạnh `〇〇御中` ngăn bằng gạch dọc `#D1D5DB`.
  - *Tệp & Slide Master:* ưu tiên **PNG nền trong suốt ≥ 300 DPI** (tránh SVG bị mờ khi mở đa nền tảng); nên nhúng sẵn vào Slide Master của file template `.pptx` hãng thay vì chèn thủ công vào từng trang.
- **Màu chủ đạo (`palette_override`), WCAG & CUD:**
  - *Token 3 tầng:* Tầng 1 (dải gốc) → Tầng 2 (`palette_override.primary`, nếu chỉ truyền 1 mã Hex thì tự sinh dải nhạt/đậm theo OKLCH giữ chuẩn tương phản) → Tầng 3 (màu trạng thái cố định độc lập).
  - *Tương phản WCAG AA:* chữ `≥ 4.5:1`; viền/đường kẻ/đồ thị `≥ 3.0:1`.
  - *An toàn mù màu CUD (Okabe-Ito, luôn kèm ký hiệu `◎/○/△/×` hoặc nét liền/đứt):* Xanh dương `#0072B2` *(Tốt/Chữ)* · Xanh ngọc `#009E73` *(Mảng/Marker)* · Cam `#E69F00` *(Cảnh báo)* · Đỏ cam `#D55E00` *(Nghiêm trọng)* · Xanh da trời `#56B4E9` · Tím hồng `#CC79A7` · Đen `#000000`. **Cấm** dùng Vàng `#F0E442` cho chữ nhỏ hoặc nét mảnh không có viền đen `#000000`.
- **Ảnh, Sơ đồ & Font Nhật:**
  - Khi chèn ảnh trong `python-pptx` **chỉ truyền 1 chiều (`width` HOẶC `height`)** để khóa tỷ lệ gốc; chữ trắng đặt lên ảnh Cover phải phủ lớp **scrim `rgba(0,0,0,0.45)`**.
  - Sơ đồ kiến trúc (`システム構成図`) xuất PNG nền trong suốt độ phân giải `≥ 2×` (`300 DPI`), đủ rõ chữ Nhật.
  - Mọi text run tiếng Nhật bắt buộc gán đủ `<a:latin>`, **`<a:ea>`** và `lang="ja-JP"` (tránh rơi về `MS Gothic`/`SimSun` và bật ngắt dòng *kinsoku*). Chuỗi fallback: `BIZ UDPGothic` → `Noto Sans JP` → `IBM Plex Sans JP` → `Yu Gothic` → `Meiryo` (ưu tiên Static TTF/OTF).

---

## 6. Chọn File Profile Theo Loại Slide (`jp_profiles/`)

### 6.1. 6 Profile thực chiến (đọc đúng 1 file tương ứng trước khi sinh `slide_spec.json`)

| `deck_type` | Loại slide | Số trang chuẩn | File hướng dẫn thực chiến |
|---|---|---:|---|
| `proposal_ringi` | Đề xuất & Trình duyệt Ringi (`提案書` / `稟議資料` / `企画書`) | `11–15` | [jp_profiles/proposal_ringi.md](./jp_profiles/proposal_ringi.md) |
| `progress_report` | Báo cáo tiến độ & Định kỳ (`進捗報告書` / `定例報告`) | `5–10` | [jp_profiles/progress_report.md](./jp_profiles/progress_report.md) |
| `data_report` | Báo cáo số liệu & Phân tích (`分析・評価報告書`) | `8–20` | [jp_profiles/data_report.md](./jp_profiles/data_report.md) |
| `company_intro` | Giới thiệu công ty & Tuyển dụng (`会社説明資料` / `採用ピッチ`) | `10–25` *(tuyển dụng `38–61`)* | [jp_profiles/company_intro.md](./jp_profiles/company_intro.md) |
| `incident_report` | Báo cáo sự cố & Postmortem (`障害報告書` / `ポストモーテム`) | `4` *(第一報)* / `6–10` *(最終報)* | [jp_profiles/incident_report.md](./jp_profiles/incident_report.md) |
| `self_intro` | Giới thiệu bản thân & Portfolio xin việc Nhật (`自己紹介` / `職務経歴プレゼン`) | `1–5` *(ngắn)* / `8–12` *(phỏng vấn)* | [jp_profiles/self_intro.md](./jp_profiles/self_intro.md) |

### 6.2. 4 Loại mở rộng dự phòng *(áp dụng quy chuẩn nền + khung tối thiểu dưới đây)*

| `deck_type` | Số trang | Thành phần bắt buộc | Lỗi cần tránh |
|---|---:|---|---|
| `kick_off` (`プロジェクトキックオフ`) | `8–12` | Mục tiêu · Hộp `対象範囲 / 対象外` · Gantt · `体制図` 2 bên + tần suất họp ở giữa · `検収基準` · Sổ giả định `【仮定: Q-xxx】` | Ghi mơ hồ `現行通り`; thiếu `対象外` hoặc `検収基準` |
| `monthly_ops` (`月次運用報告`) | `6–10` | Tổng quan QCD/SLA gắn mã chỉ số · Xu hướng KPI (`前月比`/`計画比`) · Tóm tắt sự cố · Tồn đọng · Kế hoạch tháng sau · `ご相談` (giữ nguyên khung hàng tháng) | Chỉ ghi `順調です` không kèm số; giữ màu Xanh 3 tháng liên tiếp không rà ngưỡng |
| `business_plan` (`事業計画・予算報告`) | `12–18` | 要約・結論 (`→ P.n`) · Thị trường (3C) · Cây vấn đề (≤ 3 tầng) · Tài chính & Waterfall `予実・損益` · Cây KPI · Nhân sự · Rủi ro | Trộn lợi nhuận đơn vị với điểm hòa vốn; thiếu phân biệt `実績`/`見込み`/`計画` |
| `meeting_minutes` (`議事録・決定事項`) | `1–4` | Thông tin họp · Tách 4 trạng thái (`決定` / `合意案` / `継続審議` / `宿題`) · Bảng Action tách `担当`/`期限`/mã ticket | Gộp mục đã chốt vào `残る論点`; chép diễn biến thay vì đưa `決定事項` lên đầu |

*(Thư viện layout native hỗ trợ trực tiếp trong `jp_corporate.py`: `cover` (`editorial` | `minimal_band` | `executive_band` | `dark` | `split` | `template`), `toc`, `section_divider`, `appendix_divider`, `statement`/`mvv`, `summary_horensou`, `profile_table`, `milestone_timeline`, `kpi_highlights`, `two_col` (2 cột mở không hộp), `as_is_to_be` (khung co vừa khít nội dung), `pillars_diagram`, `chevron_flow`/`process_swimlane`, `timeline`, `table`/`table_chart`/`risk_mitigation`/`alternatives_matrix`/`budget_4elem`/`roi_effect`/`action_plan`, `chart`/`metric_chart`, `bullets`, `closing`, và các `diagram_*` hợp lệ khi đủ dữ liệu.)*

---

## 7. 8 Lỗi SLOP Bắt Buộc Bắt & Blind AI-Judge Rubric

| # | Mã lỗi | Tầng | Lỗi cần bắt trên `jp-corporate` | Cách kiểm tra |
|---:|---|---|---|---|
| 1 | `SLIDE-FACT-01` | **Hard Gate** | Số liệu lệch nguồn CSV/JSON hoặc lệch giữa các slide (tổng con ≠ `n`); `期限 > 開始日`; bỏ qua lịch lễ Nhật; thiếu 4 yếu tố tiền / thiếu `現状維持` / ẩn `現行比` / mức rủi ro (`低`) mâu thuẫn tiêu chí sống còn; lệch giờ `JST` ở báo cáo sự cố | Đối chiếu CSV/JSON & cross-slide, kiểm tra `期限 ≤ 開始日`, 4 trường ngân sách, `現行比` & `JST` (`CRITICAL` → `≤ 59 BLOCKED`) + Blind Judge |
| 2 | `SLIDE-MATH-02` | **Hard Gate** | Còn công thức raw LaTeX (`\sum`, `\frac`, `\sqrt`, `$...$`) chưa render PNG | Regex quét mọi textbox & ô bảng (`CRITICAL` → `≤ 59 BLOCKED`) |
| 3 | `SLIDE-VIS-03` | Script | Màu ngoài palette/brand, cặp Đỏ–Xanh lá không kèm ký hiệu CUD, `#F0E442` không viền đen, gradient, glow, emoji, mascot thừa, bo góc tùy tiện; mùi Web/CSS (`border-left`, `border-top`, bảng giả, viền hộp quanh biểu đồ, banner kết luận ở đáy); contrast < WCAG AA; ảnh kéo méo; thẻ KPI ≥ 28pt đầu `proposal_ringi`; biểu đồ/Gantt lỗi (trục Y xoay dọc, cắt trục 0–100%, `凡例` dưới đáy hoặc thiếu `凡例`); xuất slide phẳng | Quét màu/gradient/shape mảnh/bảng giả/contrast/tỷ lệ ảnh/đối tượng text native & biểu đồ/`凡例` + hậu kiểm Blind Judge |
| 4 | `SLIDE-FONT-04` | Script | Cỡ chữ `< 11pt`, font ngoài nhóm JP an toàn/`font_override`, thiếu `<a:ea>` hoặc thiếu `lang="ja-JP"`, trộn *明朝体* ngoài công thức | Đọc cỡ chữ (`< 11pt`), kiểm tra `<a:latin>`, `<a:ea>` và `lang="ja-JP"` trên mọi run & ô bảng |
| 5 | `SLIDE-WORD-05` | Script | Vùng **Body** vượt `120 từ quy đổi` (`> 300 ký tự JP`) hoặc nhồi đoạn văn dài không cấu trúc | Đếm từ vùng Body (loại Header/Footer cố định) theo bề rộng CJK |
| 6 | `SLIDE-COPY-06` | Script | Lẫn lập trường `稟議/社内` vs `貴社/御中`, dùng `御社` trên slide văn viết, dùng `承認申請` khi gửi khách, lọt mã nội bộ/NDA/PII/placeholder (`TODO`/`〇〇`/`20XX`/`{{...}}`); **tiêu đề không khớp nội dung (`Title–Body mismatch`)**; **tên người nước ngoài thiếu phiên âm Katakana**; **`表記揺れ` (kể cả đổi Katakana ↔ Kanji giữa các slide)**; **lặp tên pháp nhân ở Cover**; trộn `です・ます`/`だ・である`, trộn `¥`/`円`, trộn `和暦`/`西暦`, số toàn giác; dùng `JPY` thay `円/万円`; mùi AI Nhật; đổ lỗi cá nhân (`ヒューマンエラーが原因`, `確認を徹底`) ở báo cáo sự cố; dấu `。` thừa trong *Taigen-dome*; Go/No-Go mơ hồ; lặp `日付` ở Header nội dung; hiện `Page 1/N` ở Cover; bullet gõ tay `• `; trộn ngôn ngữ ngoài `ja` | Regex & từ điển đa lớp (lập trường, tên nước ngoài thiếu Katakana, `表記揺れ`, mùi AI, ngôn ngữ đổ lỗi, placeholder) + Blind Judge kiểm tra khớp Tiêu đề–Nội dung, độ tự nhiên & giải thích thuật ngữ |
| 7 | `SLIDE-CITE-07` | Script | Trang có **biểu đồ / KPI định lượng / số liệu nghiên cứu ngoài** thiếu `出典` / `※` (vd. mốc chốt `※YYYY年M月末時点・自社集計`); Cover hoặc Closing in nhầm `出典`; hoặc dán chú thích tự quy chiếu vô nghĩa (`※ 会社紹介資料に基づく`) lên trang mô tả/địa chỉ | Kiểm tra nguồn ở trang có dữ liệu định lượng thật, bắt chú thích tự quy chiếu vô nghĩa (`SLIDE-COPY-06`) và cấm `出典` trên Cover/Closing |
| 8 | `SLIDE-OVER-08` | Script | Tràn mép `16:9`, vượt `max_chars` (hệ số CJK `1.5–1.8×`), shape/ảnh chồng lấn, nền đè chữ, 2 khối song song lệch hàng/đáy, `1文字改行`, `泣き別れ`, header bảng > 1 dòng, cụt nửa dưới (khe Body → chú thích > `0.6"`), thiếu khối bắt buộc hoặc thiếu trang ngăn `参考資料` | Kiểm tra tọa độ biên, giao nhau shape, lệch 3 đường chuẩn, ngắt dòng CJK, độ phủ dọc Body & khối bắt buộc theo profile |

> **Rubric Blind AI-Judge (`0 / 1 / 2` — khớp `core/score_engine.py`):** Bắt buộc trích dẫn số trang cụ thể trước khi chấm 5 tiêu chí: **(1)** *Lập trường & Kính ngữ*; **(2)** *Tính nhất quán nghiệp vụ (`整合性`)*; **(3)** *Minh bạch số liệu, tài chính & ROI*; **(4)** *Bố cục PowerPoint Nhật & Đồ họa hóa đọc trong 3 giây*; **(5)** *Tính tự khép kín & Truy vết (`※ / 出典 / 機密`)*.
