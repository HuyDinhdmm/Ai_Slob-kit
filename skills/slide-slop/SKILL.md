---
name: slide-slop
description: Prevent (GUARD) and fix (FIX) AI slop in presentations — content-driven template routing (Canva-first via Canva MCP Brand Templates/Designs/AI create-design + local archetype fallback), PPTX primary (python-pptx) with HTML preview (`html/`), Mermaid-primary diagram IR + native diagram compiler, PDF-to-HTML conversion, template extraction (`.pptx`/`.potx`/`.pdf`/image), mid-process clarification gate, anti-fabrication enforcement, and 5 distinct styles via style-router.
---

# Slide Slop (`pptx` chính + `html` phụ + Canva MCP)

> Quy ước đường dẫn: các đường dẫn trong file này tính từ **repo root** (trừ khi ghi rõ `skill dir`).

## Triết lý: Chống AI Slop — Không Khóa Sáng Tạo

Anti-slop là lớp **guardrail chất lượng** (chống bịa số/nguồn, chống câu sáo rỗng, cấm gradient tím/3D/emoji spam, chống tràn chữ/placeholder sót, giữ mạch lạc và tương phản đạt chuẩn), **không phải** khuôn ép mọi bài trình bày vào một template duy nhất. Mỗi nội dung phải được định tuyến đến template/archetype phù hợp nhất:
- **Canva-first**: có Canva MCP → tìm Brand Templates / Designs / Brand Kits bằng `template_matcher.py`, chấm điểm theo rubric nội dung; không có template sẵn khớp → dùng `create-design` (AI tạo bố cục mới theo `outline` + `brand_kit_id` + `references`).
- **Dynamic Local fallback**: khi Canva chưa kết nối hoặc cần file `.pptx`/`.html` offline → chọn đúng archetype/style theo nội dung qua `templates/archetypes.yaml` (không âm thầm ép về `standard-clean`).
- **Quyết định**: với template routing theo nội dung, tự chọn top-1 nếu `score >= 0.70` và `margin >= 0.15`; chỉ dừng hỏi (`DISAMBIGUATE`) khi top 2–3 sát nhau hoặc nội dung mơ hồ. **Riêng style:** URL/ID Canva chỉ chốt **template**, không chốt **style** — nếu `style_id=auto` mà chưa có `style_id` xác nhận, `layout_style_id` hợp lệ, hoặc `--use-default`, router trả `DISAMBIGUATE` kèm câu hỏi `style_id` (`blocking: true`) và **không bao giờ âm thầm mặc định `standard-clean`**. Khi người dùng yêu cầu hỏi set up trước khi làm (`hỏi set up trước khi làm`, `không tự set up`, `xác nhận setup`), truyền `--require-style-confirmation` để buộc router hỏi `style_id` kể cả khi prompt đã rõ style.

## Load Scope (Progressive Disclosure)
- **Chỉ đọc khi chạy:** `.anti-slop/routing_plan.json`, `skills/slide-slop/references/base_rules.yaml`, `contracts/global_anti_slop.yaml`, **đúng 1 file** `skills/slide-slop/styles/<style_id>.yaml` (*hoặc* 1 template Canva + `references/canva_template_routing.md`), và layout/adapter tương ứng (`skills/slide-slop/layouts/<layout>.py`, `skills/slide-slop/scripts/*.py`, `skills/slide-slop/html/*.py`).
- **Đọc khi có Canva (`--template-source auto|canva`, có Canva MCP tools, hoặc người dùng đưa URL/ID Canva):** `skills/slide-slop/references/canva_template_routing.md`, `skills/slide-slop/templates/archetypes.yaml`, `.anti-slop/content_profile.json`, `.anti-slop/template_selection.json`, `schemas/template_selection.schema.json`.
- **Đọc khi build/verify Canva payload:** `.anti-slop/canva_payload.json`, `.anti-slop/canva_read_design.json`, `.anti-slop/canva_verify_report.json`.
- **Đọc khi input độ phức tạp cao / yêu cầu vẽ biểu đồ-sơ đồ / chạy `diagram_planner.py` hoặc `mermaid_adapter.py`:** `skills/slide-slop/references/diagram_chart_rules.yaml` và `skills/slide-slop/references/diagram_kits_customization.md`.
- **Đọc khi chuyển PDF slide sang HTML:** `skills/slide-slop/references/pdf_to_html_rules.md`. Dùng nhánh PDF bên dưới, không dùng trình FIX `.pptx` hay tự tạo lại sơ đồ từ ảnh PDF.
- **Đọc khi chấm chất lượng trình bày/template:** `references/slide_review_scoring.md`; dùng `scripts/score_slide_review.py --routing-plan ...` với plan `ROUTED` đã chốt lúc dựng và sổ bằng chứng trên spec/render. Chạy ngưỡng của style đã khóa; style khác chỉ kiểm benchmark. Báo điểm ưu tiên thiết kế, Template và Slop chẩn đoán riêng, không thay kết quả audit chống bịa.
- **Đọc khi xuất `html` / `both`:** `skills/slide-slop/references/html_preview_rules.md` để chọn visual, chia vùng 16:9 và kiểm tra anti-slop trước khi render.
- **Đọc khi xuất số liệu, biểu đồ, bảng, trích dẫn hoặc chạy `check_anti_fabrication.py`:** `skills/slide-slop/references/anti_fabrication_rules.yaml`.
- **Đọc khi phát hiện điểm chưa rõ / có câu hỏi trong `clarifications.json`:** `skills/slide-slop/references/clarification_protocol.md`.
- **Chỉ đọc khi có yêu cầu brand/logo:** `skills/slide-slop/brands/<company>.yaml` hoặc `brand_kit_path` trong request/`slide_spec.json` (kèm `brand` block).
- **Chỉ đọc khi `style_id == jp-corporate`:** `skills/slide-slop/references/jp_corporate_rules.md` và đúng 1 file profile tương ứng loại slide trong `skills/slide-slop/references/jp_profiles/` (`proposal_ringi.md`, `progress_report.md`, `data_report.md`, `company_intro.md`, `incident_report.md`, `self_intro.md`).
- **Chỉ đọc khi `style_id == academic-defense`:** `skills/slide-slop/references/academic_defense/academic_defense_spec.md`, `academic_defense_design.md` và đúng 1 file kiểu slide trong `skills/slide-slop/references/academic_defense/profiles/` theo `deck_type` (`thesis_defense.md`, `research_talk.md`, `paper_review.md`). Style này luôn nền sáng (không hỏi `surface_mode`), mặc định dùng nhánh Local (Canva chỉ khi người dùng yêu cầu, vì công thức sẽ thành ảnh), và chạy `scripts/render_math_png.py` cho từng `math_latex` trước khi dựng. Ghi `composition` cho các slide cần điểm nhấn (design, mục 4.4), viết đủ chi tiết nhưng không quá 110 từ mỗi slide (design, mục 2.5), để hình và biểu đồ là phần lớn nhất của slide (design, mục 4.3), slide công thức phải có `symbols` (design, mục 6.1).
- **Khi làm task Sprint 1 của M4 (Bảo):** đọc `skills/slide-slop/references/m4_western_keynote_sprint.md` để kiểm tra phạm vi S1-15 → S1-19, layout `ndr_*`/`corp_*` và cổng hỏi `surface_mode` sáng/tối.
- **Không đọc** `docs/`, `evals/`, `.anti-slop/research*`, hoặc các `skills/slide-slop/styles/*.yaml` khác trừ khi người dùng yêu cầu đổi style / chạy eval.

## Pre-flight Check
1. **Cổng `style-router` bắt buộc (ưu tiên `prompt người dùng > layout > default`):**
   - Đọc `.anti-slop/routing_plan.json`. Nếu chưa có file, hoặc `status != "ROUTED"` (`NEEDS_INPUT` / `DISAMBIGUATE`), hoặc người dùng vừa đổi yêu cầu/phong cách, hoặc người dùng yêu cầu hỏi set up trước khi làm → **gọi `skills/style-router/SKILL.md` trước** (`core/route_request.py --validate`; thêm `--require-style-confirmation` khi người dùng yêu cầu hỏi set up/không tự set up).
   - Khi router trả `NEEDS_INPUT` hoặc `DISAMBIGUATE` (`retry_required: true`), dừng hỏi người dùng rồi **gọi lại router** với thông tin đã bổ sung; không tự chọn phong cách thay người dùng. Nếu response có `clarification_questions` với `field: "style_id"` (`blocking: true`), **bắt buộc hỏi người dùng chọn style** (kèm `recommended_style_id` chỉ là gợi ý, không phải quyết định) trước khi làm tiếp.
   - **Bộ câu hỏi set up (khi người dùng nói `hỏi set up trước khi làm` / `không tự set up`):** gom thành một lượt hỏi blocking trước khi tạo/sửa bất kỳ file hay gọi Canva (`copy-design`, `create-design`, `autofill-design`, render): tối thiểu `style_id` (chọn trong các style active của dự án), `surface_mode` (`light` | `dark` | `mixed`), và nếu đang `FIX` file `.pptx`/`.potx` thì hỏi rõ **có giữ template gốc hay không** (`Có` / `Không`), kèm output format, số slide và cách xử lý hình/bảng nếu chưa rõ. Chưa có câu trả lời thì **không** tự set up, **không** dùng `standard-clean` ngầm và **không** âm thầm bỏ template gốc.
   - **Với slide mới cần template theo nội dung / dùng Canva:** gọi router kèm `--template-source auto` (hoặc `canva` / `local`) để bật Content Profile + Template Selection (`core/route_request.py --output slide --template-source auto --brief ... --out .anti-slop/routing_plan.json --out-selection .anti-slop/template_selection.json`):
     * Nếu người dùng truyền `canva_url` / `canva_template_id` / `canva_design_id` → dùng trực tiếp làm **template** (resolve shortlink nếu cần) và bỏ qua tìm kiếm lại template; **không** bỏ qua chọn style. Router vẫn xử lý style: với `--style auto`, response trả `DISAMBIGUATE` (`resolution_source: "explicit_canva"`, giữ `resolved_canva_id` + `resolved_template_source`, `clarification_questions` field `style_id`) trừ khi có `layout_style_id` hợp lệ khi prompt mơ hồ hoặc `--use-default`. Hỏi người dùng chọn style rồi **gọi lại router** kèm `--style <style_id>` + giữ nguyên các flag Canva trước khi render.
     * Nếu Canva MCP tools khả dụng và `template_source != local` → thực hiện Canva Discovery (`list-brand-kits` nếu cần, `search-brand-templates` với `design_types: ["presentation"]`, `search-designs`) rồi chạy `skills/slide-slop/scripts/template_matcher.py rank-canva` theo `references/canva_template_routing.md`. `SELECTED` → dùng template đã chọn (`autofill-design` nếu có dataset fields; `create-design-from-brand-template` nếu không); `DISAMBIGUATE` → hỏi top 2–3; `NO_MATCH` → Canva AI `create-design` với `brief` + `format` + `outline` + `brand_kit_id` + `references[]`.
     * Nếu Canva MCP không khả dụng hoặc `template_source == local` → dùng `skills/slide-slop/scripts/template_matcher.py match-local` (`templates/archetypes.yaml`); **không** tự động ép về `standard-clean` khi nội dung khớp archetype khác.
2. Chỉ sau khi `status == "ROUTED"`: nạp `skills/slide-slop/references/base_rules.yaml` và đúng 1 `style_file`/archetype được chọn trong `skills/slide-slop/styles/` (hoặc template Canva đã chốt). Khi render, giữ đúng thứ tự ưu tiên cấu hình: **prompt người dùng / `spec` override > layout (`style_file`) > default**.
3. Kiểm tra output phiên trước (nếu có): `.anti-slop/diagram_plan.json`, `.anti-slop/clarifications.json`, `.anti-slop/anti_fab_report.json`, `.anti-slop/canva_verify_report.json`.
4. **Hỏi nền khi set up brand/deck mới (bắt buộc nếu chưa có `surface_mode`):** hỏi rõ người dùng muốn **nền sáng (`light`)**, **nền tối (`dark`)**, hay **kết hợp (`mixed`: cover/closing tối, nội dung sáng)** — không tự đoán; ghi câu trả lời vào `surface_mode` trong `brand_kit.yaml` / `brand` / `template` block (hoặc dùng `/ask_question`). Nếu người dùng chưa yêu cầu đổi màu nền khi chạy `western-keynote` thuần, giữ mặc định nền tối `#0B0D10`.

## Input bắt buộc
- `mode`: `GUARD` (tạo mới từ `source_content` / `brief`) hoặc `FIX` (sửa `target_path` `.pptx`/`.html` hoặc Canva design).
- `source_content` / `brief` / `target_path`: nội dung nguồn để trích dữ liệu (tuyệt đối không tự thêm số ngoài nguồn). Có thể chứa block ` ```mermaid ` hoặc là file `.mmd` (kit chính Mermaid IR).
- `output_format`: mặc định `pptx` (tùy chọn `html`, `both`, hoặc `canva`).
- `evidence_dir`: tùy chọn (nếu có sẽ đối chiếu số liệu thật; không có gắn `UNVERIFIED`, cấm giả làm `VERIFIED`).
- `diagram_policy`: tùy chọn `auto` (mặc định: input điểm >= 45 tự xét vẽ biểu đồ/sơ đồ) | `off` | `force`.
- `requested_visual` / `want_chart`: tùy chọn khi người dùng yêu cầu rõ loại hình (vd `horizontal_bar`, `vertical_bar`, `timeline`, `pipeline`, `funnel`, `matrix_2x2`, `flywheel`, `pillars`, `table`).
- `brand` / `brand_kit_path`: tùy chọn (mở khóa `brands/<company>.yaml` cho slide doanh nghiệp có logo).
- `canva_template_id` / `canva_design_id` / `canva_url` / `brand_kit_id`: tùy chọn khi dùng Canva.
- `template_pptx` / `brand.template_source` + `template_mode`: tùy chọn khi người dùng cung cấp **file template mẫu** (`.pptx`, `.potx`, `.pdf`, `.png`/`.jpg`) — chọn 1 trong 3 chế độ `exact` (giữ nguyên Slide Master / nền gốc) | `hybrid` *(mặc định: giữ khung nhận diện & vùng an toàn, dựng thân nội dung anti-slop)* | `tokens_only` (chỉ trích màu/font, không sao chép nền/logo bản quyền).
- `--template-source` / `request.template_source` (giá trị `auto` | `canva` | `local`): tùy chọn cho **routing template theo nội dung** (khuyên dùng `auto` cho slide mới — Canva-first + local archetype fallback; tách biệt với file mẫu `template_pptx` ở trên).
- `surface_mode`: tùy chọn `light` | `dark` | `mixed` | `auto` (khi set up brand/deck mới mà thiếu → **hỏi người dùng chọn nền sáng hay nền tối trước khi render**; giá trị `ask` trong template nghĩa là chưa hỏi).

## Workflow PDF → HTML
1. Nhận PDF cục bộ; ưu tiên ghép với `slide_spec.json` gốc nếu có. Chạy `python skills/slide-slop/html/pdf_to_html.py --pdf <file.pdf>` và thêm `--style <style-id>` khi người dùng đã chỉ định, hoặc `--hint` / `--audience` khi có brief.
2. Converter gọi router. Khi `DISAMBIGUATE` hoặc `NEEDS_INPUT`, dùng danh sách trong báo cáo để hỏi; không tự chọn fallback. Chỉ nạp style pack được router chọn và tôn trọng luật của chủ pack đó.
3. Đọc `.anti-slop/pdf-html/report.json` trước khi bàn giao. `structured_html` dùng luật HTML đã ánh xạ từ style pack; `source_page` giữ hình trang PDF khi cấu trúc hoặc nội dung chưa đủ căn cứ. Không dùng lại template gallery làm thiết kế slide đầu ra.

## Workflow `GUARD`
0. **Template Extraction Gate (bắt buộc khi người dùng đưa file mẫu `.pptx`/`.potx`/`.pdf`/ảnh):**
   - Chạy `extract_template.py` trước khi lập `slide_spec.json` để trích thật Slide Master, layout vai trò (`cover`/`divider`/`content`/`closing`), bảng màu, và vùng an toàn `safe_zones` (tránh AI tự vẽ lại bản na ná):
     ```powershell
     python skills/slide-slop/scripts/extract_template.py `
       --input <template_file> --mode <exact|hybrid|tokens_only> `
       --out-profile .anti-slop/template_profile.json
     ```
   - Nếu người dùng chưa nêu rõ mức giữ template → hỏi chọn `hybrid` (khuyên dùng), `exact`, hay `tokens_only`. Truyền `brand.template_profile` (hoặc dùng `--inject-spec`) vào `slide_spec.json`.
1. **Template Selection Gate cho slide mới (nội dung → template, không rập khuôn):**
   - Chạy `python skills/slide-slop/scripts/template_matcher.py profile ...` → `.anti-slop/content_profile.json` (hoặc dùng kết quả từ `route_request.py --template-source auto`).
   - **Nhánh Canva-first** (khi Canva MCP khả dụng và `template_source != local`):
     * Nếu đã có Canva URL/ID → dùng trực tiếp (resolve shortlink nếu cần).
     * Ngược lại gọi `search-brand-templates` (`design_types: ["presentation"]`, `dataset: "non_empty"` rồi fallback `"any"`) và/hoặc `search-designs` (`design_types: ["presentation"]`) theo `content_profile.canva_search_queries`, lưu JSON kết quả rồi chạy `template_matcher.py rank-canva` → `.anti-slop/template_selection.json`.
     * `SELECTED` → dùng template đã chọn (`autofill-design` nếu có dataset fields; `create-design-from-brand-template` nếu không).
     * `DISAMBIGUATE` → dừng hỏi người dùng chọn 1 trong top 2–3 kèm lý do (không tự đoán).
     * `NO_MATCH` → chuyển sang Canva AI `create-design` với `brief` + `format` + `outline` + `brand_kit_id` + `references[]` (tối đa 10).
   - **Nhánh Local fallback** (Canva không khả dụng, `template_source: local`, hoặc người dùng yêu cầu `.pptx`/`.html` offline):
     * Chạy `python skills/slide-slop/scripts/template_matcher.py match-local --profile .anti-slop/content_profile.json --out .anti-slop/template_selection.json`.
     * `SELECTED` → dùng `mapped_style_id` (nếu `standard-clean` fallback phải có lý do rõ, không âm thầm ép). `DISAMBIGUATE` → hỏi người dùng. `NO_MATCH` → hỏi người dùng chọn archetype/style.
2. **Complexity & Diagram Gate (input độ phức tạp cao — kit chính Mermaid IR):**
   ```powershell
   python skills/slide-slop/scripts/diagram_planner.py `
     --input <source_file> --evidence <evidence_dir> `
     --out-plan .anti-slop/diagram_plan.json `
     --out-clarifications .anti-slop/clarifications.json
   ```
   - **Kit chính (`mermaid_adapter.py`):** nếu input có block ` ```mermaid ` / `.mmd` → parse trực tiếp bằng `parse_mermaid()` thành AST `MermaidDocument` (flowchart/graph, timeline, quadrantChart, xychart-beta; loại khác báo lỗi và hỏi). Nếu input chỉ là text/bảng → trích cấu trúc có kiểm chứng rồi xuất canonical `mermaid_source` vào `diagram_draft` + `mermaid_ir` trong `diagram_plan.json`.
   - Chấm điểm 7 tín hiệu theo `diagram_chart_rules.yaml` (`numbers`, `steps`, `categories`, `milestones`, `cycle`, `matrix`, `dense_text`; ngưỡng `min_score: 45`); block Mermaid hợp lệ được coi là yêu cầu trực quan hóa rõ ràng.
   - Nếu `suitable_for_diagram == true` → lấy `diagram_draft` (`diagram_flowchart`, `diagram_horizontal_bar`, `diagram_vertical_bar`, `diagram_timeline`, `diagram_pipeline`, `diagram_funnel`, `diagram_matrix`, `diagram_flywheel`, `diagram_pillars`, `diagram_table`) đưa vào `slide_spec.json` (có thể dùng `--inject-into <spec.json> --out-spec <spec_out.json>`).
   - Nếu không phù hợp → dùng `fallback_mode` (`hero_metric`, `statement/bullets`, `table`, `split_across_slides`) — không ép vẽ biểu đồ khi dữ liệu không hợp.
   - Màu `classDef`/`style`/`themeVariables` của Mermaid bị map sang palette brand/NDR (chặn tím gradient/x100 theo `diagram_kits_customization.md`).
3. **Mid-process Clarification Gate (báo lại khi chưa rõ):**
   - Đọc `.anti-slop/clarifications.json` (và trường `clarifications` trong `template_selection.json` / `diagram_plan.json`).
   - Nếu có bất kỳ câu hỏi nào `blocking: true` (kể cả `stage: template_selection` hoặc thiếu `surface_mode`) → **DỪNG**, báo người dùng theo mẫu `CẦN XÁC NHẬN TRƯỚC KHI RENDER` trong `references/clarification_protocol.md`; **không tự đoán số/đơn vị/trục/quan hệ/nền/template**, không ghi đè `.pptx`/design chính thức.
   - Nếu chỉ có câu hỏi `blocking: false` (vd thiếu `evidence_dir` → gắn `UNVERIFIED`) → tiếp tục vẽ nhưng báo `LƯU Ý KIỂM CHỨNG` rõ ràng.
4. Lập **`slide_spec.json`** khớp `schemas/slide_spec.schema.json` (nếu có diagram thì kèm `diagram_provenance`/`evidence_state`/`source_citation`; nếu dùng template/Canva kèm block `template` gồm `source`, `canva_template_id`/`canva_design_id`, `brand_kit_id`, `match_score`, `surface_mode`). **Cấm in tên file đầu vào thô hoặc đường dẫn máy cục bộ** (`results.csv`, `source.md`, `D:\...`, `.anti-slop/...`, `*.pdf`) lên chữ hiển thị hoặc `source_citation` trên slide — luôn đổi sang tên nguồn tự nhiên cho người đọc (chỉ giữ tên file gốc trong `speaker_notes`/log nếu cần đối chiếu).
5. **Anti-Fabrication Gate (trước khi render/gửi Canva):**
   ```powershell
   python skills/slide-slop/scripts/check_anti_fabrication.py `
     --spec .anti-slop/slide_spec.json --source <source_file> --evidence <evidence_dir> `
     --plan .anti-slop/diagram_plan.json --strict
   ```
   - Đọc `.anti-slop/anti_fab_report.json` và `.anti-slop/slop_findings.json`.
   - Có finding `hard_gate` (`SLIDE-FACT-01`, `SLIDE-FACT-10`, `SLIDE-FACT-14`, `SLIDE-FACT-15`, `SLIDE-FACT-16`, `SLIDE-DIAG-01`, `SLIDE-MATH-02`) → **BLOCKED**: sửa theo nguồn hoặc dừng hỏi người dùng; không được bỏ qua.
   - Không có `evidence_dir` → số liệu từ input phải gắn nhãn `UNVERIFIED`, không được ghi `VERIFIED`.
6. **Tạo / Render theo nhánh đã chọn:**
   - **Nhánh Canva (`output_format: canva` hoặc Canva-first đã chọn):**
     * Chạy `skills/slide-slop/scripts/canva_bridge.py build-payload --mode create-design|autofill ...` để tạo payload hợp lệ offline (không tự bịa field, không đưa URL text vào field image/video, mặc định tạo bản mới). Builder tự ánh xạ `math_latex` và công thức Unicode trong `bullets`/`callout` qua `formula_mapper.py` → `render_math_png.py` của Minh (PNG trong suốt 300 DPI, font `dejavuserif` để giữ đủ glyph tiếng Việt/Hy Lạp, `.anti-slop/math/`); template có field ảnh công thức thì upload bằng `create-upload-url` + `upload-asset-from-url` rồi điền `asset_id` qua `math_asset_map` / `math_asset_id`. `verify` chặn `SLIDE-MATH-02` nếu Canva còn công thức dạng text hoặc raw LaTeX.
     * Gọi Canva MCP tools theo đúng thứ tự trong `references/canva_template_routing.md` (`get-brand-template-dataset` → `autofill-design` nếu template có dataset; hoặc `create-design-from-brand-template`; hoặc `create-design` + poll `get-create-design-async-job` theo `polling_policy.wait_seconds`).
     * **Bắt buộc hậu kiểm:** gọi `read-design` (lưu `.anti-slop/canva_read_design.json`) → chạy `canva_bridge.py verify --spec .anti-slop/slide_spec.json --canva-read .anti-slop/canva_read_design.json --out .anti-slop/canva_verify_report.json --findings-out .anti-slop/slop_findings.json --strict`. Nếu có lỗi → sửa qua `read-design(open_transaction=true)` + `edit-design` rồi verify lại (không ghi đè bản gốc khi chưa xác nhận).
   - **Nhánh Local (`.pptx`/`.html`):** gọi `skills/slide-slop/scripts/pptx_adapter.py` (chính) và `skills/slide-slop/html/html_adapter.py` (nếu yêu cầu preview). Công thức tường minh (`math_latex`) và công thức Unicode nhúng trong `bullets`/`callout` được ánh xạ qua `formula_mapper.py` → `render_math_png.py` của Minh (PNG trong suốt 300 DPI, font `dejavuserif` cố định vì `cm`/`stix` thiếu glyph tiếng Việt; đa dòng xếp dọc thành 1 PNG) vào `math_png_path`, thay bằng ảnh công thức thay vì glyph công thức thô trong font slide (PPTX nhúng ảnh ở mọi style gồm `western-keynote`, HTML nhúng data URI base64; riêng `academic-defense` dùng thêm OMML soạn sửa được từ `render_math_omml.py` với PNG fallback, công thức đa dòng giữ dạng ảnh). Layout `diagram_*` được render native bởi `skills/slide-slop/layouts/diagram_engine.py` (lưới 4pt/8pt, nối 0-gap, ARC mượt cho flywheel, tương phản >= 4.5:1, 0 gradient).
7. Chạy `skills/slide-slop/scripts/check_slide_slop.py` + `core/score_engine.py` và (nếu có Canva) `canva_bridge.py verify`; nhắc chạy thêm `check_anti_fabrication.py --pptx <out.pptx>` để xác nhận đạt ngưỡng `READY` / `ACCEPTABLE` và 0 vi phạm chống bịa. Báo cáo rõ template/archetype đã chọn, lý do match, link Canva/file đầu ra và Slop Score. Khi được yêu cầu chấm riêng trình bày, dùng bộ chấm ở phần Load Scope thay vì dùng kết quả audit dữ kiện làm điểm Slop; báo Template Score riêng nếu đã xem bản render.

## Workflow `FIX`
1. **Nếu đích là Canva design (URL/ID hoặc `design_id`):**
   - Phân giải shortlink (nếu có) → gọi `read-design` (kèm text + thumbnails) lưu `.anti-slop/canva_read_design.json`.
   - Tạo/đối chiếu `slide_spec` nguồn (nếu có) và chạy `canva_bridge.py verify` → xem `SLIDE-CANVA-01..04` & Slop Score (Trước).
   - **Điểm dừng `@Người làm duyệt`:** xác nhận danh sách lỗi cần sửa.
   - Mở editing transaction (`read-design(open_transaction=true)`), áp dụng sửa text/số liệu qua `edit-design` (không bịa số thay thế; thiếu dữ kiện thì hỏi), xem thumbnail, commit.
   - Gọi `read-design` + `canva_bridge.py verify` lại → báo Slop Score (Sau), diff tóm tắt và link Canva.
2. **Nếu đích là file `.pptx`/`.html` (luồng thống nhất `FIX → extract → GUARD`):**
   - Lưu bản gốc `.bak` vào `.anti-slop/backup/`.
   - Chạy `skills/slide-slop/scripts/check_slide_slop.py` → xuất `slop_findings.json` & **Slop Score (Trước)**.
   - **Điểm dừng `@Người làm duyệt` (bắt buộc hỏi cả khi đã nêu rõ `style_id`):** xác nhận danh sách lỗi cần sửa và hỏi đúng **2 lựa chọn về template gốc** (gộp chung lượt với `style_id` / `surface_mode` nếu đang hỏi set up, không tách thêm lượt):
     * **Có — Giữ template gốc:** chạy `extract_template.py --input <target.pptx> --mode hybrid --out-profile .anti-slop/template_profile.json` để giữ logo, màu, nền nhận diện và vùng an toàn `safe_zones`, rồi dựng lại phần thân sạch theo style đã chọn. *(Lưu ý: `western-keynote` hiện chưa hỗ trợ ghép ảnh `backgrounds` PNG — nếu chọn giữ template với `western-keynote`, báo rõ chỉ trích màu/font `tokens_only` hoặc hỏi người dùng có muốn chuyển sang `academic-defense`/`jp-corporate`.)*
     * **Không — Dựng mới theo style đã chọn:** không trích/dán nền gốc; chỉ trích nội dung, bảng, công thức, ảnh nội dung và speaker notes rồi dựng mới hoàn toàn theo giao diện thuần của style.
     * Chưa có câu trả lời thì **không** tự mặc định bỏ hoặc giữ template gốc (chỉ tự chọn mặc định khi người dùng nói rõ bỏ qua bước hỏi).
   - **Mặc định khi đổi style, làm lại bố cục, hoặc sửa nhiều lỗi (kể cả sơ đồ/công thức/bảng):** chạy chung đúng luồng `GUARD`:
     * Nếu người dùng chọn **Có (giữ template gốc)**: chạy `python skills/slide-slop/scripts/extract_template.py --input <target.pptx> --mode hybrid --out-profile .anti-slop/template_profile.json` (dùng `tokens_only` nếu `style_id == western-keynote`).
     * Trích nội dung + bảng + công thức + ảnh + speaker notes: `python skills/slide-slop/scripts/extract_spec_from_pptx.py --input <target.pptx> --style <style_id> --out-spec .anti-slop/slide_spec.json --assets-dir .anti-slop/extracted_assets --out-source .anti-slop/extracted_source.md [--export-vector-slides]`.
     * Chỉnh `slide_spec.json` khớp layout của đúng style đã chọn (giữ nguyên 100% số liệu/hình gốc, không tự bịa số hay nguồn) → chạy tiếp từ bước 5 của Workflow `GUARD` (`check_anti_fabrication.py` → `pptx_adapter.py` + `html_adapter.py` → `check_slide_slop.py` → **mở ảnh render kiểm tra trực quan** không đè chữ/lệch tương phản trước khi bàn giao).
   - **Ngoại lệ vá nhẹ tại chỗ (`fix_slide_inplace.py`):** **chỉ** dùng khi người dùng yêu cầu giữ nguyên từng pixel layout cũ để sửa 1–2 lỗi nhỏ (typo, cụm sáo rỗng, 1 trích dẫn thiếu). **Cấm** dùng `fix_slide_inplace.py` để đổi style hoặc ép tăng cỡ chữ lên slide có bố cục/biểu đồ phức tạp.
   - Re-scan `check_slide_slop.py` + `check_anti_fabrication.py` + báo riêng **Script Score** và **Judge Score** (`score_slide_review.py`; nếu chưa chạy Judge thì ghi rõ `PENDING_JUDGE`, không báo "xong" khi chưa kiểm tra ảnh render).

## Mid-Process Clarification, Anti-Fabrication & Canva Outputs
- `.anti-slop/content_profile.json` — hồ sơ nội dung trích từ brief/source/slide_spec (`language`, `density`, `purposes`, `domains`, `audience`, `visual_needs`, `surface_mode_hint`, `canva_search_queries`).
- `.anti-slop/template_selection.json` — kết quả định tuyến template (`status: SELECTED | DISAMBIGUATE | NO_MATCH`, `selected_source`, `selected_id`, `match_score`, `margin`, `reasons[]`, `candidates[]`, `recommended_action`, `canva_hints`).
- `.anti-slop/canva_payload.json`, `.anti-slop/canva_read_design.json`, `.anti-slop/canva_verify_report.json` — payload Canva đã kiểm offline, snapshot `read-design`, và báo cáo kiểm chứng `SLIDE-CANVA-01..04` + Slop Score.
- `.anti-slop/diagram_plan.json` — bắt buộc đủ khóa `complexity`, `suitable_for_diagram`, `recommended_visual`, `reason`, `diagram_draft`, `clarifications`; kèm `mermaid_ir` (`primary_kit: mermaid`, `diagram_type`, `source`, `directives`, `diagnostics`).
- `.anti-slop/clarifications.json` — `status: NEEDS_CLARIFICATION | CLEAR`, `blocking`, danh sách câu hỏi từng `stage` (`preflight | template_selection | complexity_gate | diagram_gate | anti_fabrication | render`).
- `.anti-slop/anti_fab_report.json` + `.anti-slop/slop_findings.json` — kết quả kiểm tra `SLIDE-FACT-01..18`, `SLIDE-DIAG-01..04`, `SLIDE-CANVA-01..04` và Slop Score khóa theo SHA-256 file đích hoặc Canva design metadata.
- Quy tắc chống bịa cốt lõi: `NO_INVENTED_NUMBERS`, `NO_INVENTED_CHART_DATA`, `NO_INVENTED_SOURCES`, `NO_INVENTED_RELATIONSHIPS`, `NO_INVENTED_DIAGRAM_STRUCTURE`, `NO_SILENT_CONFLICT_RESOLUTION`, `NO_INVENTED_UNITS_OR_AXES`, `NO_UNSUPPORTED_PERCENTAGE`, `NO_EXTRAPOLATION`, `NO_SILENT_UNVERIFIED_UPGRADE`.

## Owner M4 (Bảo) — Sprint 1 Checklist
- **S1-15:** `html/html_adapter.py` + `html/templates/preview_base.html` xuất HTML 16:9 offline tự chứa.
- **S1-16:** `styles/western-keynote.yaml` + `layouts/western_keynote.py` (+ `brand_logo_engine.py`) đủ 10/20/30, `notes_slide` 100%, layout `corp_*` & `ndr_*` cho slide doanh nghiệp có logo.
- **S1-17:** 1 lệnh xuất `.html` offline + `speaker_notes.md` cho cả 5 style.
- **S1-18:** Test chéo `standard-clean`, kiểm tra preview `.html` và mở thật `.pptx` trên PowerPoint/Google Slides.
- **S1-19:** Duy trì phiếu I/O, 8 lỗi Slop & Feature riêng `western-keynote`.
- Chi tiết đầy đủ: `skills/slide-slop/references/m4_western_keynote_sprint.md`.
