---
name: style-router
description: Route any anti-slop request (GUARD or FIX) to the right output skill and template/style pack before running. For slide output with template routing enabled, performs content-driven template selection (Canva-first via Canva MCP + local archetype fallback) so decks are never locked into a single fixed template.
---

# Style Router

> Quy ước đường dẫn: tính từ **repo root**. Nếu chạy từ thư mục skill đã sync, xác định repo root trước (thư mục chứa `contracts/style_registry.yaml` và `core/route_request.py`).

Bắt buộc chạy trước khi thực thi bất kỳ skill output nào (`slide-slop`, `report-slop`, `text-slop`, `code-slop`, `frontend-slop`).

## Thứ tự ưu tiên
1. **`user_prompt` (cao nhất):** `style_id` chỉ định rõ hoặc tín hiệu rõ từ `style_hint` / `audience` / `brief` của người dùng.
2. **`layout`:** `layout_style_id` kế thừa từ layout/spec/template hiện có (chỉ dùng khi prompt không chỉ định rõ và không phủ định style đó).
3. **`default` (thấp nhất):** `fallback_style` (`standard-clean`) chỉ được chọn khi người dùng xác nhận (`--use-default` hoặc chọn trực tiếp).

## Quy trình (bắt buộc lặp lại nếu thiếu thông tin)
1. Kiểm tra đầu vào bằng `python core/validate_input.py --input <request.json>` (hoặc truyền inline `--mode`, `--output`, `--brief`, `--target`).
2. Chạy router:
   ```powershell
   python core/route_request.py --output <type> --mode <GUARD|FIX> --lang <vi|en|ja|multi> `
     --hint "<mô tả>" --brief "<nội dung>" [--layout-style <style_id>] [--use-default] `
     [--require-style-confirmation] `
     [--template-source auto|canva|local] [--canva-template-id <id>] [--canva-design-id <id>] `
     [--canva-url <url>] [--brand-kit-id <id>] `
     [--canva-templates-json <file>] [--canva-designs-json <file>] [--canva-brand-kits-json <file>] `
     --validate --out .anti-slop/routing_plan.json --out-selection .anti-slop/template_selection.json
   ```
   - Với `--output slide --style auto` và muốn chọn template theo nội dung (Canva-first + local fallback), truyền **`--template-source auto`** (hoặc `canva` / `local`):
     * Nếu người dùng đưa sẵn Canva URL/ID → truyền `--canva-template-id`, `--canva-design-id`, `--canva-url` (và `--brand-kit-id` nếu có) để dùng trực tiếp làm **template**. URL/ID Canva **không chốt style**: với `--style auto`, router vẫn chấm style và trả `DISAMBIGUATE` (`resolution_source: "explicit_canva"`, giữ `resolved_canva_id`/`resolved_template_source`, `clarification_questions` field `style_id`) trừ khi có `--layout-style` hợp lệ khi prompt mơ hồ hoặc `--use-default`; sau khi người dùng chọn style, gọi lại router với `--style <style_id>` + giữ nguyên các flag Canva.
     * **Khi người dùng yêu cầu hỏi set up trước khi làm** (`hỏi set up trước khi làm`, `không tự set up`, `xác nhận setup`): truyền **`--require-style-confirmation`** (`require_style_confirmation: true`). Flag này buộc router trả `DISAMBIGUATE` (`requires_style_confirmation: true`) khi `style_id=auto`, kể cả khi prompt đã rõ style hoặc có `layout_style_id`; chỉ có `style_id` tường minh hoặc `--use-default` (sau khi đã hỏi người dùng) mới cho phép `ROUTED`.
     * Sau khi gọi Canva MCP `search-brand-templates` / `search-designs` / `list-brand-kits`, truyền JSON kết quả qua `--canva-templates-json`, `--canva-designs-json`, `--canva-brand-kits-json` để router chấm điểm template Canva bằng `skills/slide-slop/scripts/template_matcher.py`.
     * Router sinh `.anti-slop/content_profile.json` (qua `template_matcher.py profile`), chấm archetype local (`skills/slide-slop/templates/archetypes.yaml`) và gợi ý `canva_hints.search_queries` + `tool_sequence`; **không** tự động ép mọi nội dung về `standard-clean`.
     * Không truyền `--template-source` thì router giữ nguyên hành vi 4 style pack chuẩn (tương thích ngược 100%).
3. Xử lý kết quả:
   - `status == "ROUTED"`: chuyển sang `skill_entry` kèm đúng `style_file` đã chọn (ghi nhận rõ `priority_source`: `user_prompt` | `layout` | `default`). Với slide có template routing: đọc thêm `resolved_archetype_id`, `resolved_template_source`, `resolved_canva_id`, `recommended_action` và `.anti-slop/template_selection.json`; tiếp tục Canva Discovery theo `skills/slide-slop/references/canva_template_routing.md` khi `canva_hints.discovery_required == true`. **Riêng `mode == FIX` với file `.pptx`/`.potx` có sẵn:** nếu người dùng chưa nói rõ, gộp hỏi thêm đúng 2 lựa chọn **có giữ template gốc hay không** (`Có` → trích `extract_template.py --mode hybrid`; `Không` → dựng mới thuần style) trước khi dựng — không âm thầm bỏ template gốc.
   - `status == "DISAMBIGUATE"` (`retry_required: true`): dừng, hỏi người dùng chọn **1 trong Top 2–3 `candidates`** (hoặc xác nhận dùng mặc định / chọn template Canva gợi ý; nếu đang `FIX` file `.pptx`/`.potx` và chưa rõ thì hỏi kèm luôn 2 lựa chọn **có giữ template gốc hay không**: `Có` / `Không`), rồi **gọi lại router** với câu trả lời mới. Khi response có `clarification_questions` với `field: "style_id"` (`blocking: true`, `requires_style_confirmation: true`), phải hỏi rõ style và gọi lại router với `--style <style_id>`; `recommended_style_id` chỉ là gợi ý, không tự chốt thay người dùng. Style active: `standard-clean`, `jp-corporate`, `academic-defense`, `western-keynote`; `consulting-mbb` đang backlog (xem `backlog_styles`).
   - `status == "NEEDS_INPUT"` (`retry_required: true`): dừng, báo rõ `reason` / `missing_fields` / `did_you_mean`, thu thập thông tin thiếu rồi **gọi lại router**.
4. Tuyệt đối không chạy skill output khi chưa có `.anti-slop/routing_plan.json` với `status == "ROUTED"`.

## Lưu ý xử lý
- Chuẩn hóa Unicode (`NFKC`) cho tiếng Việt tổ hợp và ký tự ASCII toàn chiều rộng tiếng Nhật.
- Khớp ranh giới từ cho từ khóa Latin/tiếng Việt, bỏ qua các cụm đồng âm dễ nhầm (như `cập nhật`, `chuẩn bị`) và nhận diện phủ định cục bộ (không áp dụng, tránh, `not`, `〜ではない`).
- Với `slide`, `fallback_style: standard-clean` chỉ là fallback kỹ thuật cuối cùng (phải có xác nhận người dùng qua `--use-default` hoặc chọn trực tiếp), không phải template mặc định bất biến.

## Load Scope
- Chỉ đọc `contracts/style_registry.yaml` (qua `core/route_request.py`), `schemas/request.schema.json` (khi kiểm tra đầu vào), `.anti-slop/routing_plan.json` và (với slide) `.anti-slop/template_selection.json`; không đọc `docs/`, `evals/`, hay các file `styles/*.yaml` trước khi style được chốt.
