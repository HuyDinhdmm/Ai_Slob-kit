"""Route a local slide PDF, then render safe HTML or retain the exact PDF page visually."""
from __future__ import annotations

import argparse
import base64
import html
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[3]
TEMPLATE = Path(__file__).with_name('pdf_preview.html')
MAX_PAGES = 120
MAX_PDF_BYTES = 80 * 1024 * 1024
MAX_RENDER_BYTES = 64 * 1024 * 1024
CSS_HEX = re.compile(r'#[0-9a-fA-F]{6}\Z')
RAW_MATH = re.compile(r'\\(?:frac|sqrt|begin|sum|int)\b|\\\(|\\\[')
CONTROL_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')
SIMPLE_LAYOUTS = {'bullets', 'statement', 'cover', 'cta', 'table', 'diagram_table'}
STRUCTURED_FIELDS = {'index', 'layout', 'title', 'title_kind', 'section', 'subtitle', 'bullets', 'table',
                     'callout', 'source_citation', 'speaker_notes', 'is_appendix', 'max_chars', 'surface'}

sys.path.insert(0, str(ROOT))
import yaml
from core.route_request import route_request
from slide_style import CANVAS_HEIGHT_IN, canvas_variables, chrome, presentation_tokens


def esc(value: str) -> str:
    return html.escape(value, quote=True)


def logical(text: str) -> str:
    # Only normalize NFC and layout whitespace, never numeric signs, punctuation or units.
    return ' '.join(unicodedata.normalize('NFC', text).split())


def spec_input(path: Path | None) -> dict[str, Any]:
    if not path:
        return {}
    import jsonschema

    spec = json.loads(path.read_text(encoding='utf-8'))
    schema = json.loads((ROOT / 'schemas/slide_spec.schema.json').read_text(encoding='utf-8'))
    # An explicit null in an optional sidecar field means it was not supplied.
    # Required fields and non-null values still go through the normal schema checks.
    def without_optional_nulls(data: Any, shape: dict[str, Any]) -> Any:
        if not isinstance(data, dict):
            return data
        required = shape.get('required', ())
        return {key: value for key, value in data.items() if value is not None or key in required}

    spec = without_optional_nulls(spec, schema)
    if isinstance(spec, dict):
        properties = schema['properties']
        if 'meta' in spec:
            spec['meta'] = without_optional_nulls(spec['meta'], properties['meta'])
        if isinstance(spec.get('slides'), list):
            slide_schema = properties['slides']['items']
            spec['slides'] = [without_optional_nulls(slide, slide_schema) for slide in spec['slides']]
    try:
        jsonschema.validate(spec, schema)
    except jsonschema.ValidationError as exc:
        raise ValueError(f'Spec không hợp lệ tại {exc.json_path}: {exc.message}') from None
    return spec


def load_style(route: dict[str, Any]) -> dict[str, Any]:
    if route.get('skill_entry') != 'skills/slide-slop/SKILL.md':
        raise ValueError('Router không chọn slide-slop.')
    path = (ROOT / route['style_file']).resolve()
    if path.parent != (ROOT / 'skills/slide-slop/styles').resolve():
        raise ValueError('Style file nằm ngoài slide-slop/styles.')
    style = yaml.safe_load(path.read_text(encoding='utf-8'))
    if style.get('style_id') != route['resolved_style_id']:
        raise ValueError('Style file không khớp định danh router.')
    return style


def sanitize_pdf_text(text: str) -> str:
    return CONTROL_CHARS_RE.sub('', text)


def is_garbled_pdf_text(text: str) -> bool:
    """Detect broken PDF ToUnicode CMap text (excessive control/symbol bytes, very few letters)."""
    if not text:
        return False
    ctrl_count = len(CONTROL_CHARS_RE.findall(text))
    if ctrl_count >= 5:
        return True
    sample = ' '.join(sanitize_pdf_text(text).split())[:600]
    if len(sample) < 40:
        return False
    alpha = sum(ch.isalpha() for ch in sample)
    punct = sum(ch in '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~' for ch in sample)
    return punct > max(20, alpha * 0.6)


def extract(page: Any, pdf: Any) -> tuple[list[str], str, list[str]]:
    data = page.get_text('dict', flags=pdf.TEXTFLAGS_DICT & ~pdf.TEXT_PRESERVE_IMAGES, sort=True)
    blocks: list[tuple[Any, str, float]] = []
    reasons: list[str] = []
    raw_joined: list[str] = []
    for block in data['blocks']:
        lines = block.get('lines') or []
        spans = [span for line in lines for span in line['spans'] if span['text'].strip()]
        raw_text = '\n'.join(''.join(span['text'] for span in line['spans']).strip() for line in lines).strip()
        if not raw_text:
            continue
        raw_joined.append(raw_text)
        text = sanitize_pdf_text(raw_text).strip()
        if not text:
            continue
        if any(line.get('dir', (1, 0))[0] < .98 for line in lines):
            reasons.append('ROTATED_TEXT')
        if len({(span['font'], round(span['size'], 1), span['color']) for span in spans}) > 1:
            reasons.append('MIXED_TYPOGRAPHY')
        if any(span['bbox'][0] < -1 or span['bbox'][1] < -1 or
               span['bbox'][2] > page.rect.width + 1 or span['bbox'][3] > page.rect.height + 1 for span in spans):
            reasons.append('TEXT_OUTSIDE_PAGE')
        if len(lines) > 1 and any(a['bbox'][3] > b['bbox'][1] + 3 and a['bbox'][0] > b['bbox'][2]
                                  for a, b in zip(lines, lines[1:])):
            reasons.append('COMPLEX_READING_ORDER')
        blocks.append((block['bbox'], text, max(span['size'] for span in spans)))
    for i, (a, _, _) in enumerate(blocks):
        for b, _, _ in blocks[i + 1:]:
            if min(a[3], b[3]) - max(a[1], b[1]) > 3:
                reasons.append('COMPLEX_READING_ORDER')
                break
    if page.rotation:
        reasons.append('ROTATED_PAGE')
    if page.get_image_info() or page.first_annot is not None or page.first_widget is not None:
        reasons.append('SOURCE_VISUAL')
    for drawing in page.get_drawings():
        # A solid full-page background is not a chart or decorative shape.
        items = drawing.get('items') or []
        bbox = drawing['rect']
        if not (drawing.get('type') == 'f' and len(items) == 1 and items[0][0] == 're'
                and bbox.x0 <= 1 and bbox.y0 <= 1 and bbox.x1 >= page.rect.width - 1
                and bbox.y1 >= page.rect.height - 1):
            reasons.append('SOURCE_VISUAL')
            break
    if not blocks:
        reasons.append('NO_TEXT_LAYER')
    if any('\ufffd' in text or RAW_MATH.search(text) for _, text, _ in blocks):
        reasons.append('TEXT_OR_FORMULA_NEEDS_REVIEW')
    if is_garbled_pdf_text('\n'.join(raw_joined)):
        reasons.append('BROKEN_TEXT_ENCODING')
    title = ''
    if blocks:
        first = blocks[0]
        if '\n' not in first[1] and len(first[1]) <= 180:
            if len(blocks) == 1 or first[2] >= max(b[2] for b in blocks[1:]) * 1.15:
                title = first[1]
    if not title and blocks:
        reasons.append('TITLE_OR_HIERARCHY_UNCLEAR')
    return [text for _, text, _ in blocks], title, list(dict.fromkeys(reasons))


def table_data(slide: dict[str, Any]) -> list[list[str]]:
    table = slide.get('table')
    if not table:
        return []
    headers, rows = table.get('headers'), table.get('rows')
    if not isinstance(headers, list) or not headers or not isinstance(rows, list) or not rows:
        raise ValueError('SPEC_TABLE_UNSUPPORTED')
    grid = [headers, *rows]
    if any(not isinstance(row, list) or len(row) != len(headers) or
           any(type(cell) not in (str, int, float) for cell in row) for row in grid):
        raise ValueError('SPEC_TABLE_UNSUPPORTED')
    return [[str(cell) for cell in row] for row in grid]


def choose_content(blocks: list[str], title: str, source: dict[str, Any] | None,
                   spec: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    if source is None:
        content: dict[str, Any] = {'title': title, 'paragraphs': blocks[1:] if title else blocks}
        return content, []

    if (source.get('layout') or 'bullets') not in SIMPLE_LAYOUTS or any(
        val not in (None, '', [], {}, False) for key, val in source.items() if key not in STRUCTURED_FIELDS
    ) or spec.get('brand') or source.get('surface') or spec.get('surface_mode'):
        return {}, ['SPEC_LAYOUT_OR_BRAND_NOT_MAPPED']
    try:
        grid = table_data(source)
    except ValueError as exc:
        return {}, [str(exc)]
    content = {k: source[k] for k in ('title', 'section', 'subtitle', 'bullets', 'callout', 'source_citation', 'is_appendix') if k in source}
    content['table'] = grid
    content['layout'] = source.get('layout') or 'bullets'
    # Footer date is rendered only if it can be bound to this exact page with the rest of the fields.
    date = (spec.get('meta') or {}).get('date_stamp') or ''
    parts = [content.get('section') or '', content['title'], content.get('subtitle') or '',
             *(content.get('bullets') or []), *(value for row in grid for value in row),
             content.get('callout') or '', content.get('source_citation') or '']
    if logical(' '.join(parts)) != logical(' '.join(blocks)):
        if date and logical(' '.join([*parts, date])) == logical(' '.join(blocks)):
            content['date_stamp'] = date
        else:
            return {}, ['SPEC_TEXT_NOT_EXACT_PAGE_MATCH']
    # A spec role may not justify hiding source text, even when a style normally suppresses it.
    return content, []


def stylesheet(style: dict[str, Any]) -> dict[str, str]:
    palette = style.get('palette') or {}
    defaults = {'bg': ('background', '#FFFFFF'), 'fg': ('text', '#17212F'), 'accent': ('accent', '#255680')}
    tokens = {k: palette.get(key, fallback) for k, (key, fallback) in defaults.items()}
    if any(not isinstance(v, str) or not CSS_HEX.fullmatch(v) for v in tokens.values()):
        raise ValueError('Palette style dùng màu không được renderer hỗ trợ.')
    return {**tokens, **presentation_tokens(style)}


def render_native(content: dict[str, Any], style: dict[str, Any], page_num: int, canvas: str) -> str:
    rules = chrome(style, content.get('layout', 'bullets'))
    out = [f'<div class="slide-frame" style="{canvas}"><article class="slide">']
    if content.get('section') and rules['section']:
        out.append(f'<p class="section">{esc(content["section"])}</p>')
    if content.get('is_appendix'):
        out.append('<p class="appendix">Phụ lục / Appendix</p>')
    out.append(f'<h2>{esc(content["title"])}</h2>')
    if content.get('subtitle'):
        out.append(f'<p class="sub">{esc(content["subtitle"])}</p>')
    if content.get('bullets'):
        out.append('<ul>' + ''.join(f'<li>{esc(x)}</li>' for x in content['bullets']) + '</ul>')
    out.extend(f'<p>{esc(x).replace(chr(10), "<br>")}</p>' for x in content.get('paragraphs', []))
    if content.get('table'):
        header, *rows = content['table']
        head = ''.join(f'<th scope="col">{esc(cell)}</th>' for cell in header)
        body = ''.join('<tr>' + ''.join(f'<td>{esc(cell)}</td>' for cell in row) + '</tr>' for row in rows)
        out.append(f'<div class="table-scroll" tabindex="0" aria-label="Bảng dữ liệu"><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>')
    if content.get('callout'):
        out.append(f'<p class="sub">{esc(content["callout"])}</p>')
    footer = [content[k] for k in ('source_citation', 'date_stamp') if content.get(k)]
    visible = footer if rules['citation'] else []
    if rules['page_number']:
        visible = [*visible, str(page_num)]
    if visible:
        out.append('<p class="attribution">' + ''.join(f'<span>{esc(x)}</span>' for x in visible) + '</p>')
    out.append('</article></div>')
    # Retain original source text without putting forbidden header/footer chrome on the slide.
    outside = ([content['section']] if content.get('section') and not rules['section'] else [])
    if not rules['citation']:
        outside.extend(footer)
    if outside:
        out.append('<details class="source-context" open><summary>Ngữ cảnh và nguồn từ PDF</summary>'
                   + ''.join(f'<p>{esc(x)}</p>' for x in outside) + '</details>')
    return ''.join(out)


def snapshot(page: Any, pdf: Any) -> bytes:
    side = max(page.rect.width, page.rect.height)
    if side <= 0:
        raise ValueError('Kích thước trang PDF không hợp lệ.')
    scale = 1600 / side
    return page.get_pixmap(matrix=pdf.Matrix(scale, scale), colorspace=pdf.csRGB, alpha=False).tobytes('png')


def convert(args: argparse.Namespace) -> tuple[dict[str, Any], str | None]:
    try:
        import pymupdf as pdf
    except ImportError:
        raise ValueError('Cần PyMuPDF đã được phê duyệt trong môi trường. Converter không tự cài thư viện.') from None
    spec = spec_input(args.spec)
    if args.pdf.stat().st_size > MAX_PDF_BYTES:
        raise ValueError('PDF lớn hơn 80 MiB; hãy chia bản nguồn trước khi chuyển.')
    with pdf.open(args.pdf, filetype='pdf') as doc:
        if not doc.is_pdf or doc.is_repaired or doc.needs_pass or not 1 <= doc.page_count <= MAX_PAGES:
            raise ValueError('Cần PDF hợp lệ, không mã hóa và có từ 1 đến 120 trang.')
        spec_style = spec.get('style_id')
        language = args.lang or spec.get('language') or 'vi'
        chosen = args.style if args.style != 'auto' else spec_style or 'auto'
        # Use a small excerpt only if no audience/brief and no known source style.
        excerpt = '' if chosen != 'auto' or args.hint or args.audience else ' '.join(
            doc[i].get_text(sort=True)[:900] for i in range(min(2, doc.page_count))
        )
        route = route_request({'output_type': 'slide', 'mode': 'FIX', 'language': language,
                               'style_id': chosen, 'style_hint': args.hint, 'audience': args.audience, 'brief': excerpt})
        report: dict[str, Any] = {'status': route['status'], 'pdf': args.pdf.name, 'page_count': doc.page_count,
                                  'routing': route, 'pages': [], 'warnings': []}
        if route['status'] != 'ROUTED':
            return report, None
        style = load_style(route)
        slides = spec.get('slides')
        if slides and len(slides) != doc.page_count:
            raise ValueError('Số slide trong spec không khớp số trang PDF; không thể ghép an toàn.')
        if spec_style and spec_style != style['style_id']:
            report['warnings'].append('STYLE_OVERRIDE_EXPLICIT')
        if style.get('require_appendix') and not any(s.get('is_appendix') for s in slides or []):
            report['warnings'].append('APPENDIX_NOT_CONFIRMED')
        if style.get('require_risk_section') and not any(
            re.search(r'\brủi ro\b|\brisks?\b|リスク', s.get('section', ''), re.I) for s in slides or []
        ):
            report['warnings'].append('RISK_SECTION_NOT_CONFIRMED')
        parts: list[str] = []
        total_images = 0
        for i, page in enumerate(doc, 1):
            blocks, title, reasons = extract(page, pdf)
            source = slides[i - 1] if slides else None
            content, review = choose_content(blocks, title, source, spec)
            if source is not None and not review and content.get('title') and 'TITLE_OR_HIERARCHY_UNCLEAR' in reasons:
                reasons.remove('TITLE_OR_HIERARCHY_UNCLEAR')
            reasons.extend(review)
            warnings: list[str] = []
            if page.first_link is not None:
                warnings.append('SOURCE_LINKS_NOT_REBUILT')
            words = len(' '.join(blocks).split())
            if style.get('max_words_per_slide') and words > style['max_words_per_slide']:
                warnings.append('STYLE_DENSITY_LIMIT')
                reasons.append('PRESERVE_OVER_DENSITY_LIMIT')
            if (style.get('require_citation') and not content.get('source_citation')):
                warnings.append('CITATION_NOT_CONFIRMED')
            if style.get('require_date_stamp') and not content.get('date_stamp'):
                warnings.append('DATE_NOT_CONFIRMED')
            if style.get('require_breadcrumb') and not content.get('section'):
                warnings.append('BREADCRUMB_NOT_CONFIRMED')
            # Notes are from the matching sidecar only; a PDF does not contain speaker notes.
            notes = (source or {}).get('speaker_notes', '') if source is not None and not review and blocks else ''
            if style.get('require_speaker_notes') and not notes:
                warnings.append('SPEAKER_NOTES_NOT_AVAILABLE')
            ratio = page.rect.width / page.rect.height
            if not 1 <= ratio <= 2.5:
                reasons.append('PAGE_RATIO_OUTSIDE_SLIDE_RANGE')
            if args.preserve_pages:
                reasons.append('PRESERVE_PAGES_REQUESTED')
            reasons = list(dict.fromkeys(reasons))
            page_title = f'Trang {i}'
            if reasons:
                image = snapshot(page, pdf)
                total_images += len(image)
                if total_images > MAX_RENDER_BYTES:
                    raise ValueError('Ảnh các trang vượt 64 MiB; hãy chuyển PDF thành từng phần nhỏ hơn.')
                data = base64.b64encode(image).decode('ascii')
                fragment = (f'<figure class="facsimile"><img class="source-image" alt="Bản hình trang {i} của PDF" src="data:image/png;base64,{data}">'
                            '<figcaption class="source-caption">Giữ nguyên hình trang PDF; không dựng lại các chi tiết chưa xác nhận.</figcaption></figure>')
                if 'BROKEN_TEXT_ENCODING' in reasons:
                    warnings.append('BROKEN_TEXT_ENCODING')
                    fragment += (
                        '<details><summary>Văn bản trích từ PDF</summary>'
                        '<p>Font trong PDF bị lỗi bảng mã (ToUnicode CMap); đã bỏ phần ký tự rác và giữ nguyên ảnh gốc của trang.</p></details>'
                    )
                elif blocks:
                    fragment += f'<details><summary>Văn bản trích từ PDF (có thể sai thứ tự đọc)</summary><p>{esc(chr(10).join(blocks))}</p></details>'
                if 'NO_TEXT_LAYER' in reasons:
                    warnings.append('SCAN_OR_NO_EXTRACTABLE_TEXT')
                mode = 'source_page'
            else:
                fragment = render_native(content, style, i, canvas_variables(ratio * CANVAS_HEIGHT_IN))
                mode = 'structured_html'
                page_title = content['title']
            if notes:
                fragment += f'<details class="notes"><summary>Lời dẫn từ spec</summary><p>{esc(notes)}</p></details>'
            parts.append(f'<section class="sheet" id="page-{i}" aria-label="{esc(page_title)}">{fragment}</section>')
            report['pages'].append({'page': i, 'mode': mode, 'reasons': reasons, 'warnings': warnings,
                                    'source_size_pt': [page.rect.width, page.rect.height]})
        report['structured_pages'] = sum(p['mode'] == 'structured_html' for p in report['pages'])
        report['source_pages'] = doc.page_count - report['structured_pages']
        report['status'] = 'REVIEW_REQUIRED' if report['warnings'] or any(p['reasons'] or p['warnings'] for p in report['pages']) else 'CONVERTED'
    label = f'{style.get("display_name", style["style_id"])} · {report["page_count"]} trang'
    fields = {**stylesheet(style), 'language': esc(language), 'title': esc(args.pdf.stem), 'style_id': esc(style['style_id']),
              'style_label': esc(label), 'pages': '\n'.join(parts),
              'nav': ''.join(f'<a href="#page-{i}">Trang {i}</a>' for i in range(1, report['page_count'] + 1))}
    rendered = re.sub(r'\$([a-z_]+)\b', lambda m: fields.get(m[1], m[0]), TEMPLATE.read_text(encoding='utf-8'))
    return report, rendered


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pdf', required=True, type=Path)
    parser.add_argument('--spec', type=Path, help='Optional original slide_spec.json, one slide per PDF page')
    parser.add_argument('--style', default='auto')
    parser.add_argument('--lang', choices=['vi', 'en', 'ja', 'multi'])
    parser.add_argument('--hint', default='')
    parser.add_argument('--audience', default='')
    parser.add_argument('--preserve-pages', action='store_true')
    parser.add_argument('--out-html', type=Path, default=Path('.anti-slop/pdf-html/index.html'))
    parser.add_argument('--out-report', type=Path, default=Path('.anti-slop/pdf-html/report.json'))
    args = parser.parse_args()
    try:
        inputs = {p.resolve() for p in (args.pdf, args.spec) if p is not None}
        if args.out_html.suffix.lower() != '.html' or args.out_report.suffix.lower() != '.json':
            raise ValueError('Đầu ra phải là .html và .json.')
        outputs = {p.resolve() for p in (args.out_html, args.out_report)}
        if len(outputs) != 2 or outputs & inputs:
            raise ValueError('Không ghi đè đầu vào hoặc dùng chung một đường dẫn đầu ra.')
        report, rendered = convert(args)
        report['output_html'] = str(args.out_html) if rendered else None
        if rendered is not None:
            args.out_html.parent.mkdir(parents=True, exist_ok=True)
            args.out_html.write_text(rendered, encoding='utf-8')
        args.out_report.parent.mkdir(parents=True, exist_ok=True)
        args.out_report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        print(json.dumps(report, ensure_ascii=True))
        return 0 if rendered is not None else 2
    except (OSError, RuntimeError, ValueError) as exc:
        print(json.dumps({'status': 'ERROR', 'reason': str(exc)}, ensure_ascii=True), file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
