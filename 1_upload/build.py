"""content/의 글, PPT, 애니메이션을 읽어 _site/에 책 한 권의 사이트를 만든다."""
import re
import shutil
import subprocess
import tempfile
import unicodedata
from html import escape
from pathlib import Path
from urllib.parse import quote

import markdown
import yaml
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
OUT = ROOT / '_site'


def warn(message):
    # GitHub Actions 실행 화면에 노란 경고로 표시된다.
    print(f'::warning::{message}')


def find_upload(url):
    """'/files/ppt/a.pptx' 같은 주소를 저장소 안의 실제 파일로 바꾼다."""
    path = (ROOT / str(url or '').lstrip('/')).resolve()
    if not path.is_relative_to(ROOT / 'files'):
        return None
    if path.is_file():
        return path
    # 한글 파일명은 컴퓨터마다 글자 조합 방식이 달라서 통일한 뒤 비교한다.
    if path.parent.is_dir():
        wanted = unicodedata.normalize('NFC', path.name)
        for other in path.parent.iterdir():
            if unicodedata.normalize('NFC', other.name) == wanted:
                return other
    return None


def notice(message):
    return f'<p class="notice">{escape(message)}</p>'


# ── 내용 조각 ────────────────────────────────────────────

def render_text(section, base):
    html = markdown.markdown(section.get('body') or '', extensions=['tables', 'fenced_code', 'sane_lists'])
    html = re.sub(r'(src|href)="/files/', rf'\1="{base}files/', html)
    return f'<div class="prose">{html}</div>'


def note_html(slide):
    text = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide and slide.notes_slide.notes_text_frame else ''
    lines = [line.strip() for line in re.split(r'[\n\v]', text)]
    return ''.join(f'<p>{escape(line)}</p>' for line in lines if line)


def slide_title(slide, number):
    shape = slide.shapes.title
    title = ' '.join(shape.text_frame.text.split()) if shape is not None else ''
    return title or f'슬라이드 {number}'


def render_ppt(section, base, slug):
    source = find_upload(section.get('file'))
    if not source:
        warn(f"PPT 파일을 찾지 못했습니다: {section.get('file')}")
        return notice('PPT 파일을 찾지 못했습니다.')
    try:
        # 숨긴 슬라이드는 PDF에 나오지 않으므로 설명글에서도 뺀다.
        slides = [s for s in Presentation(source).slides if s._element.get('show') not in ('0', 'false')]
        folder = OUT / 'slides' / slug
        folder.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as tmp:
            copy = Path(tmp) / 'deck.pptx'
            shutil.copy(source, copy)
            subprocess.run(
                ['soffice', f'-env:UserInstallation=file://{tmp}/profile', '--headless',
                 '--convert-to', 'pdf', '--outdir', tmp, str(copy)],
                check=True, timeout=300, stdout=subprocess.DEVNULL)
            subprocess.run(
                ['pdftoppm', '-jpeg', '-jpegopt', 'quality=88', '-scale-to-x', '1600', '-scale-to-y', '-1',
                 str(Path(tmp) / 'deck.pdf'), str(folder / 'slide')],
                check=True, timeout=300)
        images = sorted(folder.glob('slide-*.jpg'))
        if len(images) != len(slides):
            raise RuntimeError(f'슬라이드 {len(slides)}장 중 {len(images)}장만 그림이 됐습니다')
    except Exception as error:
        warn(f'{source.name} 변환 실패: {error}')
        return notice(f'{source.name} 파일을 변환하지 못했습니다. PowerPoint에서 다시 저장해 올려 주세요.')

    parts = []
    for number, (slide, image) in enumerate(zip(slides, images), 1):
        alt = escape(slide_title(slide, number), quote=True)
        parts.append(
            f'<figure class="slide"><img src="{base}slides/{slug}/{image.name}" alt="{alt}" loading="lazy">'
            f'<figcaption>{note_html(slide)}</figcaption></figure>')
    return ''.join(parts)


def render_animation(section, base):
    source = find_upload(section.get('file'))
    if not source:
        warn(f"애니메이션 파일을 찾지 못했습니다: {section.get('file')}")
        return notice('애니메이션 파일을 찾지 못했습니다.')
    title = escape(section.get('title') or '애니메이션', quote=True)
    src = base + quote(source.relative_to(ROOT).as_posix())
    return (f'<figure class="animation"><h2>{title}</h2>'
            f'<iframe src="{src}" title="{title}" sandbox="allow-scripts" loading="lazy"></iframe></figure>')


def render_sections(chapter, base):
    parts = []
    for index, section in enumerate(chapter['sections'], 1):
        kind = section.get('_block')
        if kind == 'text':
            parts.append(render_text(section, base))
        elif kind == 'ppt':
            parts.append(render_ppt(section, base, f"{chapter['slug']}-{index}"))
        elif kind == 'animation':
            parts.append(render_animation(section, base))
    return ''.join(parts) or notice('아직 내용이 없습니다.')


# ── 책과 페이지 ──────────────────────────────────────────

def load_chapters():
    chapters = []
    for path in (ROOT / 'content' / 'chapters').glob('*.md'):
        match = re.match(r'---\r?\n(.*?)\r?\n---', path.read_text(encoding='utf-8'), re.S)
        data = (yaml.safe_load(match[1]) if match else None) or {}
        if data.get('draft'):
            continue
        order = data.get('order')
        chapters.append({
            'slug': path.stem, 'title': str(data.get('title') or path.stem),
            'order': order if isinstance(order, (int, float)) else 9999,
            'sections': data.get('sections') or [],
        })
    return sorted(chapters, key=lambda c: (c['order'], c['slug']))


def number_label(chapter):
    return '' if chapter['order'] == 9999 else f"{chapter['order']:g}장"


def chapter_links(chapters, base, current=None):
    items = ''.join(
        f'<li><a href="{base}{quote(c["slug"])}/"{" aria-current=page" if c is current else ""}>'
        f'<span>{number_label(c)}</span>{escape(c["title"])}</a></li>' for c in chapters)
    return f'<ol class="toc">{items}</ol>'


def write_page(folder, title, base, book_title, body):
    template = (ROOT / 'theme' / 'page.html').read_text(encoding='utf-8')
    values = {'title': escape(title), 'book': escape(book_title), 'base': base, 'body': body}
    html = re.sub(r'\{\{(\w+)\}\}', lambda m: values[m[1]], template)
    target = OUT / folder
    target.mkdir(parents=True, exist_ok=True)
    (target / 'index.html').write_text(html, encoding='utf-8')


def main():
    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir()
    for name in ('images', 'animations'):
        if (ROOT / 'files' / name).is_dir():
            shutil.copytree(ROOT / 'files' / name, OUT / 'files' / name)
    shutil.copy(ROOT / 'theme' / 'style.css', OUT)
    shutil.copy(ROOT / 'theme' / 'site.js', OUT)

    book = yaml.safe_load((ROOT / 'content' / 'book.yml').read_text(encoding='utf-8')) or {}
    title = str(book.get('title') or '제목 없는 책')
    chapters = load_chapters()
    authors = f'<p class="authors">{escape(str(book["authors"]))}</p>' if book.get('authors') else ''
    write_page('', title, '', title,
               f'<main class="page"><h1>{escape(title)}</h1><p>{escape(str(book.get("description") or ""))}</p>{authors}'
               f'{chapter_links(chapters, "") if chapters else notice("아직 올린 장이 없습니다.")}</main>')

    base = '../'
    for i, chapter in enumerate(chapters):
        links = []
        if i > 0:
            links.append(f'<a class="prev" href="../{quote(chapters[i - 1]["slug"])}/">이전: {escape(chapters[i - 1]["title"])}</a>')
        if i + 1 < len(chapters):
            links.append(f'<a class="next" href="../{quote(chapters[i + 1]["slug"])}/">다음: {escape(chapters[i + 1]["title"])}</a>')
        body = (
            f'<div class="reader"><details class="side" open><summary>목차</summary>'
            f'<nav aria-label="목차">{chapter_links(chapters, base, chapter)}</nav></details>'
            f'<main><p class="number">{number_label(chapter)}</p><h1>{escape(chapter["title"])}</h1>'
            f'{render_sections(chapter, base)}<nav class="pager" aria-label="이전 장과 다음 장">{"".join(links)}</nav></main></div>')
        write_page(chapter['slug'], f'{chapter["title"]} | {title}', base, title, body)
    print('완성: _site')


if __name__ == '__main__':
    main()
