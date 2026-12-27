"""content/의 글, PPT, 애니메이션을 읽어 _site/에 책 한 권의 사이트를 만든다.

새로 올라온 PPT는 슬라이드마다 그림과 설명 칸을 만들어 장 파일에 적어 둔다.
그래서 Pages CMS에서 그 장을 다시 열면 슬라이드별로 설명을 쓸 수 있다.
"""
import hashlib
import os
import re
import shutil
import subprocess
import tempfile
import unicodedata
from html import escape
from pathlib import Path
from urllib.parse import quote

import yaml
from markdown_it import MarkdownIt
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
OUT = ROOT / '_site'
MARKDOWN = MarkdownIt('commonmark').enable(['table', 'strikethrough'])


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
    html = MARKDOWN.render(str(section.get('body') or ''))
    html = re.sub(r'(src|href)="/files/', rf'\1="{base}files/', html)
    return f'<div class="prose">{html}</div>'


def render_ppt(section, base):
    slides = section.get('slides') or []
    if not slides:
        return notice('PPT를 변환하지 못했습니다. PowerPoint에서 pptx 파일로 다시 저장해 올려 주세요.')
    parts = []
    for number, slide in enumerate(slides, 1):
        image = find_upload(slide.get('image'))
        picture = ''
        if image:
            alt = escape(str(slide.get('title') or f'슬라이드 {number}'), quote=True)
            src = base + quote(image.relative_to(ROOT).as_posix())
            picture = f'<img src="{src}" alt="{alt}" loading="lazy">'
        text = render_text({'body': slide.get('text')}, base) if slide.get('text') else ''
        parts.append(f'<figure class="slide">{picture}<figcaption>{text}</figcaption></figure>')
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
    for section in chapter['sections']:
        kind = section.get('_block')
        if kind == 'text':
            parts.append(render_text(section, base))
        elif kind == 'ppt':
            parts.append(render_ppt(section, base))
        elif kind == 'animation':
            parts.append(render_animation(section, base))
    return ''.join(parts) or notice('아직 내용이 없습니다.')


# ── PPT를 슬라이드별 그림과 설명 칸으로 바꾸기 ───────────────

CREATION_ID = '{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId'


def note_markdown(slide):
    """슬라이드 노트를 글 편집기에서 그대로 보이는 마크다운으로 바꾼다."""
    if not slide.has_notes_slide or not slide.notes_slide.notes_text_frame:
        return ''
    lines = [line.strip() for line in re.split(r'[\n\v]', slide.notes_slide.notes_text_frame.text)]
    escaped = [re.sub(r'([\\`*_\[\]<>#~|])', r'\\\1', line) for line in lines if line]
    # 줄 첫머리의 "1." 이나 "-"가 목록으로 바뀌지 않게 한다.
    return '\n\n'.join(re.sub(r'^(\d+)([.)])|^([-+])', lambda m: f'{m[1]}\\{m[2]}' if m[1] else f'\\{m[3]}', line)
                       for line in escaped)


def slide_info(slide):
    shape = slide.shapes.title
    title = ' '.join(shape.text_frame.text.split()) if shape is not None else ''
    # PowerPoint가 슬라이드마다 붙이는 고유 번호. 순서를 바꿔도 같은 슬라이드를 알아볼 수 있다.
    mark = next(slide._element.iter(CREATION_ID), None)
    key = f"c{mark.get('val')}" if mark is not None else f'{slide.slide_id}-{title}'
    return {'title': title, 'key': key, 'note': note_markdown(slide)}


def convert_ppt(source, folder):
    # 숨긴 슬라이드는 PDF에 나오지 않으므로 설명 칸도 만들지 않는다.
    slides = [slide_info(s) for s in Presentation(source).slides if s._element.get('show') not in ('0', 'false')]
    with tempfile.TemporaryDirectory() as tmp:
        shutil.copy(source, Path(tmp) / 'deck.pptx')
        subprocess.run(
            ['soffice', f'-env:UserInstallation=file://{tmp}/profile', '--headless',
             '--convert-to', 'pdf', '--outdir', tmp, str(Path(tmp) / 'deck.pptx')],
            check=True, timeout=300, stdout=subprocess.DEVNULL)
        subprocess.run(
            ['pdftoppm', '-jpeg', '-jpegopt', 'quality=85', '-scale-to-x', '1600', '-scale-to-y', '-1',
             str(Path(tmp) / 'deck.pdf'), str(Path(tmp) / 'slide')],
            check=True, timeout=300)
        images = sorted(Path(tmp).glob('slide-*.jpg'))
        if len(images) != len(slides):
            raise RuntimeError(f'슬라이드 {len(slides)}장 중 {len(images)}장만 그림이 됐습니다')
        shutil.rmtree(folder, ignore_errors=True)
        folder.mkdir(parents=True)
        for info, image in zip(slides, images):
            shutil.copy(image, folder / image.name)
            info['image'] = '/' + (folder / image.name).relative_to(ROOT).as_posix()
    return slides


def update_ppt_section(section):
    """PPT가 새로 올라왔거나 바뀌었으면 설명 칸을 다시 만든다. 바뀐 것이 있으면 True."""
    source = find_upload(section.get('file'))
    if not source:
        if section.get('file'):
            warn(f"PPT 파일을 찾지 못했습니다: {section['file']}")
        return False
    digest = hashlib.sha256(source.read_bytes()).hexdigest()[:16]
    if section.get('converted') == digest:
        return False
    try:
        slides = convert_ppt(source, ROOT / 'files' / 'slides' / digest)
    except Exception as error:
        warn(f'{source.name} 변환 실패: {error}')
        return False

    old = {slide.get('key'): slide for slide in section.get('slides') or [] if slide.get('key')}
    for slide in slides:
        before = old.pop(slide['key'], None)
        written = (before or {}).get('text') or ''
        # 저자가 쓴 설명은 그대로 두고, 손대지 않은 칸만 새 노트로 채운다.
        untouched = not written or written.strip() == (before.get('note') or '').strip()
        slide['text'] = slide['note'] if untouched else written
    for slide in old.values():
        if slide.get('text'):
            warn(f"{source.name}에서 없어진 슬라이드의 설명을 뺐습니다: {slide.get('title') or slide['key']}")
    section['slides'] = [{k: s[k] for k in ('image', 'title', 'text', 'note', 'key')} for s in slides]
    section['converted'] = digest
    return True


class Dumper(yaml.SafeDumper):
    pass


Dumper.add_representer(str, lambda d, v: d.represent_scalar('tag:yaml.org,2002:str', v, style='|' if '\n' in v else None))


def update_chapters():
    used = set()
    for path in (ROOT / 'content' / 'chapters').glob('*.md'):
        data, rest = read_chapter(path)
        sections = [s for s in data.get('sections') or [] if s.get('_block') == 'ppt']
        if any([update_ppt_section(s) for s in sections]):
            front = yaml.dump(data, Dumper=Dumper, allow_unicode=True, sort_keys=False, width=10**6)
            path.write_text(f'---\n{front}---{rest}', encoding='utf-8')
        used.update(s['converted'] for s in sections if s.get('converted'))
    # 어느 장에서도 쓰지 않는 예전 슬라이드 그림은 지운다.
    for folder in (ROOT / 'files' / 'slides').glob('*'):
        if folder.is_dir() and folder.name not in used:
            shutil.rmtree(folder)


def save_to_repository():
    """GitHub에서 실행 중이면 새로 만든 설명 칸과 그림을 저장소에 저장한다."""
    if os.environ.get('GITHUB_ACTIONS') != 'true':
        return
    git = lambda *args: subprocess.run(['git', *args], cwd=ROOT, check=True)
    git('add', '-A', 'content/chapters', 'files')
    if subprocess.run(['git', 'diff', '--cached', '--quiet'], cwd=ROOT).returncode == 0:
        return
    git('config', 'user.name', 'github-actions[bot]')
    git('config', 'user.email', '41898282+github-actions[bot]@users.noreply.github.com')
    git('commit', '-qm', 'PPT 슬라이드별 설명 칸 만들기')
    git('push')


# ── 책과 페이지 ──────────────────────────────────────────

def read_chapter(path):
    """장 파일을 입력 칸의 값과 그 뒤의 나머지 글로 나눈다."""
    content = path.read_text(encoding='utf-8')
    match = re.match(r'---\n(.*?)\n---', content, re.S)
    if not match:
        return {}, content
    return yaml.safe_load(match[1]) or {}, content[match.end():]


def load_chapters():
    chapters = []
    for path in (ROOT / 'content' / 'chapters').glob('*.md'):
        data, _ = read_chapter(path)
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
    update_chapters()
    save_to_repository()

    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir()
    for name in ('images', 'animations', 'slides'):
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
