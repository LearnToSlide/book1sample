# 스터디 책

글, PPT, 애니메이션을 [Pages CMS](https://app.pagescms.org)에서 올리면 책 페이지로 바뀌어 GitHub Pages에 공개됩니다.

- `content/`: 책 제목과 각 장의 내용 (Pages CMS가 저장하는 곳)
- `files/`: 올린 PPT, 그림, 애니메이션
- `animation-template.html`: 애니메이션 틀. AI에 첨부해서 씁니다.
- `build.py`, `theme/`: 책 페이지를 만드는 프로그램과 디자인
- `.pages.yml`: Pages CMS 입력 화면 설정
- `.github/workflows/publish.yml`: 저장할 때마다 사이트를 다시 만드는 설정

이 저장소는 공개되어 있습니다. 원본 PPT와 슬라이드 노트, 숨긴 장의 내용도 누구나 볼 수 있습니다.
