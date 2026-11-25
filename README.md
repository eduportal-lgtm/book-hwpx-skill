# 종이책 한글 조판 스킬 (book-hwpx)

직접 쓴 원고(.txt · .md · .docx)를 **A5 흑백 인쇄용 한글 파일(.hwpx)** 로 바꿔 주는 Claude Code 스킬입니다.
원고의 글은 한 글자도 고치지 않고, 책 모양만 입힙니다.

## 설치

Claude Code에서 아래 두 줄을 차례로 입력하세요.

```
/plugin marketplace add eduportal-lgtm/book-hwpx-skill
/plugin install book-hwpx@book-hwpx-skill
```

설치 뒤 Claude Code를 다시 열면 됩니다.

**다른 방법:** 위쪽 초록색 `Code → Download ZIP`으로 받은 뒤, `plugins/book-hwpx/skills/book-hwpx` 폴더를
`C:\Users\<사용자 이름>\.claude\skills\`(맥은 `~/.claude/skills/`)에 넣어도 됩니다.

## 쓰는 법

원고가 있는 폴더에서 Claude Code에 이렇게 말합니다.

> 내 원고.docx를 인쇄용 한글 파일로 만들어줘

원고 옆에 `내 원고_인쇄용.hwpx`가 생깁니다. 한글 또는 무료 한컴오피스 뷰어로 열어 확인하세요.

## 원고 표시

| 원고에 쓰는 것 | 책에서 |
|---|---|
| `# 장 제목` | 새 쪽에서 시작하는 장 제목 |
| `## 소제목` | 굵은 소제목 |
| `> 문장` | 테두리 상자 |
| `* * *` | 장면 바꿈 |

워드 원고는 '제목 1'·'제목 2' 스타일이 장 제목·소제목이 됩니다.

## 판형

- A5 도련 포함 154×216mm, 흑백
- 여백 안쪽 28 · 바깥 23 · 위아래 18mm (맞쪽)
- 본문 함초롬바탕 10.5pt, 줄 간격 160%
- 장마다 새 쪽, 아래 가운데 쪽 번호

## 필요한 것

- Claude Code
- 파이썬 3.8 이상 (따로 설치할 패키지 없음)
- 한글 2014 이상 또는 무료 한컴오피스 뷰어(열어 보기·인쇄용)

---
버킷리스트, 종이책 저자 되기 모임 · 에듀포털
