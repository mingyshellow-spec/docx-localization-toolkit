# 📄 docx-localization-toolkit

**A Python toolkit for extracting and structuring multilingual content from Word documents for CAT tool workflows (MemoQ, SDL Trados, etc.)**

번역 실무에서 발생하는 Word → CAT툴 임포트 문제를 해결하는 자동화 툴킷입니다.

---

## 🔧 Background / 배경

Technical manuals written in SharePoint/Word often cause serious issues when imported directly into CAT tools like MemoQ:

- **Tag explosion** from `Shift+Enter` (soft returns) and embedded images
- **Poor sentence segmentation** due to soft returns being treated as inline formatting
- **No way to identify newly added segments** when source documents are updated

SharePoint/Word로 작성된 기술 메뉴얼을 MemoQ 등 CAT툴에 직접 임포트하면 발생하는 문제들을 해결합니다:
- Shift+Enter(소프트 리턴)로 인한 **태그 폭발**
- 소프트 리턴이 인라인 포맷으로 처리되어 **문장 분리 실패**
- 문서 업데이트 시 **신규 추가 세그먼트 식별 불가**

---

## ✨ Features / 기능

- ✅ Extracts full document structure including headings, body text, and image placeholders
- ✅ Splits `Shift+Enter` (soft returns) into individual rows — no more tag explosion in MemoQ
- ✅ Detects and merges broken sentences split across multiple soft returns
- ✅ Separates Korean and English segments with type tagging (`ko` / `en` / `heading` / `image`)
- ✅ Outputs clean `.xlsx` ready for Google Sheets or direct MemoQ import
- ✅ Skips TOC (Table of Contents) automatically

---

## 📁 Output Structure / 출력 구조

| Column | Description |
|--------|-------------|
| Segment ID | `SectionName.001` — unique ID per segment |
| Section | Heading the segment belongs to |
| 원문 (KO/EN) | Source text — Korean, English, or mixed |
| 영어 번역 | Translation column (blank = pending, filled = confirmed) |
| 타입 | `ko` / `en` / `heading` / `image` |
| 메모 | Notes field |

---

## 🚀 Quick Start / 사용법

### Requirements
```bash
pip install openpyxl
```

### Run
```bash
python extract_full.py your_manual.docx output.xlsx
```

### Default paths (if no arguments given)
- Input: `input.docx`
- Output: `output.xlsx`

---

## 📊 Real-world Example / 실제 사용 예시

Tested on a 783-paragraph bilingual technical manual (QUAXAR User Guide):

| Metric | Result |
|--------|--------|
| Total paragraphs in source | 783 |
| Soft returns (Shift+Enter) | 200 |
| Embedded images | 79 |
| Final clean segments extracted | 712 |
| Segment types | 584 ko / 35 en / 38 headings / 55 images |

> Before: Importing directly into MemoQ caused 200+ tag pairs and broken segmentation.  
> After: Clean tagless XLSX with proper 1:1 segment mapping.

---

## 🗺️ Roadmap / 향후 계획

- [ ] **Version diff** — detect newly added Korean segments when document is updated
- [ ] **TM matching** — match existing English translations by Segment ID
- [ ] **MemoQ API integration** — push segments directly via MemoQ REST API
- [ ] **Multi-language support** — extend beyond KO/EN pairs

---

## 👤 Author / 만든 사람

**mingyshellow-prog**  
Translator → Localization Engineer (in progress)  
Specialization: KO↔EN technical translation + localization workflow automation  

> Built out of real frustration with Word→MemoQ workflows. Every feature here solved an actual problem on an actual project.

---

## 📜 License
MIT
