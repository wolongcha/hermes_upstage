---
name: serial-number-assignment-skill
description: 감리 점검항목 docx에 정리.xlsx 기준 일련번호를 자동 부여하는 스킬.
---

# 일련번호 부여 스킬 (serial-number-assignment-skill)

감리 점검항목(docx) 문서의 각 검토항목 문단에 `[사업유형-감리시점-감리영역-점검항목-검토항목]` 형식의 일련번호를 자동 부여한다. 일련번호의 정답 기준은 동일 폴더 내 `정리.xlsx`의 일련번호 열이며, 스크립트는 정리.xlsx를 정답 매핑 테이블로 로드하여 문서 내 감리영역 제목과 매칭한 뒤 해당하는 prefix를 부여한다.

## 사용 조건

- 입력: `감리 점검항목(...)_vX.docx` (점검항목/검토항목이 계층 구조로 기재된 docx)
- 정답 매핑: 동일 폴더의 `정리.xlsx` — 열 구성: 사업유형코드, 감리시점코드, 감리영역제목, 일련번호접두사 (4열 이상)
- 출력: `감리 점검항목(...)_vX+2.docx` + `감리 점검항목_일련번호_요약_YYYYMMDD.csv`
- 환경: Python 3.11+, 표준 라이브러리만 사용 (openpyxl·lxml 불요)
- 실행: `uv run python gen_serial_v3.py` (스크립트는 작업 폴더에 위치)

## 핵심 로직 (gen_serial_v3.py)

### 1. 정리.xlsx 파싱 (load_answer_map)
- `zipfile`로 xlsx를 열고 `xl/sharedStrings.xml` + `xl/worksheets/sheet1.xml`을 `xml.etree.ElementTree`로 파싱
- 4열(사업유형코드, 감리시점코드, 감리영역제목, 일련번호접두사) 추출
- 감리영역제목은 `.rstrip()` 적용, 결과: `{(사업유형, 감리시점, 감리영역제목): 일련번호접두사}` dict
- openpyxl이 없어도 표준 라이브러리로 동작

### 2. 문서 파싱 (parse_and_serial)
문단을 순회하며 상태 머신으로 사업유형·감리시점·감리영역을 추적한 뒤, 검토항목 문단에서 serial 생성.

**상태 변수:**
- `proj_type`: 1(클라우드 전환), 2(운영 및 유지관리), 3(생성형 AI)
- `phase`: 1(요구정의), 2(설계), 3(종료)
- `domain_title`: 현재 감리영역 제목 (정리.xlsx 키 형식)
- `domain_subs`: 사업유형2용 서브 도메인 목록 `[(번호, 제목), ...]`
- `pending_subs_idx`: 서브 도메인 중 다음에 기대되는 인덱스
- `check_no`: 현재 점검항목 번호

**매칭 순서 (우선순위):**
1. 사업유형 heading: `[클라우드 전환 사업]`, `[운영 및 유지관리 사업]`, `[생성형 AI 사업 감리]`
2. 감리시점 heading: `N. 요구정의 단계`, `N. 설계 단계`, `N. 종료 단계` (반드시 **공백**이 있어야 함 — `\s+` 사용)
3. 감리영역 heading: `[가-바]. 제목` — 괄호 포함 형태(`나. 운영(1.개발SW 운영, 2.인프라 운영)`)도 처리
4. 서브 도메인 heading (사업유형2만): `N. 제목` 또는 번호 없는 제목 — 점검항목 매칭보다 **앞**에 배치
5. 점검항목: `N. 제목` (1~2자리 숫자, leading zero 없음)
6. 검토항목: `NN. 제목` (2자리 숫자) → serial 생성

**사업유형2 서브 도메인 처리:**
- 감리영역 heading의 괄호 안 텍스트(`1.개발SW 운영, 2.인프라 운영`)를 파싱하여 `domain_subs` 구성
- 문서상 서브 heading은 "1. 개발SW 운영", "2. 인프라 운영" 또는 "인프라 운영"(번호 생략) 형태
- 문서 용어 "유지관리" ↔ 정리.xlsx 용어 "유지보수" 자동 변환

**사업유형3 heading 불일치 처리:**
- 문서 제목과 정리.xlsx 제목이 다른 경우 `BT3_ALIASES` dict로 매핑
- 예: "AI 인프라" → "AI 인프라 도입", "LLMOps" → "AI 인프라 도입", "인프라 및 운영(LLMOps)" → "AI 인프라 도입"

### 3. XML 수정 (modify_docx)
- `shutil.copy`로 원본 복사 후 zipfile로 document.xml 읽기
- `para.iter(q("r"))`로 run 순회, 기존 serial run은 `find_serial_in_paragraph`로 찾아 제거
- 새 serial은 `w:r` + `w:t`에 추가 (한글 font: 맑은 고딕, size: 18 half-points = 9pt)
- serial 텍스트는 `[1-1-가-1-01]` 형태를 그대로 사용 (중복 허용, 방식 A)

### 4. CSV 요약 저장 (save_csv)
- `|` 구분자, 헤더: `일련번호|문단번호|내용`
- 검토항목 1,117개 행

## 주의사항

- 감리시점 regex는 `r'^(\d)\.\s+(요구정의|설계|종료)\s+단계'` — `\s+`를 사용하여 "2. 종료단계 일정..." 같은 점검항목과 구분한다.
- 서브 도메인 매칭 regex는 `rf'^{exp_no}\.\s*{re.escape(exp_title)}$'` — `\s*`로 공백 유무 모두 처리
- 감리영역 heading 마다 `domain_subs = []`, `pending_subs_idx = 0`으로 초기화하여 이전 영역의 서브 목록이 남는 것을 방지
- normalize_domain_title은 괄호 없는 제목만 추출하므로, 서브 도메인 매칭 시에는 별도 매칭 로직 사용

## 파일 위치

- 스크립트: `C:\Users\aceyo\최종\gen_serial_v3.py`
- 입력 예시: `C:\Users\aceyo\최종\감리 점검항목(클라우드 운영 및 유지보수 생성형 AI)_v0.36.docx`
- 출력 예시: `C:\Users\aceyo\최종\감리 점검항목(클라우드 운영 및 유지보수 생성형 AI)_v0.38.docx`
- CSV 예시: `C:\Users\aceyo\최종\감리 점검항목_일련번호_요약_20260809.csv`
- 정답 매핑: `C:\Users\aceyo\최종\정리.xlsx`

## 실행 예시

```bash
cd "/c/Users/aceyo/최종"
uv run python gen_serial_v3.py
```

출력에서 "누락: ... 없음"이 확인되면 정상 완료된 것이다.
