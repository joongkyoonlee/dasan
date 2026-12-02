---
name: pharma-sales-ppt
description: >-
  「제약사업본부 11월 영업회의 자료_261116 (수정).pptx」 21장을 전수 분석한 녹색 영업회의 PowerPoint 제작 스킬.
  다산/DASAN 제약 영업회의 스타일, 제약사업본부 PPT, 이 영업회의 자료처럼, 녹색 실적보고 PPT, 월간 영업회의·사업팀별 실적·전략·분기 로드맵을
  원본 스타일로 만들어 달라는 요청에 사용한다. 원본 21장·전체 XML/텍스트/표/차트·이미지와 장별 렌더를 보존하고, 새 데이터로 편집 가능한
  7종 레이아웃 PPTX를 생성하거나 원본 장표를 그대로 선택·재배열한다. 외부 엑셀 연결 대신 내부 워크북을 사용하고 비율을 자동 계산한다.
compatibility: Python 3.10+, python-pptx, lxml, Pillow, XlsxWriter. Native rendering requires Windows PowerPoint and PowerShell; LibreOffice is a fallback.
---

# 제약 영업회의 PPT

`SKILL_DIR`는 이 파일이 있는 폴더다. 기본 산출물은 **편집 가능한 .pptx**이며, HTML이나 슬라이드 전체를 캡처한 이미지를 PPT에 넣는 방식으로 대체하지 않는다.

## 먼저 읽을 것

1. `references/design-system.md`: 실측 색상·좌표·글꼴·레이아웃, 원본과 새 빌더의 차이.
2. `references/slide-catalog.md`: 21장별 유형, 표·차트 수. 원본 장표 선택 시 필수.
3. `references/content-schema.md`: 새 데이터로 생성할 때 JSON 규격.
4. `references/source-caveats.md`: 외부 링크, 수치 불일치, 숨은 잔재 등 재현하지 않을 오류.

전체를 다시 해체할 필요는 없다. 필요할 때만 `references/source/inventory.json`의 장별 도형 ID, 도형 XML, 문단·런 서식, 변환 좌표, 표 행렬, 차트 XML/관계를 조회한다. `references/source/slide-inventory.md`는 전 장의 본문과 노트 텍스트다. 두 파일은 **기존 영업정보가 있는 비공개 참고자료**다.

## 두 가지 모드

### A. 새 데이터로 같은 디자인 계열 제작: 기본값

사용자 원고에서 조직·기간·단위·목표·실적·전략·일정을 분리하고 `examples/sample.json`의 구조에 넣는다. 샘플의 수치는 모두 합성 예시이므로 실자료로 재사용하지 않는다.

```powershell
python "SKILL_DIR/scripts/deck.py" content.json output.pptx
python "SKILL_DIR/scripts/qa.py" output.pptx --report qa.json
pwsh -NoProfile -File "SKILL_DIR/scripts/render.ps1" -Source output.pptx -Output renders
python "SKILL_DIR/scripts/contact_sheet.py" renders
pwsh -NoProfile -File "SKILL_DIR/scripts/text_fit.ps1" -Source output.pptx -Report text-fit.json
```

실행할 때 `SKILL_DIR`를 실제 경로로 치환한다. 명령에 적힌 문자열을 그대로 쓰지 않는다.

- `cover`: 좌측 녹색 띠, 로고 또는 조직명, 큰 제목·날짜·부서.
- `summary`: KPI 4개, 월·분기·연간 실적표, 목표/실적 막대+달성률 보조축 복합차트.
- `strategy`: 연간 목표 녹색 배너와 번호가 있는 3열 전략 카드.
- `roadmap`: 핵심 전략과 Q1–Q4의 네이티브 도형 기반 일정표.
- `compare`: 당월 마감/익월 예상 원형차트 2개와 실적표 2개.
- `review`: 성과·리스크 상단 2패널, 하단 Insight → Action Plan.
- `products`: 분류 셀을 병합한 편집 가능한 9열 품목별 연간 현황표.

권장 순서는 표지 → 본부 요약·전략 → 팀별 summary/strategy/roadmap/compare/review/products다. 내용에 없는 장을 억지로 추가하지 않는다. 본문은 고밀도 보고서형이며, 큰 카드에 한 줄만 남기지 않는다.

**이 모드는 원본 분위기와 정보 구조를 재구성한다. 원본과 픽셀 단위로 동일하다고 설명하지 않는다.** 정확한 원본 재사용이 요청되면 B를 쓴다.

### B. 원본 장표 그대로 선택·재배열

“그대로”, “원본 슬라이드”, “해당 부분만”, “새로 그리지 말고”가 있으면 선택한다. 원본 렌더 `assets/previews/contact-01.jpg`, `contact-02.jpg`와 개별 PNG를 먼저 확인한다.

```powershell
python "SKILL_DIR/scripts/reuse.py" "SKILL_DIR/assets/source-reference.pptx" selected.pptx --slides 1,2,3,10,11,12,13,14,15
python "SKILL_DIR/scripts/qa.py" selected.pptx --report selected-qa.json
```

- 원본 도형·표·차트·글꼴·노트를 새로 그리지 않고 보존한다. 장 번호는 원본 1부터 시작하며, 지정한 순서대로 출력한다. 중복 번호는 지원하지 않는다.
- 외부 엑셀에 연결된 차트는 **PPT 내부 캐시의 스냅샷**으로 내부 워크북을 재구성한다. 원본 엑셀을 새로 조회하거나 최신 값이라고 주장하지 않는다.
- 직접 지정한 비율 라벨·원본 문구 오류는 보존되므로 `source-caveats.md`를 확인한다. 원본 데이터 자체를 임의 수정하지 않는다.
- 내용 교체는 일반 `pptx` 스킬의 원본 편집 절차를 함께 사용한다. 문단 전체 `.text` 대입은 런별 서식을 잃으므로 필요한 런을 수정한다. 차트 수치를 바꾸면 수동 라벨도 함께 점검한다.
- **원본 로고·회사명·고객사·영업 수치가 그대로 남는 비공개 산출물**이다. 타사 자료나 새 실적으로 둔갑시키지 않는다.

## 사실·보안 경계

- 원본 파일을 덮어쓰지 않는다. `assets/source-reference.pptx`도 분석용 원본이므로 수정하지 않는다.
- 새 덱에는 사용자 원고의 사실만 넣는다. 원본의 약품명·거래처·계약금·매출·허가상태를 디자인 요소로 복사하지 않는다.
- 회사 로고는 사용자가 해당 회사 자료를 요청할 때만 사용한다. 새 생성 모드의 기본값은 원본 로고 없음이며 `brand.name`/`brand.logo`로 지정한다.
- 미마감 실적은 `null`, 실제 0은 `0`으로 구분한다. 목표 0의 달성률은 빈칸으로 둔다. 반환/음수는 원형차트로 그리지 않는다.
- 원형차트와 표는 같은 입력을 쓰고, 수동 비율 텍스트를 덧씌우지 않는다. 항목 순서가 바뀌어도 동일 범주는 동일 색을 쓴다.
- 이 스킬 폴더와 기본 `.skill` 패키지에는 **원본 영업자료·렌더·추출 데이터가 포함**된다. 전송·공개 저장소 업로드·외부 API 업로드를 하지 않는다. 외부 배포용은 원본/원본 렌더/원본 추출을 제외하고 별도 검토한다.

## 원본 디자인 우선순위

이 스킬은 일반적인 PPT 미학 규칙보다 **사용자가 제공한 원본 패턴**을 우선한다. 흰색 배경, 세이지색 섹션 배지와 가는 제목 구분선, 녹색 표, 3열 전략 카드, 작은 고밀도 표는 의도된 스타일이다. 이를 베이지 배경·대형 숫자 카드·네이비 컨설팅 테마로 바꾸지 않는다. 녹색 브랜드색과 테마 `accent1`의 청록색은 서로 다르다.

원본 주 글꼴은 `나눔고딕`이다. 설치되어 있으면 `font`에 지정한다. 현재 예제/빌더 기본값은 재현성이 높은 `맑은 고딕` 대체이며, 실제 원본 글꼴을 내장했다거나 완전히 같다고 주장하지 않는다. Pretendard/Noto의 XML 등장 빈도를 보고 본문 글꼴로 오인하지 않는다.

## 검증과 납품

1. `qa.py`: ZIP/XML/관계 대상/차트 축 선언/외부 의존성을 검사한다. 경계 경고는 사람이 확인한다. 이 검사는 전체 OOXML XSD 검증을 대체하지 않는다.
2. 사용 가능한 일반 `pptx` 스킬의 `scripts/office/validate.py`로도 검사한다. 원본 재사용은 `--original`에 `source-reference.pptx`를 전달한다.
3. 실제 PowerPoint로 전 장을 렌더한다. PowerPoint가 없으면 LibreOffice로 PDF→PNG 변환하고 대체 렌더임을 알린다. `render.ps1`은 원본을 읽기 전용으로 열고 기존 사용자 PowerPoint를 종료하지 않는다.
4. `text_fit.ps1`의 넘침 후보와 전체 이미지의 글자 잘림·차트 라벨 중첩·표 숫자·월/단위/연도·구성비·로고 비율을 점검한다. 현재 도구의 글자 높이 검사는 그룹 내부·차트 내부 라벨까지 완전 보장하지 않는다.
5. 본문 빈 공간이 과하면 행 높이·패널 크기·원고 배분을 조정한다. 내용이 없는데 사실을 지어내 채우지 않는다. 표지의 의도적 여백은 예외다.
6. PPTX와 필요 시 연락판 PNG/검증 결과를 전달한다. 사용 모드, 장 수, 글꼴 대체, 미확정 값, 원본 정보 잔존 여부를 짧게 알린다.

재분석: `python scripts/analyze.py source.pptx analysis-dir`. 원본 보존·장별 목록: `preserve_source.py`. 개발 회귀 검사는 `python scripts/test_skill.py`를 실행한다.
