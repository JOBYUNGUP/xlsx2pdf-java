# 제3자 구성요소 라이선스 고지 (Third-Party Notices)

이 모듈은 아래 오픈소스 라이브러리를 **라이브러리(jar)로만** 사용합니다.
이 저장소의 소스 코드에는 아래 라이브러리의 소스 코드를 복사해 넣은 부분이 없습니다.

각 구성요소의 라이선스·NOTICE 원문은 `licenses/` 폴더에 있습니다.
원문은 Maven 저장소에서 받은 각 jar 안의 `META-INF/LICENSE`, `META-INF/NOTICE`를 그대로 꺼낸 것입니다.
curvesapi는 jar에 라이선스 파일이 없어, 프로젝트 저장소(https://github.com/virtuald/curvesapi)의 `license.txt`를 받았습니다.

## 구성요소 목록

`mvn dependency:list -DincludeScope=runtime` 결과(실행 시 필요한 jar 전체, 전이 의존성 포함)입니다.

| 구성요소 | 버전 | 라이선스 | 원문 | 비고 |
|---|---|---|---|---|
| Apache POI (`poi`) | 4.1.2 | Apache License 2.0 | `licenses/poi-4.1.2/` | 직접 의존 |
| Apache POI OOXML (`poi-ooxml`) | 4.1.2 | Apache License 2.0 | `licenses/poi-ooxml-4.1.2/` | 직접 의존 |
| Apache POI OOXML Schemas (`poi-ooxml-schemas`, 경량판) | 4.1.2 | Apache License 2.0 (ECMA-376 스키마 포함, LICENSE 파일 참고) | `licenses/poi-ooxml-schemas-4.1.2/` | poi-ooxml이 사용 |
| Apache POI Scratchpad (`poi-scratchpad`) | 4.1.2 | Apache License 2.0 | `licenses/poi-scratchpad-4.1.2/` | 직접 의존 (EMF/WMF 그림) |
| Apache PDFBox (`pdfbox`) | 2.0.37 | Apache License 2.0 | `licenses/pdfbox-2.0.37/` | 직접 의존 |
| Apache FontBox (`fontbox`) | 2.0.37 | Apache License 2.0 | `licenses/fontbox-2.0.37/` | pdfbox가 사용 |
| Apache XMLBeans (`xmlbeans`) | 3.1.0 | Apache License 2.0 | `licenses/xmlbeans-3.1.0/` | poi-ooxml이 사용 |
| Apache Commons Codec | 1.13 | Apache License 2.0 | `licenses/commons-codec-1.13/` | poi가 사용 |
| Apache Commons Collections | 4.4 | Apache License 2.0 | `licenses/commons-collections4-4.4/` | poi가 사용 |
| Apache Commons Compress | 1.19 | Apache License 2.0 | `licenses/commons-compress-1.19/` | poi-ooxml이 사용 |
| Apache Commons Math | 3.6.1 | Apache License 2.0 | `licenses/commons-math3-3.6.1/` | poi가 사용 |
| Apache Commons Logging | 1.2 | Apache License 2.0 | `licenses/commons-logging-1.2/` | pdfbox가 사용 |
| SparseBitSet (`com.zaxxer`) | 1.2 | Apache License 2.0 (pom 선언, jar에 NOTICE 없음) | `licenses/LICENSE-2.0.txt` | poi가 사용 |
| curvesapi (`com.github.virtuald`) | 1.06 | BSD 3-Clause (Copyright (c) 2005, Graph Builder) | `licenses/curvesapi-1.06/` | poi-ooxml이 사용 (도형 곡선) |

Apache License 2.0 원문: `licenses/LICENSE-2.0.txt`

## 배포할 때 지킬 것

이 모듈을 쓰는 웹 애플리케이션(WAR)이나 설치본에 위 jar를 함께 넣어 배포하면 다음을 지켜야 합니다.

1. **Apache License 2.0 구성요소** (제4조)
   - 라이선스 원문(`licenses/LICENSE-2.0.txt`)을 함께 제공합니다.
   - 각 구성요소의 NOTICE 파일 내용(`licenses/*/NOTICE.txt`)을 함께 제공합니다
     (배포물 안의 NOTICE 파일, 문서, 또는 프로그램 화면의 "오픈소스 고지" 중 한 곳).
   - 라이브러리를 고쳐서 배포하면 고친 파일에 고쳤다는 표시를 남깁니다 (이 모듈은 고치지 않고 그대로 사용).
2. **curvesapi (BSD 3-Clause)**
   - 바이너리로 배포할 때 저작권 표시, 조건 목록, 면책 문구(`licenses/curvesapi-1.06/LICENSE.txt` 전체)를
     문서나 배포물에 함께 넣습니다.
   - "Graph Builder"의 이름을 제품 홍보에 쓰지 않습니다.

가장 간단한 방법은 `THIRD-PARTY-NOTICES.md`와 `licenses/` 폴더를 배포물(예: WAR의 `META-INF/` 또는 설치 폴더)에
그대로 넣는 것입니다. 저장소에서 소스만 공유할 때는 jar를 배포하지 않으므로 이 의무가 생기지 않지만,
참고용으로 함께 둡니다.

## 의존성을 바꿀 때

의존성 버전을 바꾸거나 추가하면 이 표와 `licenses/` 폴더를 함께 갱신합니다.
(CLAUDE.md 규칙: 의존성은 Apache License 2.0만, 추가 전 먼저 확인)
curvesapi는 POI가 끌어오는 전이 의존성이라 BSD 3-Clause이지만, Apache License 2.0과 함께 쓰는 데 문제가 없는 허용형 라이선스입니다.

## 글꼴

이 저장소와 배포 jar에는 글꼴 파일이 들어 있지 않습니다. 변환에 쓰는 글꼴(맑은 고딕 등)은 운영 서버에 설치된 글꼴을
설정한 폴더에서 읽으며, 글꼴의 사용 조건은 각 글꼴(운영체제·Office 라이선스)을 따릅니다.
변환 결과 PDF에는 쓰인 글자만 담은 글꼴 일부(subset)가 포함됩니다.
