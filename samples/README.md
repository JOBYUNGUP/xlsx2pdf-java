# 샘플 폴더

`run-samples.ps1`을 실행하면 이 폴더의 xlsx를 PDF로 변환해 `target\sample-output`에 저장합니다.

| 위치 | 기대 결과 |
|---|---|
| `samples\*.xlsx` | 변환 성공 |
| `samples\security\*.xlsx` | 거부(`XlsxSecurityException`) 또는 무력화(제거 항목 기록) |

기본 서식 샘플과 보안 샘플 7종(ZIP 아님, XXE, WEBSERVICE, 외부 참조 수식, 경로 조작, 매크로, file:// 링크)은
실행할 때마다 자동으로 생성되어 함께 검사됩니다 (`target\sample-output\generated`).

고객 자료가 담긴 파일은 커밋하지 마세요.
