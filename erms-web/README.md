# erms-web — xlsx2pdf 기능 시험 웹앱 (개발용)

xlsx2pdf 라이브러리의 공개 API를 브라우저에서 시험하는 Spring MVC 웹앱입니다.
운영 서비스와 같은 구성(Spring 4.2.5 MVC, JSP + JSTL, Servlet 3.1)으로 만들었으며 **배포 대상이 아닙니다**.

- 패키지: `com.samsung.erms.web`
- 라이브러리 jar(`xlsx2pdf-2.0.jar`)에는 이 웹앱의 코드·의존성이 들어가지 않습니다 (별도 Maven 프로젝트).
- 주소: http://localhost:8080/erms/ (Tomcat 커넥터는 `127.0.0.1`에서만 받음)

## 1. 실행 환경

| 항목 | 값 |
|---|---|
| JDK | 1.8 (`JAVA_HOME`) |
| Tomcat | 9.0.125, `D:\workspace\xlsx2pdf-java\tomcat` (다른 위치면 환경 변수 `CATALINA_HOME`) |
| 배포 방식 | `tomcat\conf\Catalina\localhost\erms.xml`이 `erms-web\target\erms-web`을 직접 가리킴 (복사 없음) |
| Tomcat 설정 | `bin\setenv.bat`: 힙 1GB, UTF-8, 디버그 포트 `localhost:8000` / `conf\server.xml`: `address="127.0.0.1"` |

Tomcat 10 이상은 `jakarta.servlet`을 쓰므로 Spring 4.2.5와 맞지 않습니다. Tomcat 9.0은 2027-03-31에 지원이 끝납니다.

## 2. 빌드·실행

PowerShell (xlsx2pdf 폴더에서):

```powershell
.\tomcat.ps1 stop      # 실행 중이면 중지 (jar 잠금 방지)
.\web-build.ps1        # 라이브러리 mvn install + 웹앱 package (-SkipLibrary: 웹앱만)
.\tomcat.ps1 run       # 이 터미널에서 실행 (debug: 디버그 포트 8000 / start: 별도 창)
```

VS Code (`.vscode/tasks.json`·`launch.json`은 git에 포함, `settings.json`은 PC마다 JDK 경로가 달라 제외):

| 작업 | 방법 |
|---|---|
| 빌드 | `Ctrl+Shift+B` (웹앱 빌드) |
| 실행 | 터미널 > 작업 실행 > `빌드 후 Tomcat 실행` |
| 디버그 | `F5` > `Tomcat 디버그 (빌드·실행 후 연결)`: 중지 → 빌드 → 디버그 실행 → 연결 |
| 중지 | 작업 실행 > `Tomcat 중지` |

중단점은 `com.samsung.erms.web`과 라이브러리(`com.samsung.docgen`) 모두 걸 수 있습니다.
Tomcat이 실행 중이면 `WEB-INF\lib`의 jar가 잠겨 빌드가 실패하므로, 빌드 작업은 항상 먼저 중지합니다.

## 3. 화면

| 주소 | 기능 | 사용하는 공개 API |
|---|---|---|
| `GET /docgen` | 기능 목록 | |
| `POST /docgen/convert` | xlsx·docx·pptx → PDF·HTML, PDF → HTML, HTML → xlsx | `XlsxToPdfConverter`, `XlsxToHtmlConverter`, `HtmlToXlsxConverter`, `DocxConverter`, `PptxConverter`, `PdfConverter` |
| `POST /docgen/locate` | HTML로 띄우고 누른 곳의 `data-loc` 좌표 표시 | 위와 같음 (HTML 변환) |
| `POST /docgen/extract` | 줄마다 `항목ID = 좌표` → 값 표 | `DocumentValueReader.read` |
| `POST /docgen/fill` | 줄마다 `좌표 = 값` + 보호·이력 옵션 → 산출물 | `DocumentFiller.fill`, `OutputOptions` |
| `POST /docgen/provenance` | 산출물의 생성 이력 | `DocumentValueReader.readProvenance` |
| `GET /docgen/result/view`, `/result/download` | 마지막 결과 보기·내려받기 (세션에 1건 보관) | |

- 업로드는 최대 20MB (`web.xml`의 `multipart-config`, 검사기 기본값과 같음). 모든 파일은 라이브러리의 보안 검사를 거칩니다.
- 보안 검사 거부·제한 초과·입력 오류는 HTTP 400과 함께 메시지를 보여 주고, 그 밖의 오류는 로그에만 남기고 일반 안내를 보여 줍니다.
- 변환한 HTML은 `Content-Security-Policy`(스크립트·외부 자원 금지)를 붙여 보여 줍니다.

## 4. 구성

```
erms-web
 ├─ pom.xml                                   war, Spring 4.2.5 + JSTL 1.2.5, servlet-api는 provided
 └─ src/main
     ├─ java/com/samsung/erms/web
     │   ├─ DocgenTestController.java         화면 요청 처리 (공개 API만 사용)
     │   ├─ DocgenExceptionHandler.java       오류 화면 (@ControllerAdvice)
     │   ├─ InvalidRequestException.java      입력 오류
     │   └─ StoredResult.java                 세션에 보관하는 결과 1건
     └─ webapp
         ├─ index.jsp                          /docgen으로 이동
         ├─ resources/css/docgen.css, js/locate.js
         └─ WEB-INF
             ├─ web.xml                        DispatcherServlet, 인코딩 필터, 업로드 제한, 오류 화면
             ├─ spring/root-context.xml        변환기 빈 (README 4장 설정 방식)
             ├─ spring/appServlet/servlet-context.xml   MVC, JSP 뷰, 업로드
             └─ views
                 ├─ common/header.jspf, footer.jspf
                 └─ docgen/index.jsp, result.jsp, locate.jsp, error.jsp
```

JSP 작성 규칙: 화면은 `/WEB-INF/views` 아래(직접 접근 불가), 첫 줄 `page` 지시자(`UTF-8`), JSTL `c:` 태그, 출력은 `c:out`으로 이스케이프, 주소는 `c:url`, 스크립트릿 없음, 자바스크립트는 별도 파일.

## 5. 의존성

모두 Apache License 2.0입니다 (`mvn dependency:list -DincludeScope=runtime`로 확인).

| 라이브러리 | 버전 | 비고 |
|---|---|---|
| xlsx2pdf | 2.0 | 시험 대상 (의존성은 상위 THIRD-PARTY-NOTICES.md) |
| spring-webmvc (beans, context, core, expression, web, aop) | 4.2.5.RELEASE | |
| commons-logging | 1.2 | Spring 로그 |
| taglibs-standard-impl, -spec | 1.2.5 | JSTL |
| tomcat-servlet-api | 9.0.125 | provided (WAR에 넣지 않음) |

`aopalliance`(퍼블릭 도메인)는 Spring이 끌어오지만 AOP 프록시를 쓰지 않으므로 제외했습니다.
