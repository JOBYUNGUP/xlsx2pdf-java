<%@ page contentType="text/html; charset=UTF-8" pageEncoding="UTF-8" %>
<%@ taglib prefix="c" uri="http://java.sun.com/jsp/jstl/core" %>
<c:set var="pageTitle" value="기능 목록"/>
<%@ include file="/WEB-INF/views/common/header.jspf" %>

<h1>기능 목록</h1>

<section class="card">
    <h2>1. 문서 변환</h2>
    <p class="desc">xlsx·docx·pptx → PDF·HTML, PDF → HTML, HTML → xlsx</p>
    <form method="post" action="<c:url value='/docgen/convert'/>" enctype="multipart/form-data">
        <div class="row">
            <label for="convertFile">파일</label>
            <input type="file" id="convertFile" name="file" accept=".xlsx,.docx,.pptx,.pdf,.html,.htm" required>
        </div>
        <div class="row">
            <label for="convertTarget">결과 형식</label>
            <select id="convertTarget" name="target">
                <option value="pdf">PDF</option>
                <option value="html">HTML</option>
                <option value="xlsx">xlsx (HTML 파일일 때)</option>
            </select>
        </div>
        <button type="submit">변환</button>
    </form>
</section>

<section class="card">
    <h2>2. 위치 확인 (data-loc)</h2>
    <p class="desc">문서를 HTML로 띄우고, 누른 곳의 좌표(FieldLocator 문자열)를 보여 줍니다. 값 추출·양식 채우기 좌표를 고를 때 씁니다.</p>
    <form method="post" action="<c:url value='/docgen/locate'/>" enctype="multipart/form-data">
        <div class="row">
            <label for="locateFile">파일</label>
            <input type="file" id="locateFile" name="file" accept=".xlsx,.docx,.pptx,.pdf" required>
        </div>
        <button type="submit">열기</button>
    </form>
</section>

<section class="card">
    <h2>3. 값 추출</h2>
    <p class="desc">한 줄에 하나씩 <code>항목ID = 좌표</code> 또는 <code>좌표</code>. <code>#</code>으로 시작하는 줄은 무시합니다.</p>
    <form method="post" action="<c:url value='/docgen/extract'/>" enctype="multipart/form-data">
        <div class="row">
            <label for="extractFile">값 파일</label>
            <input type="file" id="extractFile" name="file" accept=".xlsx,.docx,.pptx,.pdf" required>
        </div>
        <div class="row">
            <label for="extractItems">좌표</label>
            <textarea id="extractItems" name="items" rows="5" required
                      placeholder="SCORE_01 = xlsx:점수!C5&#10;NAME = pdf:field(name)&#10;docx:table[1]/row[2]/cell[3]"></textarea>
        </div>
        <button type="submit">추출</button>
    </form>
</section>

<section class="card">
    <h2>4. 양식 채우기</h2>
    <p class="desc">한 줄에 하나씩 <code>좌표 = 값</code>. 값 안의 <code>\n</code>은 줄 바꿈입니다. 결과 형식은 양식 파일과 같습니다.</p>
    <form method="post" action="<c:url value='/docgen/fill'/>" enctype="multipart/form-data">
        <div class="row">
            <label for="fillFile">양식 파일</label>
            <input type="file" id="fillFile" name="file" accept=".xlsx,.docx,.pptx,.pdf" required>
        </div>
        <div class="row">
            <label for="fillValues">값</label>
            <textarea id="fillValues" name="values" rows="5" required
                      placeholder="xlsx:평가표!B3 = 홍길동&#10;docx:table[1]/row[2]/cell[3] = 95.5&#10;pptx:slide[1]/shape[3] = 첫 줄\n둘째 줄"></textarea>
        </div>
        <fieldset class="row options">
            <legend>보호</legend>
            <label><input type="checkbox" name="readOnly" value="true"> 편집 보호</label>
            <label><input type="checkbox" name="noPrint" value="true"> 인쇄 금지 (PDF)</label>
            <label><input type="checkbox" name="noCopy" value="true"> 복사 금지 (PDF)</label>
            <label><input type="checkbox" name="flattenForm" value="true"> 양식 필드 평탄화 (PDF)</label>
        </fieldset>
        <div class="row">
            <label for="ownerPassword">관리자 암호</label>
            <input type="password" id="ownerPassword" name="ownerPassword" autocomplete="new-password"
                   placeholder="비우면 무작위">
        </div>
        <div class="row">
            <label for="creator">만든 이</label>
            <input type="text" id="creator" name="creator" maxlength="100" placeholder="user01">
        </div>
        <div class="row">
            <label for="traceId">추적 ID</label>
            <input type="text" id="traceId" name="traceId" maxlength="100" placeholder="REQ-0001">
        </div>
        <button type="submit">채우기</button>
    </form>
</section>

<section class="card">
    <h2>5. 생성 이력 읽기</h2>
    <p class="desc">이 모듈로 만든 산출물에 저장된 만든 이·시스템·추적 ID·생성 시각을 읽습니다.</p>
    <form method="post" action="<c:url value='/docgen/provenance'/>" enctype="multipart/form-data">
        <div class="row">
            <label for="provenanceFile">파일</label>
            <input type="file" id="provenanceFile" name="file" accept=".xlsx,.docx,.pptx,.pdf" required>
        </div>
        <button type="submit">읽기</button>
    </form>
</section>

<%@ include file="/WEB-INF/views/common/footer.jspf" %>
