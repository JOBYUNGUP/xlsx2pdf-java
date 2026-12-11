<%@ page contentType="text/html; charset=UTF-8" pageEncoding="UTF-8" %>
<%@ taglib prefix="c" uri="http://java.sun.com/jsp/jstl/core" %>
<c:set var="pageTitle" value="위치 확인"/>
<%@ include file="/WEB-INF/views/common/header.jspf" %>

<h1>위치 확인</h1>
<p class="desc">
    입력 파일: <strong><c:out value="${sourceName}"/></strong> ·
    문서에서 글자·셀·양식 필드를 누르면 좌표가 표시됩니다.
</p>

<div class="locbar">
    <label for="selectedLoc">좌표</label>
    <input type="text" id="selectedLoc" readonly placeholder="문서에서 위치를 누르세요">
    <button type="button" id="copyLoc">복사</button>
    <a class="button" href="<c:url value='/docgen/result/download'/>">HTML 내려받기</a>
</div>

<iframe id="docFrame" class="docframe" title="변환한 문서" src="<c:url value='/docgen/result/view'/>"></iframe>

<p><a href="<c:url value='/docgen'/>">← 기능 목록</a></p>

<script src="<c:url value='/resources/js/locate.js'/>"></script>
<%@ include file="/WEB-INF/views/common/footer.jspf" %>
