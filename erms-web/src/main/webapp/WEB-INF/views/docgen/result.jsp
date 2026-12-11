<%@ page contentType="text/html; charset=UTF-8" pageEncoding="UTF-8" %>
<%@ taglib prefix="c" uri="http://java.sun.com/jsp/jstl/core" %>
<%@ taglib prefix="fmt" uri="http://java.sun.com/jsp/jstl/fmt" %>
<c:set var="pageTitle" value="${title}"/>
<%@ include file="/WEB-INF/views/common/header.jspf" %>

<h1><c:out value="${title}"/></h1>
<p class="desc">입력 파일: <strong><c:out value="${sourceName}"/></strong></p>

<%-- 결과 파일 (변환·양식 채우기) --%>
<c:if test="${not empty result}">
    <section class="card">
        <h2>결과 파일</h2>
        <p><c:out value="${result.fileName}"/> (<c:out value="${result.sizeText}"/>)</p>
        <p class="actions">
            <c:if test="${result.viewable}">
                <a class="button" href="<c:url value='/docgen/result/view'/>" target="_blank" rel="noopener">새 창에서 보기</a>
            </c:if>
            <a class="button" href="<c:url value='/docgen/result/download'/>">내려받기</a>
        </p>
    </section>
</c:if>

<%-- 변환 보고서 --%>
<c:if test="${not empty report}">
    <section class="card">
        <h2>변환 보고서</h2>
        <table class="grid">
            <tr><th scope="row">쪽 수</th><td><c:out value="${report.pageCount}"/></td></tr>
            <tr>
                <th scope="row">제거한 항목</th>
                <td>
                    <c:choose>
                        <c:when test="${empty report.removedItems}">없음</c:when>
                        <c:otherwise>
                            <ul><c:forEach var="item" items="${report.removedItems}"><li><c:out value="${item}"/></li></c:forEach></ul>
                        </c:otherwise>
                    </c:choose>
                </td>
            </tr>
            <tr>
                <th scope="row">경고</th>
                <td>
                    <c:choose>
                        <c:when test="${empty report.warnings}">없음</c:when>
                        <c:otherwise>
                            <ul><c:forEach var="w" items="${report.warnings}"><li><c:out value="${w}"/></li></c:forEach></ul>
                        </c:otherwise>
                    </c:choose>
                </td>
            </tr>
        </table>
    </section>
</c:if>

<%-- 값 추출 결과 --%>
<c:if test="${not empty items}">
    <section class="card">
        <h2>추출한 값</h2>
        <table class="grid">
            <thead><tr><th scope="col">항목 ID</th><th scope="col">좌표</th><th scope="col">값</th></tr></thead>
            <tbody>
            <c:forEach var="e" items="${items}">
                <tr>
                    <td><c:out value="${e.key}"/></td>
                    <td><code><c:out value="${e.value}"/></code></td>
                    <td class="value">
                        <c:choose>
                            <c:when test="${values[e.key] == null}"><span class="muted">(없음)</span></c:when>
                            <c:otherwise><c:out value="${values[e.key]}"/></c:otherwise>
                        </c:choose>
                    </td>
                </tr>
            </c:forEach>
            </tbody>
        </table>
    </section>
</c:if>

<%-- 생성 이력 --%>
<c:if test="${not empty provenance}">
    <section class="card">
        <h2>생성 이력</h2>
        <c:choose>
            <c:when test="${not provenance.present}">
                <p class="muted">이 파일에는 생성 이력이 없습니다.</p>
            </c:when>
            <c:otherwise>
                <table class="grid">
                    <tr><th scope="row">만든 이</th><td><c:out value="${provenance.creator}"/></td></tr>
                    <tr><th scope="row">생성 시스템</th><td><c:out value="${provenance.creatorSystem}"/></td></tr>
                    <tr><th scope="row">추적 ID</th><td><c:out value="${provenance.traceId}"/></td></tr>
                    <tr>
                        <th scope="row">생성 시각</th>
                        <td><fmt:formatDate value="${provenance.createdAt}" pattern="yyyy-MM-dd HH:mm:ss"/></td>
                    </tr>
                </table>
            </c:otherwise>
        </c:choose>
    </section>
</c:if>

<p><a href="<c:url value='/docgen'/>">← 기능 목록</a></p>

<%@ include file="/WEB-INF/views/common/footer.jspf" %>
