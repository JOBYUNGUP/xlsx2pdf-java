<%@ page contentType="text/html; charset=UTF-8" pageEncoding="UTF-8" %>
<%@ taglib prefix="c" uri="http://java.sun.com/jsp/jstl/core" %>
<%-- 컨트롤러 오류(message 지정)와 컨테이너 오류(404·500)를 함께 처리. 예외 내용은 보여 주지 않음 --%>
<c:set var="code" value="${not empty status ? status : requestScope['javax.servlet.error.status_code']}"/>
<c:choose>
    <c:when test="${not empty message}"><c:set var="text" value="${message}"/></c:when>
    <c:when test="${code == 404}"><c:set var="text" value="페이지를 찾을 수 없습니다."/></c:when>
    <c:otherwise><c:set var="text" value="처리 중 오류가 발생했습니다. 잠시 후 다시 시도하세요."/></c:otherwise>
</c:choose>
<c:set var="pageTitle" value="오류"/>
<%@ include file="/WEB-INF/views/common/header.jspf" %>

<h1>처리할 수 없습니다</h1>
<section class="card error">
    <p><c:out value="${text}"/></p>
    <c:if test="${not empty code}"><p class="muted">상태 코드 <c:out value="${code}"/></p></c:if>
</section>
<p><a href="<c:url value='/docgen'/>">← 기능 목록</a></p>

<%@ include file="/WEB-INF/views/common/footer.jspf" %>
