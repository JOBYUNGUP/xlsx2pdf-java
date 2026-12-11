/* 위치 확인: iframe 안 변환 문서에서 누른 요소의 data-loc(FieldLocator 문자열)를 표시 */
(function () {
    'use strict';

    var frame = document.getElementById('docFrame');
    var output = document.getElementById('selectedLoc');
    var copyButton = document.getElementById('copyLoc');
    var marked = null;

    function findLoc(node) {
        while (node && node.nodeType === 1) {
            if (node.hasAttribute('data-loc')) {
                return node;
            }
            node = node.parentNode;
        }
        return null;
    }

    function mark(el) {
        if (marked) {
            marked.style.outline = marked.getAttribute('data-old-outline') || '';
            marked.removeAttribute('data-old-outline');
        }
        marked = el;
        el.setAttribute('data-old-outline', el.style.outline || '');
        el.style.outline = '2px solid #d93025';
    }

    frame.addEventListener('load', function () {
        var doc = frame.contentDocument;
        if (!doc) {
            return;
        }
        doc.addEventListener('click', function (e) {
            var el = findLoc(e.target);
            if (!el) {
                return;
            }
            e.preventDefault();
            output.value = el.getAttribute('data-loc');
            mark(el);
        });
    });

    copyButton.addEventListener('click', function () {
        if (!output.value) {
            return;
        }
        output.select();
        if (navigator.clipboard) {
            navigator.clipboard.writeText(output.value);
        } else {
            document.execCommand('copy');
        }
    });
})();
