#!/bin/sh
# 개발용: 시험 도구 실행 (mvn test-compile 후). 기본은 HtmlTool, 다른 도구는 TOOL=FormatProbe sh run-tool.sh ...
cd "$(dirname "$0")"
CP_FILE=target/test-classpath.txt
[ -f "$CP_FILE" ] || mvn -q dependency:build-classpath -Dmdep.outputFile=$CP_FILE -Dmdep.includeScope=test
java -Dfile.encoding=UTF-8 -cp "target/classes;target/test-classes;$(cat $CP_FILE)" com.samsung.docgen.${TOOL:-HtmlTool} "$@"
