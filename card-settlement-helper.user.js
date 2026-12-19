// ==UserScript==
// @name         법인카드 정산 도우미
// @namespace    yonsei-mirae-radiology
// @version      2.8.0
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/card-settlement-helper.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/card-settlement-helper.user.js
// @description  정산 DB 엑셀 기반으로 법인카드 정산(예산·계정사유·실사용자·전표적요)을 추천·자동입력하고, 전표번호로 영수증 첨부양식(hwpx)을 만듭니다 (전표생성은 직접)
// @match        https://yserp.yonsei.ac.kr:8443/sap/bc/webdynpro/*
// @match        https://yserp.yonsei.ac.kr/sap/bc/webdynpro/*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_setClipboard
// @grant        GM_download
// @grant        unsafeWindow
// @run-at       document-idle
// ==/UserScript==

const EMBED_SECTION_TMPL = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\" ?><hs:sec xmlns:ha=\"http://www.hancom.co.kr/hwpml/2011/app\" xmlns:hp=\"http://www.hancom.co.kr/hwpml/2011/paragraph\" xmlns:hp10=\"http://www.hancom.co.kr/hwpml/2016/paragraph\" xmlns:hs=\"http://www.hancom.co.kr/hwpml/2011/section\" xmlns:hc=\"http://www.hancom.co.kr/hwpml/2011/core\" xmlns:hh=\"http://www.hancom.co.kr/hwpml/2011/head\" xmlns:hhs=\"http://www.hancom.co.kr/hwpml/2011/history\" xmlns:hm=\"http://www.hancom.co.kr/hwpml/2011/master-page\" xmlns:hpf=\"http://www.hancom.co.kr/schema/2011/hpf\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:opf=\"http://www.idpf.org/2007/opf/\" xmlns:ooxmlchart=\"http://www.hancom.co.kr/hwpml/2016/ooxmlchart\" xmlns:hwpunitchar=\"http://www.hancom.co.kr/hwpml/2016/HwpUnitChar\" xmlns:epub=\"http://www.idpf.org/2007/ops\" xmlns:config=\"urn:oasis:names:tc:opendocument:xmlns:config:1.0\"><hp:p id=\"0\" paraPrIDRef=\"18\" styleIDRef=\"14\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"1\"><hp:secPr id=\"\" textDirection=\"HORIZONTAL\" spaceColumns=\"1134\" tabStop=\"8000\" tabStopVal=\"4000\" tabStopUnit=\"HWPUNIT\" outlineShapeIDRef=\"1\" memoShapeIDRef=\"0\" textVerticalWidthHead=\"0\" masterPageCnt=\"0\"><hp:grid lineGrid=\"0\" charGrid=\"0\" wonggojiFormat=\"0\"/><hp:startNum pageStartsOn=\"BOTH\" page=\"0\" pic=\"0\" tbl=\"0\" equation=\"0\"/><hp:visibility hideFirstHeader=\"0\" hideFirstFooter=\"0\" hideFirstMasterPage=\"0\" border=\"SHOW_ALL\" fill=\"SHOW_ALL\" hideFirstPageNum=\"0\" hideFirstEmptyLine=\"0\" showLineNumber=\"0\"/><hp:lineNumberShape restartType=\"0\" countBy=\"0\" distance=\"0\" startNumber=\"0\"/><hp:pagePr landscape=\"WIDELY\" width=\"59528\" height=\"84188\" gutterType=\"LEFT_ONLY\"><hp:margin header=\"2835\" footer=\"2835\" gutter=\"0\" left=\"7087\" right=\"7087\" top=\"4252\" bottom=\"2835\"/></hp:pagePr><hp:footNotePr><hp:autoNumFormat type=\"DIGIT\" userChar=\"\" prefixChar=\"\" suffixChar=\")\" supscript=\"0\"/><hp:noteLine length=\"-1\" type=\"SOLID\" width=\"0.12 mm\" color=\"#000000\"/><hp:noteSpacing betweenNotes=\"283\" belowLine=\"567\" aboveLine=\"850\"/><hp:numbering type=\"CONTINUOUS\" newNum=\"1\"/><hp:placement place=\"EACH_COLUMN\" beneathText=\"0\"/></hp:footNotePr><hp:endNotePr><hp:autoNumFormat type=\"DIGIT\" userChar=\"\" prefixChar=\"\" suffixChar=\")\" supscript=\"0\"/><hp:noteLine length=\"14692344\" type=\"SOLID\" width=\"0.12 mm\" color=\"#000000\"/><hp:noteSpacing betweenNotes=\"0\" belowLine=\"567\" aboveLine=\"850\"/><hp:numbering type=\"CONTINUOUS\" newNum=\"1\"/><hp:placement place=\"END_OF_DOCUMENT\" beneathText=\"0\"/></hp:endNotePr><hp:pageBorderFill type=\"BOTH\" borderFillIDRef=\"1\" textBorder=\"PAPER\" headerInside=\"0\" footerInside=\"0\" fillArea=\"PAPER\"><hp:offset left=\"1417\" right=\"1417\" top=\"1417\" bottom=\"1417\"/></hp:pageBorderFill><hp:pageBorderFill type=\"EVEN\" borderFillIDRef=\"1\" textBorder=\"PAPER\" headerInside=\"0\" footerInside=\"0\" fillArea=\"PAPER\"><hp:offset left=\"1417\" right=\"1417\" top=\"1417\" bottom=\"1417\"/></hp:pageBorderFill><hp:pageBorderFill type=\"ODD\" borderFillIDRef=\"1\" textBorder=\"PAPER\" headerInside=\"0\" footerInside=\"0\" fillArea=\"PAPER\"><hp:offset left=\"1417\" right=\"1417\" top=\"1417\" bottom=\"1417\"/></hp:pageBorderFill></hp:secPr><hp:ctrl><hp:colPr id=\"\" type=\"NEWSPAPER\" layout=\"LEFT\" colCount=\"1\" sameSz=\"1\" sameGap=\"0\"/></hp:ctrl></hp:run><hp:run charPrIDRef=\"1\"><hp:t>[별지</hp:t></hp:run><hp:run charPrIDRef=\"2\"><hp:t> </hp:t></hp:run><hp:run charPrIDRef=\"1\"><hp:t>제4호</hp:t></hp:run><hp:run charPrIDRef=\"2\"><hp:t> </hp:t></hp:run><hp:run charPrIDRef=\"1\"><hp:t>서식]</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1000\" textheight=\"1000\" baseline=\"850\" spacing=\"600\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"2147483648\" paraPrIDRef=\"2\" styleIDRef=\"14\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"8\"><hp:t>영수증 첨부양식</hp:t></hp:run><hp:run charPrIDRef=\"7\"/><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"1600\" vertsize=\"1800\" textheight=\"1800\" baseline=\"1530\" spacing=\"1080\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"2147483648\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"14\"><hp:tbl id=\"1179238557\" zOrder=\"0\" numberingType=\"TABLE\" textWrap=\"TOP_AND_BOTTOM\" textFlow=\"BOTH_SIDES\" lock=\"0\" dropcapstyle=\"None\" pageBreak=\"CELL\" repeatHeader=\"1\" rowCnt=\"3\" colCnt=\"4\" cellSpacing=\"0\" borderFillIDRef=\"3\" noAdjust=\"0\"><hp:sz width=\"45067\" widthRelTo=\"ABSOLUTE\" height=\"73604\" heightRelTo=\"ABSOLUTE\" protect=\"0\"/><hp:pos treatAsChar=\"1\" affectLSpacing=\"0\" flowWithText=\"1\" allowOverlap=\"0\" holdAnchorAndSO=\"0\" vertRelTo=\"PARA\" horzRelTo=\"PARA\" vertAlign=\"TOP\" horzAlign=\"LEFT\" vertOffset=\"0\" horzOffset=\"0\"/><hp:outMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/><hp:inMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/><hp:tr><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"2\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>사용부서(부서코드)</hp:t></hp:run><hp:run charPrIDRef=\"16\"/><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"10984\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"0\" rowAddr=\"0\"/><hp:cellSpan colSpan=\"1\" rowSpan=\"1\"/><hp:cellSz width=\"11266\" height=\"3215\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"17\"><hp:t> </hp:t></hp:run><hp:run charPrIDRef=\"15\"><hp:t>{{DEPT}}</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"10984\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"1\" rowAddr=\"0\"/><hp:cellSpan colSpan=\"1\" rowSpan=\"1\"/><hp:cellSz width=\"11266\" height=\"3215\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"2\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>전 표 번 호</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"10984\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"2\" rowAddr=\"0\"/><hp:cellSpan colSpan=\"1\" rowSpan=\"1\"/><hp:cellSz width=\"11266\" height=\"3215\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"2\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>{{VOUCHER}}</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"10984\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"3\" rowAddr=\"0\"/><hp:cellSpan colSpan=\"1\" rowSpan=\"1\"/><hp:cellSz width=\"11269\" height=\"3215\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc></hp:tr><hp:tr><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"2\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>사용 내용</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"10984\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"0\" rowAddr=\"1\"/><hp:cellSpan colSpan=\"1\" rowSpan=\"1\"/><hp:cellSz width=\"11266\" height=\"9837\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc><hp:tc name=\"\" header=\"0\" hasMargin=\"0\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\">{{CONTENT}}</hp:subList><hp:cellAddr colAddr=\"1\" rowAddr=\"1\"/><hp:cellSpan colSpan=\"3\" rowSpan=\"1\"/><hp:cellSz width=\"33801\" height=\"9837\"/><hp:cellMargin left=\"141\" right=\"141\" top=\"141\" bottom=\"141\"/></hp:tc></hp:tr><hp:tr><hp:tc name=\"\" header=\"0\" hasMargin=\"1\" protect=\"0\" editable=\"0\" dirty=\"0\" borderFillIDRef=\"3\"><hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" vertAlign=\"TOP\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\"><hp:p id=\"2147483648\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>영수증 첨부:                                       사용금액: {{AMOUNT}}원 ({{SHEETS}}매)</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"44076\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"2147483648\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"/><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"1760\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"44076\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"0\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>   </hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"3520\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"44076\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"0\" paraPrIDRef=\"1\" styleIDRef=\"0\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"15\"><hp:t>   </hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"5280\" vertsize=\"1100\" textheight=\"1100\" baseline=\"935\" spacing=\"660\" horzpos=\"0\" horzsize=\"44076\" flags=\"393216\"/></hp:linesegarray></hp:p></hp:subList><hp:cellAddr colAddr=\"0\" rowAddr=\"2\"/><hp:cellSpan colSpan=\"4\" rowSpan=\"1\"/><hp:cellSz width=\"45067\" height=\"46127\"/><hp:cellMargin left=\"850\" right=\"141\" top=\"850\" bottom=\"141\"/></hp:tc></hp:tr></hp:tbl><hp:t/></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"73886\" textheight=\"73886\" baseline=\"62803\" spacing=\"660\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"0\" paraPrIDRef=\"3\" styleIDRef=\"15\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"3\"><hp:t><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/>    <hp:tab width=\"1600\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/></hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"0\" vertsize=\"1200\" textheight=\"1200\" baseline=\"1020\" spacing=\"720\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"0\" paraPrIDRef=\"3\" styleIDRef=\"15\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"3\"><hp:t><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/><hp:tab width=\"4000\" leader=\"0\" type=\"1\"/>  {{DATE}} </hp:t>{{STAMP}}<hp:t/></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"1920\" vertsize=\"1200\" textheight=\"1200\" baseline=\"1020\" spacing=\"720\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p><hp:p id=\"0\" paraPrIDRef=\"6\" styleIDRef=\"16\" pageBreak=\"0\" columnBreak=\"0\" merged=\"0\"><hp:run charPrIDRef=\"4\"><hp:t>                              사용자  :  {{USERSP}}   (인)</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos=\"0\" vertpos=\"3840\" vertsize=\"1400\" textheight=\"1400\" baseline=\"1190\" spacing=\"840\" horzpos=\"0\" horzsize=\"45352\" flags=\"393216\"/></hp:linesegarray></hp:p></hs:sec>";
const EMBED_STAMP_PIC = "<hp:pic id=\"1190765869\" zOrder=\"1\" numberingType=\"PICTURE\" textWrap=\"IN_FRONT_OF_TEXT\" textFlow=\"BOTH_SIDES\" lock=\"0\" dropcapstyle=\"None\" href=\"\" groupLevel=\"0\" instid=\"117024046\" reverse=\"0\"><hp:offset x=\"0\" y=\"0\"/><hp:orgSz width=\"2880\" height=\"3780\"/><hp:curSz width=\"0\" height=\"0\"/><hp:flip horizontal=\"0\" vertical=\"0\"/><hp:rotationInfo angle=\"0\" centerX=\"1440\" centerY=\"1890\" rotateimage=\"1\"/><hp:renderingInfo><hc:transMatrix e1=\"1\" e2=\"0\" e3=\"0\" e4=\"0\" e5=\"1\" e6=\"0\"/><hc:scaMatrix e1=\"1\" e2=\"0\" e3=\"0\" e4=\"0\" e5=\"1\" e6=\"0\"/><hc:rotMatrix e1=\"1\" e2=\"0\" e3=\"0\" e4=\"0\" e5=\"1\" e6=\"0\"/></hp:renderingInfo><hc:img binaryItemIDRef=\"image1\" bright=\"0\" contrast=\"0\" effect=\"REAL_PIC\" alpha=\"0\"/><hp:imgRect><hc:pt0 x=\"0\" y=\"0\"/><hc:pt1 x=\"2880\" y=\"0\"/><hc:pt2 x=\"2880\" y=\"3780\"/><hc:pt3 x=\"0\" y=\"3780\"/></hp:imgRect><hp:imgClip left=\"0\" right=\"8880\" top=\"0\" bottom=\"11580\"/><hp:inMargin left=\"0\" right=\"0\" top=\"0\" bottom=\"0\"/><hp:imgDim dimwidth=\"8880\" dimheight=\"11580\"/><hp:effects/><hp:sz width=\"2880\" widthRelTo=\"ABSOLUTE\" height=\"3780\" heightRelTo=\"ABSOLUTE\" protect=\"0\"/><hp:pos treatAsChar=\"0\" affectLSpacing=\"0\" flowWithText=\"1\" allowOverlap=\"0\" holdAnchorAndSO=\"0\" vertRelTo=\"PARA\" horzRelTo=\"COLUMN\" vertAlign=\"TOP\" horzAlign=\"LEFT\" vertOffset=\"660\" horzOffset=\"39836\"/><hp:outMargin left=\"0\" right=\"0\" top=\"0\" bottom=\"0\"/><hp:shapeComment>그림입니다.\n원본 그림의 이름: 권인용 도장.png\n원본 그림의 크기: 가로 118pixel, 세로 154pixel</hp:shapeComment></hp:pic>";
const EMBED_HWPX_ENTRIES = [["mimetype", "YXBwbGljYXRpb24vaHdwK3ppcA=="], ["version.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aHY6SENGVmVyc2lvbiB4bWxuczpodj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS92ZXJzaW9uIiB0YWdldEFwcGxpY2F0aW9uPSJXT1JEUFJPQ0VTU09SIiBtYWpvcj0iNSIgbWlub3I9IjEiIG1pY3JvPSIxIiBidWlsZE51bWJlcj0iMCIgb3M9IjEiIHhtbFZlcnNpb249IjEuNSIgYXBwbGljYXRpb249IkhhbmNvbSBPZmZpY2UgSGFuZ3VsIiBhcHBWZXJzaW9uPSIxMiwgMCwgMCwgNDYzNyBXSU4zMkxFV2luZG93c18xMCIvPg=="], ["Contents/header.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aGg6aGVhZCB4bWxuczpoYT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9hcHAiIHhtbG5zOmhwPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL3BhcmFncmFwaCIgeG1sbnM6aHAxMD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9wYXJhZ3JhcGgiIHhtbG5zOmhzPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL3NlY3Rpb24iIHhtbG5zOmhjPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2NvcmUiIHhtbG5zOmhoPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2hlYWQiIHhtbG5zOmhocz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9oaXN0b3J5IiB4bWxuczpobT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9tYXN0ZXItcGFnZSIgeG1sbnM6aHBmPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9zY2hlbWEvMjAxMS9ocGYiIHhtbG5zOmRjPSJodHRwOi8vcHVybC5vcmcvZGMvZWxlbWVudHMvMS4xLyIgeG1sbnM6b3BmPSJodHRwOi8vd3d3LmlkcGYub3JnLzIwMDcvb3BmLyIgeG1sbnM6b294bWxjaGFydD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9vb3htbGNoYXJ0IiB4bWxuczpod3B1bml0Y2hhcj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciIgeG1sbnM6ZXB1Yj0iaHR0cDovL3d3dy5pZHBmLm9yZy8yMDA3L29wcyIgeG1sbnM6Y29uZmlnPSJ1cm46b2FzaXM6bmFtZXM6dGM6b3BlbmRvY3VtZW50OnhtbG5zOmNvbmZpZzoxLjAiIHZlcnNpb249IjEuNSIgc2VjQ250PSIxIj48aGg6YmVnaW5OdW0gcGFnZT0iMSIgZm9vdG5vdGU9IjEiIGVuZG5vdGU9IjEiIHBpYz0iMSIgdGJsPSIxIiBlcXVhdGlvbj0iMSIvPjxoaDpyZWZMaXN0PjxoaDpmb250ZmFjZXMgaXRlbUNudD0iNyI+PGhoOmZvbnRmYWNlIGxhbmc9IkhBTkdVTCIgZm9udENudD0iNyI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLrsJTtg5XssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjkiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI0IiBmYWNlPSLtnLTrqLzrqoXsobAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI1IiBmYWNlPSLtlZzslpHsi6DrqoXsobAiIHR5cGU9IkhGVCIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfTVlVTkdKTyIgd2VpZ2h0PSIwIiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMCIgbWlkbGluZT0iMCIgeEhlaWdodD0iMCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNiIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IkxBVElOIiBmb250Q250PSI3Ij48aGg6Zm9udCBpZD0iMCIgZmFjZT0i66eR7J2AIOqzoOuUlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iMyIgY29udHJhc3Q9IjIiIHN0cm9rZVZhcmlhdGlvbj0iMCIgYXJtU3R5bGU9IjAiIGxldHRlcmZvcm09IjIiIG1pZGxpbmU9IjAiIHhIZWlnaHQ9IjQiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjEiIGZhY2U9IuuwlO2DleyytCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iOSIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjIiIGZhY2U9Iu2VqOy0iOuhrOuPi+ybgCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjMiIGZhY2U9Iu2VqOy0iOuhrOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Iu2VnOyWkeyLoOuqheyhsCIgdHlwZT0iSEZUIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9NWVVOR0pPIiB3ZWlnaHQ9IjAiIHByb3BvcnRpb249IjAiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIwIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSIwIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI1IiBmYWNlPSJIQ0kgUG9wcHkiIHR5cGU9IkhGVCIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfTVlVTkdKTyIgd2VpZ2h0PSIwIiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMCIgbWlkbGluZT0iMCIgeEhlaWdodD0iMCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNiIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IkhBTkpBIiBmb250Q250PSI2Ij48aGg6Zm9udCBpZD0iMCIgZmFjZT0i66eR7J2AIOqzoOuUlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iMyIgY29udHJhc3Q9IjIiIHN0cm9rZVZhcmlhdGlvbj0iMCIgYXJtU3R5bGU9IjAiIGxldHRlcmZvcm09IjIiIG1pZGxpbmU9IjAiIHhIZWlnaHQ9IjQiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjEiIGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iMCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjIiIGZhY2U9Iu2VqOy0iOuhrOuPi+ybgCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjMiIGZhY2U9Iu2VqOy0iOuhrOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Iu2VnOyWkeyLoOuqheyhsCIgdHlwZT0iSEZUIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9NWVVOR0pPIiB3ZWlnaHQ9IjAiIHByb3BvcnRpb249IjAiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIwIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSIwIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI1IiBmYWNlPSLsl7DshLjshozsoJzrqqnssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PC9oaDpmb250ZmFjZT48aGg6Zm9udGZhY2UgbGFuZz0iSkFQQU5FU0UiIGZvbnRDbnQ9IjYiPjxoaDpmb250IGlkPSIwIiBmYWNlPSLrp5HsnYAg6rOg65SVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSIzIiBjb250cmFzdD0iMiIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMiIgbWlkbGluZT0iMCIgeEhlaWdodD0iNCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMSIgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMiIgZmFjZT0i7ZWo7LSI66Gs64+L7JuAIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMyIgZmFjZT0i7ZWo7LSI66Gs67CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNCIgZmFjZT0i7ZWc7JaR7Iug66qF7KGwIiB0eXBlPSJIRlQiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX01ZVU5HSk8iIHdlaWdodD0iMCIgcHJvcG9ydGlvbj0iMCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMCIgYXJtU3R5bGU9IjAiIGxldHRlcmZvcm09IjAiIG1pZGxpbmU9IjAiIHhIZWlnaHQ9IjAiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9IuyXsOyEuOyGjOygnOuqqeyytCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48L2hoOmZvbnRmYWNlPjxoaDpmb250ZmFjZSBsYW5nPSJPVEhFUiIgZm9udENudD0iNiI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjAiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI0IiBmYWNlPSLtlZzslpHsi6DrqoXsobAiIHR5cGU9IkhGVCIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfTVlVTkdKTyIgd2VpZ2h0PSIwIiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMCIgbWlkbGluZT0iMCIgeEhlaWdodD0iMCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNSIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjIiIGFybVN0eWxlPSIyIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIyIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IlNZTUJPTCIgZm9udENudD0iNiI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjAiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI0IiBmYWNlPSLtlZzslpHsi6DrqoXsobAiIHR5cGU9IkhGVCIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfTVlVTkdKTyIgd2VpZ2h0PSIwIiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMCIgbWlkbGluZT0iMCIgeEhlaWdodD0iMCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNSIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IlVTRVIiIGZvbnRDbnQ9IjYiPjxoaDpmb250IGlkPSIwIiBmYWNlPSLrp5HsnYAg6rOg65SVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSIzIiBjb250cmFzdD0iMiIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMiIgbWlkbGluZT0iMCIgeEhlaWdodD0iNCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMSIgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSIwIiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMiIgZmFjZT0i7ZWo7LSI66Gs64+L7JuAIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMyIgZmFjZT0i7ZWo7LSI66Gs67CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNCIgZmFjZT0i66qF7KGwIiB0eXBlPSJIRlQiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX01ZVU5HSk8iIHdlaWdodD0iMCIgcHJvcG9ydGlvbj0iMCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMCIgYXJtU3R5bGU9IjAiIGxldHRlcmZvcm09IjAiIG1pZGxpbmU9IjAiIHhIZWlnaHQ9IjAiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9IuyXsOyEuOyGjOygnOuqqeyytCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48L2hoOmZvbnRmYWNlPjwvaGg6Zm9udGZhY2VzPjxoaDpib3JkZXJGaWxscyBpdGVtQ250PSI0Ij48aGg6Ym9yZGVyRmlsbCBpZD0iMSIgdGhyZWVEPSIwIiBzaGFkb3c9IjAiIGNlbnRlckxpbmU9Ik5PTkUiIGJyZWFrQ2VsbFNlcGFyYXRlTGluZT0iMCI+PGhoOnNsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpiYWNrU2xhc2ggdHlwZT0iTk9ORSIgQ3Jvb2tlZD0iMCIgaXNDb3VudGVyPSIwIi8+PGhoOmxlZnRCb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6cmlnaHRCb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6dG9wQm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOmJvdHRvbUJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpkaWFnb25hbCB0eXBlPSJTT0xJRCIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48L2hoOmJvcmRlckZpbGw+PGhoOmJvcmRlckZpbGwgaWQ9IjIiIHRocmVlRD0iMCIgc2hhZG93PSIwIiBjZW50ZXJMaW5lPSJOT05FIiBicmVha0NlbGxTZXBhcmF0ZUxpbmU9IjAiPjxoaDpzbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6YmFja1NsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpsZWZ0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnJpZ2h0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnRvcEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpib3R0b21Cb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6ZGlhZ29uYWwgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhjOmZpbGxCcnVzaD48aGM6d2luQnJ1c2ggZmFjZUNvbG9yPSJub25lIiBoYXRjaENvbG9yPSIjRkYwMDAwMDAiIGFscGhhPSIwIi8+PC9oYzpmaWxsQnJ1c2g+PC9oaDpib3JkZXJGaWxsPjxoaDpib3JkZXJGaWxsIGlkPSIzIiB0aHJlZUQ9IjAiIHNoYWRvdz0iMCIgY2VudGVyTGluZT0iTk9ORSIgYnJlYWtDZWxsU2VwYXJhdGVMaW5lPSIwIj48aGg6c2xhc2ggdHlwZT0iTk9ORSIgQ3Jvb2tlZD0iMCIgaXNDb3VudGVyPSIwIi8+PGhoOmJhY2tTbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6bGVmdEJvcmRlciB0eXBlPSJTT0xJRCIgd2lkdGg9IjAuMTIgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnJpZ2h0Qm9yZGVyIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6dG9wQm9yZGVyIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6Ym90dG9tQm9yZGVyIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48L2hoOmJvcmRlckZpbGw+PGhoOmJvcmRlckZpbGwgaWQ9IjQiIHRocmVlRD0iMCIgc2hhZG93PSIwIiBjZW50ZXJMaW5lPSJOT05FIiBicmVha0NlbGxTZXBhcmF0ZUxpbmU9IjAiPjxoaDpzbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6YmFja1NsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpsZWZ0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnJpZ2h0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnRvcEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpib3R0b21Cb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6ZGlhZ29uYWwgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhjOmZpbGxCcnVzaD48aGM6d2luQnJ1c2ggZmFjZUNvbG9yPSJub25lIiBoYXRjaENvbG9yPSIjMDAwMDAwIiBhbHBoYT0iMCIvPjwvaGM6ZmlsbEJydXNoPjwvaGg6Ym9yZGVyRmlsbD48L2hoOmJvcmRlckZpbGxzPjxoaDpjaGFyUHJvcGVydGllcyBpdGVtQ250PSIxOCI+PGhoOmNoYXJQciBpZD0iMCIgaGVpZ2h0PSIxMDAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIxIj48aGg6Zm9udFJlZiBoYW5ndWw9IjEiIGxhdGluPSIxIiBoYW5qYT0iMSIgamFwYW5lc2U9IjEiIG90aGVyPSIxIiBzeW1ib2w9IjEiIHVzZXI9IjEiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjEiIGhlaWdodD0iMTAwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI1IiBsYXRpbj0iNCIgaGFuamE9IjQiIGphcGFuZXNlPSI0IiBvdGhlcj0iNCIgc3ltYm9sPSI0IiB1c2VyPSI0Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTA1IiBsYXRpbj0iMTA1IiBoYW5qYT0iMTA1IiBqYXBhbmVzZT0iMTA1IiBvdGhlcj0iMTA1IiBzeW1ib2w9IjEwNSIgdXNlcj0iMTA1Ii8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIyIiBoZWlnaHQ9IjEwMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iNSIgbGF0aW49IjQiIGhhbmphPSI0IiBqYXBhbmVzZT0iNCIgb3RoZXI9IjQiIHN5bWJvbD0iNCIgdXNlcj0iNCIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwNSIgbGF0aW49IjEwNSIgaGFuamE9IjEwNSIgamFwYW5lc2U9IjEwNSIgb3RoZXI9IjEwNSIgc3ltYm9sPSIxMDUiIHVzZXI9IjEwNSIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iNyIgbGF0aW49IjciIGhhbmphPSI3IiBqYXBhbmVzZT0iNyIgb3RoZXI9IjciIHN5bWJvbD0iNyIgdXNlcj0iNyIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMyIgaGVpZ2h0PSIxMjAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjYiIGxhdGluPSI2IiBoYW5qYT0iNSIgamFwYW5lc2U9IjUiIG90aGVyPSI1IiBzeW1ib2w9IjUiIHVzZXI9IjUiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjQiIGhlaWdodD0iMTQwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI2IiBsYXRpbj0iNiIgaGFuamE9IjUiIGphcGFuZXNlPSI1IiBvdGhlcj0iNSIgc3ltYm9sPSI1IiB1c2VyPSI1Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSI1IiBoZWlnaHQ9IjEyMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjEiPjxoaDpmb250UmVmIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iNiIgaGVpZ2h0PSIxNDAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIxIj48aGg6Zm9udFJlZiBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjciIGhlaWdodD0iODAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjYiIGxhdGluPSI2IiBoYW5qYT0iNSIgamFwYW5lc2U9IjUiIG90aGVyPSI1IiBzeW1ib2w9IjUiIHVzZXI9IjUiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDUiIGxhdGluPSIxMDUiIGhhbmphPSIxMDUiIGphcGFuZXNlPSIxMDUiIG90aGVyPSIxMDUiIHN5bWJvbD0iMTA1IiB1c2VyPSIxMDUiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjgiIGhlaWdodD0iMTgwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI2IiBsYXRpbj0iNiIgaGFuamE9IjUiIGphcGFuZXNlPSI1IiBvdGhlcj0iNSIgc3ltYm9sPSI1IiB1c2VyPSI1Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTA1IiBsYXRpbj0iMTA1IiBoYW5qYT0iMTA1IiBqYXBhbmVzZT0iMTA1IiBvdGhlcj0iMTA1IiBzeW1ib2w9IjEwNSIgdXNlcj0iMTA1Ii8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSI5IiBoZWlnaHQ9IjEwMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iMyIgbGF0aW49IjMiIGhhbmphPSIzIiBqYXBhbmVzZT0iMyIgb3RoZXI9IjMiIHN5bWJvbD0iMyIgdXNlcj0iMyIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTAiIGhlaWdodD0iOTAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjIiIGxhdGluPSIyIiBoYW5qYT0iMiIgamFwYW5lc2U9IjIiIG90aGVyPSIyIiBzeW1ib2w9IjIiIHVzZXI9IjIiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjExIiBoZWlnaHQ9IjEwMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iMiIgbGF0aW49IjIiIGhhbmphPSIyIiBqYXBhbmVzZT0iMiIgb3RoZXI9IjIiIHN5bWJvbD0iMiIgdXNlcj0iMiIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTIiIGhlaWdodD0iOTAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjMiIGxhdGluPSIzIiBoYW5qYT0iMyIgamFwYW5lc2U9IjMiIG90aGVyPSIzIiBzeW1ib2w9IjMiIHVzZXI9IjMiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjEzIiBoZWlnaHQ9IjkwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIyIiBsYXRpbj0iMiIgaGFuamE9IjIiIGphcGFuZXNlPSIyIiBvdGhlcj0iMiIgc3ltYm9sPSIyIiB1c2VyPSIyIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSItNSIgbGF0aW49Ii01IiBoYW5qYT0iLTUiIGphcGFuZXNlPSItNSIgb3RoZXI9Ii01IiBzeW1ib2w9Ii01IiB1c2VyPSItNSIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTQiIGhlaWdodD0iMTEwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIzIiBsYXRpbj0iMyIgaGFuamE9IjMiIGphcGFuZXNlPSIzIiBvdGhlcj0iMyIgc3ltYm9sPSIzIiB1c2VyPSIzIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIxNSIgaGVpZ2h0PSIxMTAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSI0Ij48aGg6Zm9udFJlZiBoYW5ndWw9IjYiIGxhdGluPSI2IiBoYW5qYT0iNSIgamFwYW5lc2U9IjUiIG90aGVyPSI1IiBzeW1ib2w9IjUiIHVzZXI9IjUiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjE2IiBoZWlnaHQ9IjExMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjQiPjxoaDpmb250UmVmIGhhbmd1bD0iNCIgbGF0aW49IjUiIGhhbmphPSIzIiBqYXBhbmVzZT0iMyIgb3RoZXI9IjMiIHN5bWJvbD0iMyIgdXNlcj0iMyIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTciIGhlaWdodD0iMTEwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iNCI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI2IiBsYXRpbj0iNiIgaGFuamE9IjUiIGphcGFuZXNlPSI1IiBvdGhlcj0iNSIgc3ltYm9sPSI1IiB1c2VyPSI1Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSItMTgiIGxhdGluPSItMTgiIGhhbmphPSItMTgiIGphcGFuZXNlPSItMTgiIG90aGVyPSItMTgiIHN5bWJvbD0iLTE4IiB1c2VyPSItMTgiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjwvaGg6Y2hhclByb3BlcnRpZXM+PGhoOnRhYlByb3BlcnRpZXMgaXRlbUNudD0iNCI+PGhoOnRhYlByIGlkPSIwIiBhdXRvVGFiTGVmdD0iMCIgYXV0b1RhYlJpZ2h0PSIwIi8+PGhoOnRhYlByIGlkPSIxIiBhdXRvVGFiTGVmdD0iMSIgYXV0b1RhYlJpZ2h0PSIwIi8+PGhoOnRhYlByIGlkPSIyIiBhdXRvVGFiTGVmdD0iMCIgYXV0b1RhYlJpZ2h0PSIwIj48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOnRhYkl0ZW0gcG9zPSIyNjA4NSIgdHlwZT0iTEVGVCIgbGVhZGVyPSJOT05FIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDp0YWJJdGVtIHBvcz0iNTIxNzAiIHR5cGU9IkxFRlQiIGxlYWRlcj0iTk9ORSIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOnRhYkl0ZW0gcG9zPSIzNDIyNSIgdHlwZT0iTEVGVCIgbGVhZGVyPSJOT05FIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDp0YWJJdGVtIHBvcz0iNjg0NTAiIHR5cGU9IkxFRlQiIGxlYWRlcj0iTk9ORSIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48L2hoOnRhYlByPjxoaDp0YWJQciBpZD0iMyIgYXV0b1RhYkxlZnQ9IjAiIGF1dG9UYWJSaWdodD0iMCI+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDp0YWJJdGVtIHBvcz0iNDc0IiB0eXBlPSJMRUZUIiBsZWFkZXI9Ik5PTkUiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOnRhYkl0ZW0gcG9zPSI5NDgiIHR5cGU9IkxFRlQiIGxlYWRlcj0iTk9ORSIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48L2hoOnRhYlByPjwvaGg6dGFiUHJvcGVydGllcz48aGg6bnVtYmVyaW5ncyBpdGVtQ250PSIxIj48aGg6bnVtYmVyaW5nIGlkPSIxIiBzdGFydD0iMCI+PGhoOnBhcmFIZWFkIHN0YXJ0PSIxIiBsZXZlbD0iMSIgYWxpZ249IkxFRlQiIHVzZUluc3RXaWR0aD0iMSIgYXV0b0luZGVudD0iMSIgd2lkdGhBZGp1c3Q9IjAiIHRleHRPZmZzZXRUeXBlPSJQRVJDRU5UIiB0ZXh0T2Zmc2V0PSI1MCIgbnVtRm9ybWF0PSJESUdJVCIgY2hhclBySURSZWY9IjQyOTQ5NjcyOTUiIGNoZWNrYWJsZT0iMCI+XjEuPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSIyIiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIxIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkhBTkdVTF9TWUxMQUJMRSIgY2hhclBySURSZWY9IjQyOTQ5NjcyOTUiIGNoZWNrYWJsZT0iMCI+XjIuPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSIzIiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIxIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eMyk8L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjQiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjEiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iSEFOR1VMX1NZTExBQkxFIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eNCk8L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjUiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjEiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjAiPiheNSk8L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjYiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjEiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iSEFOR1VMX1NZTExBQkxFIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj4oXjYpPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSI3IiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIxIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkNJUkNMRURfRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjEiPl43PC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSI4IiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIwIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSIwIiBjaGVja2FibGU9IjAiLz48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSI5IiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIwIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSIwIiBjaGVja2FibGU9IjAiLz48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSIxMCIgYWxpZ249IkxFRlQiIHVzZUluc3RXaWR0aD0iMCIgYXV0b0luZGVudD0iMCIgd2lkdGhBZGp1c3Q9IjAiIHRleHRPZmZzZXRUeXBlPSJQRVJDRU5UIiB0ZXh0T2Zmc2V0PSIwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iMCIgY2hlY2thYmxlPSIwIi8+PC9oaDpudW1iZXJpbmc+PC9oaDpudW1iZXJpbmdzPjxoaDpidWxsZXRzIGl0ZW1DbnQ9IjEiPjxoaDpidWxsZXQgaWQ9IjEiIGNoYXI9Ii0iIHVzZUltYWdlPSIwIj48aGg6cGFyYUhlYWQgbGV2ZWw9IjAiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjAiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjAiLz48L2hoOmJ1bGxldD48L2hoOmJ1bGxldHM+PGhoOnBhcmFQcm9wZXJ0aWVzIGl0ZW1DbnQ9IjIyIj48aGg6cGFyYVByIGlkPSIwIiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjEiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iMSIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIyIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjIiIHRhYlBySURSZWY9IjAiIGNvbmRlbnNlPSIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkNFTlRFUiIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIzIiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJMRUZUIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJCUkVBS19XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIyIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjQiIHRhYlBySURSZWY9IjAiIGNvbmRlbnNlPSIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkxFRlQiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik5PTkUiIGlkUmVmPSIwIiBsZXZlbD0iMCIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IkJSRUFLX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjIyMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMDAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjQ0MDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMDAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjEiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iNSIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iTEVGVCIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNDA5ODgiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMDAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjgxOTc2IiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTAwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIxIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjYiIHRhYlBySURSZWY9IjIiIGNvbmRlbnNlPSIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkNFTlRFUiIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI3IiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjE1MDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjMwMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjIiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iOCIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE1MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE1MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI5IiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJMRUZUIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJCUkVBS19XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTMwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTMwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIyIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjEwIiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSItMTMxMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTMwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iLTI2MjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjEzMCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxMSIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMCIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMTAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxMiIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iNiIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNzAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMTQwMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjIiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iMTMiIHRhYlBySURSZWY9IjEiIGNvbmRlbnNlPSIyMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJPVVRMSU5FIiBpZFJlZj0iMCIgbGV2ZWw9IjUiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjYwMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjEyMDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIyIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjE0IiB0YWJQcklEUmVmPSIxIiBjb25kZW5zZT0iMjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSI0Ii8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI1MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIxMDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxNSIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMyIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iODAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxNiIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMiIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMzAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxNyIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMSIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxOCIgdGFiUHJJRFJlZj0iMyIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIyIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjE5IiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSItMTM2NSIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iLTI3MzAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMiIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIyMCIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iLTEzNjUiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9Ii0yNzMwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjIiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iMjEiIHRhYlBySURSZWY9IjAiIGNvbmRlbnNlPSIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9IkJVTExFVCIgaWRSZWY9IjEiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iLTEzNjUiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9Ii0yNzMwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjIiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PC9oaDpwYXJhUHJvcGVydGllcz48aGg6c3R5bGVzIGl0ZW1DbnQ9IjE3Ij48aGg6c3R5bGUgaWQ9IjAiIHR5cGU9IlBBUkEiIG5hbWU9IuuwlO2Dleq4gCIgZW5nTmFtZT0iTm9ybWFsIiBwYXJhUHJJRFJlZj0iMSIgY2hhclBySURSZWY9IjkiIG5leHRTdHlsZUlEUmVmPSIwIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIxIiB0eXBlPSJQQVJBIiBuYW1lPSLrs7jrrLgiIGVuZ05hbWU9IkJvZHkiIHBhcmFQcklEUmVmPSI3IiBjaGFyUHJJRFJlZj0iOSIgbmV4dFN0eWxlSURSZWY9IjEiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjIiIHR5cGU9IlBBUkEiIG5hbWU9IuqwnOyalCAxIiBlbmdOYW1lPSJPdXRsaW5lIDEiIHBhcmFQcklEUmVmPSIxMSIgY2hhclBySURSZWY9IjkiIG5leHRTdHlsZUlEUmVmPSIyIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIzIiB0eXBlPSJQQVJBIiBuYW1lPSLqsJzsmpQgMiIgZW5nTmFtZT0iT3V0bGluZSAyIiBwYXJhUHJJRFJlZj0iMTciIGNoYXJQcklEUmVmPSI5IiBuZXh0U3R5bGVJRFJlZj0iMyIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNCIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDMiIGVuZ05hbWU9Ik91dGxpbmUgMyIgcGFyYVBySURSZWY9IjE2IiBjaGFyUHJJRFJlZj0iOSIgbmV4dFN0eWxlSURSZWY9IjQiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjUiIHR5cGU9IlBBUkEiIG5hbWU9IuqwnOyalCA0IiBlbmdOYW1lPSJPdXRsaW5lIDQiIHBhcmFQcklEUmVmPSIxNSIgY2hhclBySURSZWY9IjkiIG5leHRTdHlsZUlEUmVmPSI1IiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSI2IiB0eXBlPSJQQVJBIiBuYW1lPSLqsJzsmpQgNSIgZW5nTmFtZT0iT3V0bGluZSA1IiBwYXJhUHJJRFJlZj0iMTQiIGNoYXJQcklEUmVmPSI5IiBuZXh0U3R5bGVJRFJlZj0iNiIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNyIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDYiIGVuZ05hbWU9Ik91dGxpbmUgNiIgcGFyYVBySURSZWY9IjEzIiBjaGFyUHJJRFJlZj0iOSIgbmV4dFN0eWxlSURSZWY9IjciIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjgiIHR5cGU9IlBBUkEiIG5hbWU9IuqwnOyalCA3IiBlbmdOYW1lPSJPdXRsaW5lIDciIHBhcmFQcklEUmVmPSIxMiIgY2hhclBySURSZWY9IjkiIG5leHRTdHlsZUlEUmVmPSI4IiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSI5IiB0eXBlPSJQQVJBIiBuYW1lPSLsqr0g67KI7Zi4IiBlbmdOYW1lPSJQYWdlIE51bWJlciIgcGFyYVBySURSZWY9IjEiIGNoYXJQcklEUmVmPSIxMSIgbmV4dFN0eWxlSURSZWY9IjkiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjEwIiB0eXBlPSJQQVJBIiBuYW1lPSLrqLjrpqzrp5AiIGVuZ05hbWU9IkhlYWRlciIgcGFyYVBySURSZWY9IjgiIGNoYXJQcklEUmVmPSIxMCIgbmV4dFN0eWxlSURSZWY9IjEwIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIxMSIgdHlwZT0iUEFSQSIgbmFtZT0i6rCB7KO8IiBlbmdOYW1lPSJGb290bm90ZSIgcGFyYVBySURSZWY9IjEwIiBjaGFyUHJJRFJlZj0iMTIiIG5leHRTdHlsZUlEUmVmPSIxMSIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iMTIiIHR5cGU9IlBBUkEiIG5hbWU9IuuvuOyjvCIgZW5nTmFtZT0iRW5kbm90ZSIgcGFyYVBySURSZWY9IjEwIiBjaGFyUHJJRFJlZj0iMTIiIG5leHRTdHlsZUlEUmVmPSIxMiIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iMTMiIHR5cGU9IlBBUkEiIG5hbWU9IuuplOuqqCIgZW5nTmFtZT0iTWVtbyIgcGFyYVBySURSZWY9IjkiIGNoYXJQcklEUmVmPSIxMyIgbmV4dFN0eWxlSURSZWY9IjEzIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIxNCIgdHlwZT0iUEFSQSIgbmFtZT0iTVPrsJTtg5XquIAiIGVuZ05hbWU9Ik1TIiBwYXJhUHJJRFJlZj0iMCIgY2hhclBySURSZWY9IjAiIG5leHRTdHlsZUlEUmVmPSIxNCIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iMTUiIHR5cGU9IlBBUkEiIG5hbWU9Ik1zb0JvZHlUZXh0IiBlbmdOYW1lPSJNc29Cb2R5VGV4dCIgcGFyYVBySURSZWY9IjQiIGNoYXJQcklEUmVmPSI1IiBuZXh0U3R5bGVJRFJlZj0iMTUiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjE2IiB0eXBlPSJQQVJBIiBuYW1lPSLsoJzrqqkgMSIgZW5nTmFtZT0iaDEiIHBhcmFQcklEUmVmPSI1IiBjaGFyUHJJRFJlZj0iNiIgbmV4dFN0eWxlSURSZWY9IjE2IiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PC9oaDpzdHlsZXM+PC9oaDpyZWZMaXN0PjxoaDpjb21wYXRpYmxlRG9jdW1lbnQgdGFyZ2V0UHJvZ3JhbT0iSFdQMjAxWCI+PGhoOmxheW91dENvbXBhdGliaWxpdHkvPjwvaGg6Y29tcGF0aWJsZURvY3VtZW50PjxoaDpkb2NPcHRpb24+PGhoOmxpbmtpbmZvIHBhdGg9IiIgcGFnZUluaGVyaXQ9IjAiIGZvb3Rub3RlSW5oZXJpdD0iMCIvPjwvaGg6ZG9jT3B0aW9uPjxoaDp0cmFja2NoYWdlQ29uZmlnIGZsYWdzPSI1NiIvPjwvaGg6aGVhZD4="], ["BinData/image1.png", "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"], ["Contents/section0.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aHM6c2VjIHhtbG5zOmhhPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2FwcCIgeG1sbnM6aHA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvcGFyYWdyYXBoIiB4bWxuczpocDEwPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L3BhcmFncmFwaCIgeG1sbnM6aHM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvc2VjdGlvbiIgeG1sbnM6aGM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvY29yZSIgeG1sbnM6aGg9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvaGVhZCIgeG1sbnM6aGhzPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2hpc3RvcnkiIHhtbG5zOmhtPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL21hc3Rlci1wYWdlIiB4bWxuczpocGY9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL3NjaGVtYS8yMDExL2hwZiIgeG1sbnM6ZGM9Imh0dHA6Ly9wdXJsLm9yZy9kYy9lbGVtZW50cy8xLjEvIiB4bWxuczpvcGY9Imh0dHA6Ly93d3cuaWRwZi5vcmcvMjAwNy9vcGYvIiB4bWxuczpvb3htbGNoYXJ0PSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L29veG1sY2hhcnQiIHhtbG5zOmh3cHVuaXRjaGFyPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIiB4bWxuczplcHViPSJodHRwOi8vd3d3LmlkcGYub3JnLzIwMDcvb3BzIiB4bWxuczpjb25maWc9InVybjpvYXNpczpuYW1lczp0YzpvcGVuZG9jdW1lbnQ6eG1sbnM6Y29uZmlnOjEuMCI+PGhwOnAgaWQ9IjAiIHBhcmFQcklEUmVmPSIxOCIgc3R5bGVJRFJlZj0iMTQiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMSI+PGhwOnNlY1ByIGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIHNwYWNlQ29sdW1ucz0iMTEzNCIgdGFiU3RvcD0iODAwMCIgdGFiU3RvcFZhbD0iNDAwMCIgdGFiU3RvcFVuaXQ9IkhXUFVOSVQiIG91dGxpbmVTaGFwZUlEUmVmPSIxIiBtZW1vU2hhcGVJRFJlZj0iMCIgdGV4dFZlcnRpY2FsV2lkdGhIZWFkPSIwIiBtYXN0ZXJQYWdlQ250PSIwIj48aHA6Z3JpZCBsaW5lR3JpZD0iMCIgY2hhckdyaWQ9IjAiIHdvbmdnb2ppRm9ybWF0PSIwIi8+PGhwOnN0YXJ0TnVtIHBhZ2VTdGFydHNPbj0iQk9USCIgcGFnZT0iMCIgcGljPSIwIiB0Ymw9IjAiIGVxdWF0aW9uPSIwIi8+PGhwOnZpc2liaWxpdHkgaGlkZUZpcnN0SGVhZGVyPSIwIiBoaWRlRmlyc3RGb290ZXI9IjAiIGhpZGVGaXJzdE1hc3RlclBhZ2U9IjAiIGJvcmRlcj0iU0hPV19BTEwiIGZpbGw9IlNIT1dfQUxMIiBoaWRlRmlyc3RQYWdlTnVtPSIwIiBoaWRlRmlyc3RFbXB0eUxpbmU9IjAiIHNob3dMaW5lTnVtYmVyPSIwIi8+PGhwOmxpbmVOdW1iZXJTaGFwZSByZXN0YXJ0VHlwZT0iMCIgY291bnRCeT0iMCIgZGlzdGFuY2U9IjAiIHN0YXJ0TnVtYmVyPSIwIi8+PGhwOnBhZ2VQciBsYW5kc2NhcGU9IldJREVMWSIgd2lkdGg9IjU5NTI4IiBoZWlnaHQ9Ijg0MTg4IiBndXR0ZXJUeXBlPSJMRUZUX09OTFkiPjxocDptYXJnaW4gaGVhZGVyPSIyODM1IiBmb290ZXI9IjI4MzUiIGd1dHRlcj0iMCIgbGVmdD0iNzA4NyIgcmlnaHQ9IjcwODciIHRvcD0iNDI1MiIgYm90dG9tPSIyODM1Ii8+PC9ocDpwYWdlUHI+PGhwOmZvb3ROb3RlUHI+PGhwOmF1dG9OdW1Gb3JtYXQgdHlwZT0iRElHSVQiIHVzZXJDaGFyPSIiIHByZWZpeENoYXI9IiIgc3VmZml4Q2hhcj0iKSIgc3Vwc2NyaXB0PSIwIi8+PGhwOm5vdGVMaW5lIGxlbmd0aD0iLTEiIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48aHA6bm90ZVNwYWNpbmcgYmV0d2Vlbk5vdGVzPSIyODMiIGJlbG93TGluZT0iNTY3IiBhYm92ZUxpbmU9Ijg1MCIvPjxocDpudW1iZXJpbmcgdHlwZT0iQ09OVElOVU9VUyIgbmV3TnVtPSIxIi8+PGhwOnBsYWNlbWVudCBwbGFjZT0iRUFDSF9DT0xVTU4iIGJlbmVhdGhUZXh0PSIwIi8+PC9ocDpmb290Tm90ZVByPjxocDplbmROb3RlUHI+PGhwOmF1dG9OdW1Gb3JtYXQgdHlwZT0iRElHSVQiIHVzZXJDaGFyPSIiIHByZWZpeENoYXI9IiIgc3VmZml4Q2hhcj0iKSIgc3Vwc2NyaXB0PSIwIi8+PGhwOm5vdGVMaW5lIGxlbmd0aD0iMTQ2OTIzNDQiIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48aHA6bm90ZVNwYWNpbmcgYmV0d2Vlbk5vdGVzPSIwIiBiZWxvd0xpbmU9IjU2NyIgYWJvdmVMaW5lPSI4NTAiLz48aHA6bnVtYmVyaW5nIHR5cGU9IkNPTlRJTlVPVVMiIG5ld051bT0iMSIvPjxocDpwbGFjZW1lbnQgcGxhY2U9IkVORF9PRl9ET0NVTUVOVCIgYmVuZWF0aFRleHQ9IjAiLz48L2hwOmVuZE5vdGVQcj48aHA6cGFnZUJvcmRlckZpbGwgdHlwZT0iQk9USCIgYm9yZGVyRmlsbElEUmVmPSIxIiB0ZXh0Qm9yZGVyPSJQQVBFUiIgaGVhZGVySW5zaWRlPSIwIiBmb290ZXJJbnNpZGU9IjAiIGZpbGxBcmVhPSJQQVBFUiI+PGhwOm9mZnNldCBsZWZ0PSIxNDE3IiByaWdodD0iMTQxNyIgdG9wPSIxNDE3IiBib3R0b209IjE0MTciLz48L2hwOnBhZ2VCb3JkZXJGaWxsPjxocDpwYWdlQm9yZGVyRmlsbCB0eXBlPSJFVkVOIiBib3JkZXJGaWxsSURSZWY9IjEiIHRleHRCb3JkZXI9IlBBUEVSIiBoZWFkZXJJbnNpZGU9IjAiIGZvb3Rlckluc2lkZT0iMCIgZmlsbEFyZWE9IlBBUEVSIj48aHA6b2Zmc2V0IGxlZnQ9IjE0MTciIHJpZ2h0PSIxNDE3IiB0b3A9IjE0MTciIGJvdHRvbT0iMTQxNyIvPjwvaHA6cGFnZUJvcmRlckZpbGw+PGhwOnBhZ2VCb3JkZXJGaWxsIHR5cGU9Ik9ERCIgYm9yZGVyRmlsbElEUmVmPSIxIiB0ZXh0Qm9yZGVyPSJQQVBFUiIgaGVhZGVySW5zaWRlPSIwIiBmb290ZXJJbnNpZGU9IjAiIGZpbGxBcmVhPSJQQVBFUiI+PGhwOm9mZnNldCBsZWZ0PSIxNDE3IiByaWdodD0iMTQxNyIgdG9wPSIxNDE3IiBib3R0b209IjE0MTciLz48L2hwOnBhZ2VCb3JkZXJGaWxsPjwvaHA6c2VjUHI+PGhwOmN0cmw+PGhwOmNvbFByIGlkPSIiIHR5cGU9Ik5FV1NQQVBFUiIgbGF5b3V0PSJMRUZUIiBjb2xDb3VudD0iMSIgc2FtZVN6PSIxIiBzYW1lR2FwPSIwIi8+PC9ocDpjdHJsPjwvaHA6cnVuPjxocDpydW4gY2hhclBySURSZWY9IjEiPjxocDp0Plvrs4Tsp4A8L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMiI+PGhwOnQ+IDwvaHA6dD48L2hwOnJ1bj48aHA6cnVuIGNoYXJQcklEUmVmPSIxIj48aHA6dD7soJw07Zi4PC9ocDp0PjwvaHA6cnVuPjxocDpydW4gY2hhclBySURSZWY9IjIiPjxocDp0PiA8L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMSI+PGhwOnQ+7ISc7IudXTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMDAwIiB0ZXh0aGVpZ2h0PSIxMDAwIiBiYXNlbGluZT0iODUwIiBzcGFjaW5nPSI2MDAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI0NTM1MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjIiIHN0eWxlSURSZWY9IjE0IiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjgiPjxocDp0PuyYgeyImOymnSDssqjrtoDslpHsi508L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNyIvPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMTYwMCIgdmVydHNpemU9IjE4MDAiIHRleHRoZWlnaHQ9IjE4MDAiIGJhc2VsaW5lPSIxNTMwIiBzcGFjaW5nPSIxMDgwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iNDUzNTIiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE0Ij48aHA6dGJsIGlkPSIxMTc5MjM4NTU3IiB6T3JkZXI9IjAiIG51bWJlcmluZ1R5cGU9IlRBQkxFIiB0ZXh0V3JhcD0iVE9QX0FORF9CT1RUT00iIHRleHRGbG93PSJCT1RIX1NJREVTIiBsb2NrPSIwIiBkcm9wY2Fwc3R5bGU9Ik5vbmUiIHBhZ2VCcmVhaz0iQ0VMTCIgcmVwZWF0SGVhZGVyPSIxIiByb3dDbnQ9IjMiIGNvbENudD0iNCIgY2VsbFNwYWNpbmc9IjAiIGJvcmRlckZpbGxJRFJlZj0iMyIgbm9BZGp1c3Q9IjAiPjxocDpzeiB3aWR0aD0iNDUwNjciIHdpZHRoUmVsVG89IkFCU09MVVRFIiBoZWlnaHQ9IjczNjA0IiBoZWlnaHRSZWxUbz0iQUJTT0xVVEUiIHByb3RlY3Q9IjAiLz48aHA6cG9zIHRyZWF0QXNDaGFyPSIxIiBhZmZlY3RMU3BhY2luZz0iMCIgZmxvd1dpdGhUZXh0PSIxIiBhbGxvd092ZXJsYXA9IjAiIGhvbGRBbmNob3JBbmRTTz0iMCIgdmVydFJlbFRvPSJQQVJBIiBob3J6UmVsVG89IlBBUkEiIHZlcnRBbGlnbj0iVE9QIiBob3J6QWxpZ249IkxFRlQiIHZlcnRPZmZzZXQ9IjAiIGhvcnpPZmZzZXQ9IjAiLz48aHA6b3V0TWFyZ2luIGxlZnQ9IjE0MSIgcmlnaHQ9IjE0MSIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PGhwOmluTWFyZ2luIGxlZnQ9IjE0MSIgcmlnaHQ9IjE0MSIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PGhwOnRyPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjIiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTUiPjxocDp0PuyCrOyaqeu2gOyEnCjrtoDshJzsvZTrk5wpPC9ocDp0PjwvaHA6cnVuPjxocDpydW4gY2hhclBySURSZWY9IjE2Ii8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iMTA5ODQiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIwIiByb3dBZGRyPSIwIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMTI2NiIgaGVpZ2h0PSIzMjE1Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iMTQxIiByaWdodD0iMTQxIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTciPjxocDp0PiA8L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTUiPjxocDp0PuuwqeyCrOyEoO2VmeqzvCgyOTE4KTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIxMDk4NCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjEiIHJvd0FkZHI9IjAiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjExMjY2IiBoZWlnaHQ9IjMyMTUiLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSIxNDEiIHJpZ2h0PSIxNDEiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSIzIj48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMiIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNSI+PGhwOnQ+7KCEIO2RnCDrsogg7Zi4PC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjEwOTg0IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMiIgcm93QWRkcj0iMCIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIxIiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iMTEyNjYiIGhlaWdodD0iMzIxNSIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjE0MSIgcmlnaHQ9IjE0MSIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48aHA6dGMgbmFtZT0iIiBoZWFkZXI9IjAiIGhhc01hcmdpbj0iMCIgcHJvdGVjdD0iMCIgZWRpdGFibGU9IjAiIGRpcnR5PSIwIiBib3JkZXJGaWxsSURSZWY9IjMiPjxocDpzdWJMaXN0IGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIGxpbmVXcmFwPSJCUkVBSyIgdmVydEFsaWduPSJDRU5URVIiIGxpbmtMaXN0SURSZWY9IjAiIGxpbmtMaXN0TmV4dElEUmVmPSIwIiB0ZXh0V2lkdGg9IjAiIHRleHRIZWlnaHQ9IjAiIGhhc1RleHRSZWY9IjAiIGhhc051bVJlZj0iMCI+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIyIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE1Ii8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iMTA5ODQiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIzIiByb3dBZGRyPSIwIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMTI2OSIgaGVpZ2h0PSIzMjE1Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iMTQxIiByaWdodD0iMTQxIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjwvaHA6dHI+PGhwOnRyPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjIiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTUiPjxocDp0PuyCrOyaqSDrgrTsmqk8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iMTA5ODQiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIwIiByb3dBZGRyPSIxIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMTI2NiIgaGVpZ2h0PSI5ODM3Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iMTQxIiByaWdodD0iMTQxIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjE5IiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD4o7J2867CYIOyGjOuqqO2SiCDqtazsnoUg7J6R7ISx7JiI7IucKTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMCIgcGFyYVBySURSZWY9IjE5IiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD4tIOyghOyCsOyLpOyKteyLpCDsoITsgrAg7IaM66qo7ZKIIOq1rOyehSjsiqTsnITsua0g7ZeI67iMIDXtj6ztirgg7Jm4IDXqsbQpPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMTc2MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMTkiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTYiLz48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjM1MjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMCIgcGFyYVBySURSZWY9IjE5IiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD4o7ZaJ7IKsIOyngOy2nCDsnpHshLEg7JiI7IucKTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjUyODAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMCIgcGFyYVBySURSZWY9IjIwIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD7tlZnqs7wg7ZaJ7IKsIOqwhOuLtO2ajOu5hCDsp4Dstpwo67Cp7IKs7ISgIOyViOyghCDrsI8g6rec7KCcIOyngOyLne2VqOyWkSDsm4ztgazsg7UgKTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjcwNDAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjIxIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD7snbwgIOyLnDogMjAyNi4xMS4wNi4o6riIKSAxMzowMH4xODozMDwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9Ijg4MDAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjI0OTAzNjgiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIyMSIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNiI+PGhwOnQ+7J6lICDshow6IOygleydmOq0gCDrjIDqsJXri7k8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxMDU2MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMjQ5MDM2OCIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjIxIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD7ssLjshJ3snpA6IOuwqeyCrOyEoO2VmeqzvCDqtozsnbjsmqkg7ZWZ6rO87J6lIOyZuCDsnqztlZnsg50gMTAw66qFPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMTIzMjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjI0OTAzNjgiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjAiIHBhcmFQcklEUmVmPSIyMCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNiIvPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMTQwODAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMCIgcGFyYVBySURSZWY9IjIwIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD4o7ZWZ6rO8IO2ajOydmOu5hCDsp4Dstpwg7J6R7ISxIOyYiOyLnCk8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxNTg0MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMjAiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTYiPjxocDp0PuuwqeyCrOyEoO2VmeqzvCDtlZnqs7wg7J247IKs7JyE7JuQ7ZqMKOuYkOuKlCDqtZDsnKHtmIHsi6DsnITsm5DtmowpIO2ajOydmOu5hCDsp4Dstpw8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxNzYwMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMjEiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTYiPjxocDp0PuuFvOydmCDslYjqsbQ8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxOTM2MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMjQ5MDM2OCIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMCIgcGFyYVBySURSZWY9IjIwIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ij48aHA6dD4gMSkg67mE7KCE7J6E6rWQ7JuQKOyXsOq1rOq1kOyImCwg6rK47J246rWQ7IiYLCDqsJXsgqwpIOyerOyehOyaqSDsnZjqsrA8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIyMTEyMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMzNTE2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMjAiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTYiPjxocDp0PiAyKSAyMDI37ZWZ64WE64+EIDHtlZnquLAg7ZWZ67aAIOq1kOqzvOuqqSDqsJzshKQg64W87J2YPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMjI4ODAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSIzMzUxNiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjEiIHJvd0FkZHI9IjEiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMyIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjMzODAxIiBoZWlnaHQ9Ijk4MzciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSIxNDEiIHJpZ2h0PSIxNDEiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PC9ocDp0cj48aHA6dHI+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjEiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSIzIj48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iVE9QIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMSIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNSI+PGhwOnQ+7JiB7IiY7KadIOyyqOu2gDogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICDsgqzsmqnquIjslaE6ICAgICAgICAgICDsm5AgKCDrp6QpPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ0MDc2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMSIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNSIvPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMTc2MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ0MDc2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMSIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNSI+PGhwOnQ+ICAgPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMzUyMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ0MDc2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMSIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNSI+PGhwOnQ+ICAgPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iNTI4MCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ0MDc2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMCIgcm93QWRkcj0iMiIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSI0IiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iNDUwNjciIGhlaWdodD0iNDYxMjciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI4NTAiIHJpZ2h0PSIxNDEiIHRvcD0iODUwIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PC9ocDp0cj48L2hwOnRibD48aHA6dC8+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iNzM4ODYiIHRleHRoZWlnaHQ9IjczODg2IiBiYXNlbGluZT0iNjI4MDMiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ1MzUyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iMyIgc3R5bGVJRFJlZj0iMTUiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMyI+PGhwOnQ+PGhwOnRhYiB3aWR0aD0iNDAwMCIgbGVhZGVyPSIwIiB0eXBlPSIxIi8+PGhwOnRhYiB3aWR0aD0iNDAwMCIgbGVhZGVyPSIwIiB0eXBlPSIxIi8+PGhwOnRhYiB3aWR0aD0iNDAwMCIgbGVhZGVyPSIwIiB0eXBlPSIxIi8+ICAgIDxocDp0YWIgd2lkdGg9IjE2MDAiIGxlYWRlcj0iMCIgdHlwZT0iMSIvPjxocDp0YWIgd2lkdGg9IjQwMDAiIGxlYWRlcj0iMCIgdHlwZT0iMSIvPjxocDp0YWIgd2lkdGg9IjQwMDAiIGxlYWRlcj0iMCIgdHlwZT0iMSIvPjwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMjAwIiB0ZXh0aGVpZ2h0PSIxMjAwIiBiYXNlbGluZT0iMTAyMCIgc3BhY2luZz0iNzIwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iNDUzNTIiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjAiIHBhcmFQcklEUmVmPSIzIiBzdHlsZUlEUmVmPSIxNSIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIzIj48aHA6dD48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz48aHA6dGFiIHdpZHRoPSI0MDAwIiBsZWFkZXI9IjAiIHR5cGU9IjEiLz4gIDIwMjbrhYQgICAgICDsm5QgICAgICDsnbwgPC9ocDp0PjxocDpwaWMgaWQ9IjExOTA3NjU4NjkiIHpPcmRlcj0iMSIgbnVtYmVyaW5nVHlwZT0iUElDVFVSRSIgdGV4dFdyYXA9IklOX0ZST05UX09GX1RFWFQiIHRleHRGbG93PSJCT1RIX1NJREVTIiBsb2NrPSIwIiBkcm9wY2Fwc3R5bGU9Ik5vbmUiIGhyZWY9IiIgZ3JvdXBMZXZlbD0iMCIgaW5zdGlkPSIxMTcwMjQwNDYiIHJldmVyc2U9IjAiPjxocDpvZmZzZXQgeD0iMCIgeT0iMCIvPjxocDpvcmdTeiB3aWR0aD0iMjg4MCIgaGVpZ2h0PSIzNzgwIi8+PGhwOmN1clN6IHdpZHRoPSIwIiBoZWlnaHQ9IjAiLz48aHA6ZmxpcCBob3Jpem9udGFsPSIwIiB2ZXJ0aWNhbD0iMCIvPjxocDpyb3RhdGlvbkluZm8gYW5nbGU9IjAiIGNlbnRlclg9IjE0NDAiIGNlbnRlclk9IjE4OTAiIHJvdGF0ZWltYWdlPSIxIi8+PGhwOnJlbmRlcmluZ0luZm8+PGhjOnRyYW5zTWF0cml4IGUxPSIxIiBlMj0iMCIgZTM9IjAiIGU0PSIwIiBlNT0iMSIgZTY9IjAiLz48aGM6c2NhTWF0cml4IGUxPSIxIiBlMj0iMCIgZTM9IjAiIGU0PSIwIiBlNT0iMSIgZTY9IjAiLz48aGM6cm90TWF0cml4IGUxPSIxIiBlMj0iMCIgZTM9IjAiIGU0PSIwIiBlNT0iMSIgZTY9IjAiLz48L2hwOnJlbmRlcmluZ0luZm8+PGhjOmltZyBiaW5hcnlJdGVtSURSZWY9ImltYWdlMSIgYnJpZ2h0PSIwIiBjb250cmFzdD0iMCIgZWZmZWN0PSJSRUFMX1BJQyIgYWxwaGE9IjAiLz48aHA6aW1nUmVjdD48aGM6cHQwIHg9IjAiIHk9IjAiLz48aGM6cHQxIHg9IjI4ODAiIHk9IjAiLz48aGM6cHQyIHg9IjI4ODAiIHk9IjM3ODAiLz48aGM6cHQzIHg9IjAiIHk9IjM3ODAiLz48L2hwOmltZ1JlY3Q+PGhwOmltZ0NsaXAgbGVmdD0iMCIgcmlnaHQ9Ijg4ODAiIHRvcD0iMCIgYm90dG9tPSIxMTU4MCIvPjxocDppbk1hcmdpbiBsZWZ0PSIwIiByaWdodD0iMCIgdG9wPSIwIiBib3R0b209IjAiLz48aHA6aW1nRGltIGRpbXdpZHRoPSI4ODgwIiBkaW1oZWlnaHQ9IjExNTgwIi8+PGhwOmVmZmVjdHMvPjxocDpzeiB3aWR0aD0iMjg4MCIgd2lkdGhSZWxUbz0iQUJTT0xVVEUiIGhlaWdodD0iMzc4MCIgaGVpZ2h0UmVsVG89IkFCU09MVVRFIiBwcm90ZWN0PSIwIi8+PGhwOnBvcyB0cmVhdEFzQ2hhcj0iMCIgYWZmZWN0TFNwYWNpbmc9IjAiIGZsb3dXaXRoVGV4dD0iMSIgYWxsb3dPdmVybGFwPSIwIiBob2xkQW5jaG9yQW5kU089IjAiIHZlcnRSZWxUbz0iUEFSQSIgaG9yelJlbFRvPSJDT0xVTU4iIHZlcnRBbGlnbj0iVE9QIiBob3J6QWxpZ249IkxFRlQiIHZlcnRPZmZzZXQ9IjY2MCIgaG9yek9mZnNldD0iMzk4MzYiLz48aHA6b3V0TWFyZ2luIGxlZnQ9IjAiIHJpZ2h0PSIwIiB0b3A9IjAiIGJvdHRvbT0iMCIvPjxocDpzaGFwZUNvbW1lbnQ+6re466a87J6F64uI64ukLg0K7JuQ67O4IOq3uOumvOydmCDsnbTrpoQ6IOq2jOyduOyaqSDrj4TsnqUucG5nDQrsm5Drs7gg6re466a87J2YIO2BrOq4sDog6rCA66GcIDExOHBpeGVsLCDshLjroZwgMTU0cGl4ZWw8L2hwOnNoYXBlQ29tbWVudD48L2hwOnBpYz48aHA6dC8+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxOTIwIiB2ZXJ0c2l6ZT0iMTIwMCIgdGV4dGhlaWdodD0iMTIwMCIgYmFzZWxpbmU9IjEwMjAiIHNwYWNpbmc9IjcyMCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ1MzUyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIwIiBwYXJhUHJJRFJlZj0iNiIgc3R5bGVJRFJlZj0iMTYiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNCI+PGhwOnQ+ICAgICAgICAgICAgICAgICAgICAgICAgICAgICAg7IKs7Jqp7J6QICA6ICDqtowgIOyduCAg7JqpICAgKOyduCk8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzODQwIiB2ZXJ0c2l6ZT0iMTQwMCIgdGV4dGhlaWdodD0iMTQwMCIgYmFzZWxpbmU9IjExOTAiIHNwYWNpbmc9Ijg0MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjQ1MzUyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHM6c2VjPg=="], ["Preview/PrvText.txt", "W+uzhOyngCDsoJw07Zi4IOyEnOyLnV0NCuyYgeyImOymnSDssqjrtoDslpHsi50NCjzsgqzsmqnrtoDshJwo67aA7ISc7L2U65OcKT48IOuwqeyCrOyEoO2VmeqzvCgyOTE4KT487KCEIO2RnCDrsogg7Zi4Pjw+DQo87IKs7JqpIOuCtOyaqT48KOydvOuwmCDshozrqqjtkogg6rWs7J6FIOyekeyEseyYiOyLnCkgLSDsoITsgrDsi6TsirXsi6Qg7KCE7IKwIOyGjOuqqO2SiCDqtazsnoUo7Iqk7JyE7LmtIO2XiOu4jCA17Y+s7Yq4IOyZuCA16rG0KSAgKO2WieyCrCDsp4Dstpwg7J6R7ISxIOyYiOyLnCkg7ZWZ6rO8IO2WieyCrCDqsITri7TtmozruYQg7KeA7LacKOuwqeyCrOyEoCDslYjsoIQg67CPIOq3nOygnCDsp4Dsi53tlajslpEg7JuM7YGs7IO1ICkg7J28ICDsi5w6IDIwMjYuMTEuMDYuKOq4iCkgMTM6MDB+MTg6MzAg7J6lICDshow6IOygleydmOq0gCDrjIDqsJXri7kg7LC47ISd7J6QOiDrsKnsgqzshKDtlZnqs7wg6raM7J247JqpIO2VmeqzvOyepSDsmbgg7J6s7ZWZ7IOdIDEwMOuqhSAgKO2VmeqzvCDtmozsnZjruYQg7KeA7LacIOyekeyEsSDsmIjsi5wpIOuwqeyCrOyEoO2VmeqzvCDtlZnqs7wg7J247IKs7JyE7JuQ7ZqMKOuYkOuKlCDqtZDsnKHtmIHsi6DsnITsm5DtmowpIO2ajOydmOu5hCDsp4Dstpwg64W87J2YIOyViOqxtCAgMSkg67mE7KCE7J6E6rWQ7JuQKOyXsOq1rOq1kOyImCwg6rK47J246rWQ7IiYLCDqsJXsgqwpIOyerOyehOyaqSDsnZjqsrAgIDIpIDIwMjftlZnrhYTrj4QgMe2Vmeq4sCDtlZnrtoAg6rWQ6rO866qpIOqwnOyEpCDrhbzsnZg+DQo87JiB7IiY7KadIOyyqOu2gDogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICDsgqzsmqnquIjslaE6ICAgICAgICAgICDsm5AgKCDrp6QpICAgICAgICAgPg0KICAgICAgICAgIA0KICAgICAgICAyMDI264WEICAgICAg7JuUICAgICAg7J28IA0KICAgICAgICAgICAgICAgICAgICAgICAgICAgICAg7IKs7Jqp7J6QICA6ICDqtowgIOyduCAg7JqpICAgKOyduCkNCg=="], ["settings.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aGE6SFdQQXBwbGljYXRpb25TZXR0aW5nIHhtbG5zOmhhPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2FwcCIgeG1sbnM6Y29uZmlnPSJ1cm46b2FzaXM6bmFtZXM6dGM6b3BlbmRvY3VtZW50OnhtbG5zOmNvbmZpZzoxLjAiPjxoYTpDYXJldFBvc2l0aW9uIGxpc3RJRFJlZj0iNyIgcGFyYUlEUmVmPSIxMyIgcG9zPSIyOCIvPjxjb25maWc6Y29uZmlnLWl0ZW0tc2V0IG5hbWU9IlByaW50SW5mbyI+PGNvbmZpZzpjb25maWctaXRlbSBuYW1lPSJQcmludEF1dG9Gb290Tm90ZSIgdHlwZT0iYm9vbGVhbiI+ZmFsc2U8L2NvbmZpZzpjb25maWctaXRlbT48Y29uZmlnOmNvbmZpZy1pdGVtIG5hbWU9IlByaW50QXV0b0hlYWROb3RlIiB0eXBlPSJib29sZWFuIj5mYWxzZTwvY29uZmlnOmNvbmZpZy1pdGVtPjxjb25maWc6Y29uZmlnLWl0ZW0gbmFtZT0iUHJpbnRNZXRob2QiIHR5cGU9InNob3J0Ij4wPC9jb25maWc6Y29uZmlnLWl0ZW0+PGNvbmZpZzpjb25maWctaXRlbSBuYW1lPSJPdmVybGFwU2l6ZSIgdHlwZT0ic2hvcnQiPjA8L2NvbmZpZzpjb25maWctaXRlbT48Y29uZmlnOmNvbmZpZy1pdGVtIG5hbWU9IlByaW50Q3JvcE1hcmsiIHR5cGU9InNob3J0Ij4wPC9jb25maWc6Y29uZmlnLWl0ZW0+PGNvbmZpZzpjb25maWctaXRlbSBuYW1lPSJCaW5kZXJIb2xlVHlwZSIgdHlwZT0ic2hvcnQiPjA8L2NvbmZpZzpjb25maWctaXRlbT48Y29uZmlnOmNvbmZpZy1pdGVtIG5hbWU9Ilpvb21YIiB0eXBlPSJzaG9ydCI+MTAwPC9jb25maWc6Y29uZmlnLWl0ZW0+PGNvbmZpZzpjb25maWctaXRlbSBuYW1lPSJab29tWSIgdHlwZT0ic2hvcnQiPjEwMDwvY29uZmlnOmNvbmZpZy1pdGVtPjwvY29uZmlnOmNvbmZpZy1pdGVtLXNldD48L2hhOkhXUEFwcGxpY2F0aW9uU2V0dGluZz4="], ["Preview/PrvImage.png", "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Eh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCkxAcAkBIfAEBKfAAAKfEBAKTEBwCQEh8AQEp8AAAp8QEApMQHAJASHwBASnwAACnxAQCk/g/K64M3ZBs1VQAAAABJRU5ErkJggg=="], ["META-INF/container.rdf", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48cmRmOlJERiB4bWxuczpyZGY9Imh0dHA6Ly93d3cudzMub3JnLzE5OTkvMDIvMjItcmRmLXN5bnRheC1ucyMiPjxyZGY6RGVzY3JpcHRpb24gcmRmOmFib3V0PSIiPjxuczA6aGFzUGFydCB4bWxuczpuczA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvbWV0YS9wa2cjIiByZGY6cmVzb3VyY2U9IkNvbnRlbnRzL2hlYWRlci54bWwiLz48L3JkZjpEZXNjcmlwdGlvbj48cmRmOkRlc2NyaXB0aW9uIHJkZjphYm91dD0iQ29udGVudHMvaGVhZGVyLnhtbCI+PHJkZjp0eXBlIHJkZjpyZXNvdXJjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyNIZWFkZXJGaWxlIi8+PC9yZGY6RGVzY3JpcHRpb24+PHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IiI+PG5zMDpoYXNQYXJ0IHhtbG5zOm5zMD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyMiIHJkZjpyZXNvdXJjZT0iQ29udGVudHMvc2VjdGlvbjAueG1sIi8+PC9yZGY6RGVzY3JpcHRpb24+PHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IkNvbnRlbnRzL3NlY3Rpb24wLnhtbCI+PHJkZjp0eXBlIHJkZjpyZXNvdXJjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyNTZWN0aW9uRmlsZSIvPjwvcmRmOkRlc2NyaXB0aW9uPjxyZGY6RGVzY3JpcHRpb24gcmRmOmFib3V0PSIiPjxyZGY6dHlwZSByZGY6cmVzb3VyY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvbWV0YS9wa2cjRG9jdW1lbnQiLz48L3JkZjpEZXNjcmlwdGlvbj48L3JkZjpSREY+"], ["Contents/content.hpf", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b3BmOnBhY2thZ2UgeG1sbnM6aGE9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvYXBwIiB4bWxuczpocD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9wYXJhZ3JhcGgiIHhtbG5zOmhwMTA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvcGFyYWdyYXBoIiB4bWxuczpocz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9zZWN0aW9uIiB4bWxuczpoYz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9jb3JlIiB4bWxuczpoaD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9oZWFkIiB4bWxuczpoaHM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvaGlzdG9yeSIgeG1sbnM6aG09Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvbWFzdGVyLXBhZ2UiIHhtbG5zOmhwZj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3Ivc2NoZW1hLzIwMTEvaHBmIiB4bWxuczpkYz0iaHR0cDovL3B1cmwub3JnL2RjL2VsZW1lbnRzLzEuMS8iIHhtbG5zOm9wZj0iaHR0cDovL3d3dy5pZHBmLm9yZy8yMDA3L29wZi8iIHhtbG5zOm9veG1sY2hhcnQ9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvb294bWxjaGFydCIgeG1sbnM6aHdwdW5pdGNoYXI9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiIHhtbG5zOmVwdWI9Imh0dHA6Ly93d3cuaWRwZi5vcmcvMjAwNy9vcHMiIHhtbG5zOmNvbmZpZz0idXJuOm9hc2lzOm5hbWVzOnRjOm9wZW5kb2N1bWVudDp4bWxuczpjb25maWc6MS4wIiB2ZXJzaW9uPSIiIHVuaXF1ZS1pZGVudGlmaWVyPSIiIGlkPSIiPjxvcGY6bWV0YWRhdGE+PG9wZjp0aXRsZT7rs4Tsp4Ag7KCcNO2YuCDshJzsi508L29wZjp0aXRsZT48b3BmOmxhbmd1YWdlPmtvPC9vcGY6bGFuZ3VhZ2U+PG9wZjptZXRhIG5hbWU9ImNyZWF0b3IiIGNvbnRlbnQ9InRleHQiPuyerOustC3rk7HroZ08L29wZjptZXRhPjxvcGY6bWV0YSBuYW1lPSJzdWJqZWN0IiBjb250ZW50PSJ0ZXh0Ii8+PG9wZjptZXRhIG5hbWU9ImRlc2NyaXB0aW9uIiBjb250ZW50PSJ0ZXh0Ii8+PG9wZjptZXRhIG5hbWU9Imxhc3RzYXZlYnkiIGNvbnRlbnQ9InRleHQiPkhFTExPPC9vcGY6bWV0YT48b3BmOm1ldGEgbmFtZT0iQ3JlYXRlZERhdGUiIGNvbnRlbnQ9InRleHQiPjIwMTktMTEtMDdUMDQ6Mzg6NDhaPC9vcGY6bWV0YT48b3BmOm1ldGEgbmFtZT0iTW9kaWZpZWREYXRlIiBjb250ZW50PSJ0ZXh0Ij4yMDI2LTEyLTEyVDAxOjU1OjQ4Wjwvb3BmOm1ldGE+PG9wZjptZXRhIG5hbWU9ImRhdGUiIGNvbnRlbnQ9InRleHQiPjIwMTnrhYQgMTHsm5QgN+ydvCDrqqnsmpTsnbwg7Jik7ZuEIDE6Mzg6NDg8L29wZjptZXRhPjxvcGY6bWV0YSBuYW1lPSJrZXl3b3JkIiBjb250ZW50PSJ0ZXh0Ii8+PC9vcGY6bWV0YWRhdGE+PG9wZjptYW5pZmVzdD48b3BmOml0ZW0gaWQ9ImhlYWRlciIgaHJlZj0iQ29udGVudHMvaGVhZGVyLnhtbCIgbWVkaWEtdHlwZT0iYXBwbGljYXRpb24veG1sIi8+PG9wZjppdGVtIGlkPSJpbWFnZTEiIGhyZWY9IkJpbkRhdGEvaW1hZ2UxLnBuZyIgbWVkaWEtdHlwZT0iaW1hZ2UvcG5nIiBpc0VtYmVkZWQ9IjEiLz48b3BmOml0ZW0gaWQ9InNlY3Rpb24wIiBocmVmPSJDb250ZW50cy9zZWN0aW9uMC54bWwiIG1lZGlhLXR5cGU9ImFwcGxpY2F0aW9uL3htbCIvPjxvcGY6aXRlbSBpZD0ic2V0dGluZ3MiIGhyZWY9InNldHRpbmdzLnhtbCIgbWVkaWEtdHlwZT0iYXBwbGljYXRpb24veG1sIi8+PC9vcGY6bWFuaWZlc3Q+PG9wZjpzcGluZT48b3BmOml0ZW1yZWYgaWRyZWY9ImhlYWRlciIgbGluZWFyPSJ5ZXMiLz48b3BmOml0ZW1yZWYgaWRyZWY9InNlY3Rpb24wIiBsaW5lYXI9InllcyIvPjwvb3BmOnNwaW5lPjwvb3BmOnBhY2thZ2U+"], ["META-INF/container.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b2NmOmNvbnRhaW5lciB4bWxuczpvY2Y9InVybjpvYXNpczpuYW1lczp0YzpvcGVuZG9jdW1lbnQ6eG1sbnM6Y29udGFpbmVyIiB4bWxuczpocGY9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL3NjaGVtYS8yMDExL2hwZiI+PG9jZjpyb290ZmlsZXM+PG9jZjpyb290ZmlsZSBmdWxsLXBhdGg9IkNvbnRlbnRzL2NvbnRlbnQuaHBmIiBtZWRpYS10eXBlPSJhcHBsaWNhdGlvbi9od3BtbC1wYWNrYWdlK3htbCIvPjxvY2Y6cm9vdGZpbGUgZnVsbC1wYXRoPSJQcmV2aWV3L1BydlRleHQudHh0IiBtZWRpYS10eXBlPSJ0ZXh0L3BsYWluIi8+PG9jZjpyb290ZmlsZSBmdWxsLXBhdGg9Ik1FVEEtSU5GL2NvbnRhaW5lci5yZGYiIG1lZGlhLXR5cGU9ImFwcGxpY2F0aW9uL3JkZit4bWwiLz48L29jZjpyb290ZmlsZXM+PC9vY2Y6Y29udGFpbmVyPg=="], ["META-INF/manifest.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b2RmOm1hbmlmZXN0IHhtbG5zOm9kZj0idXJuOm9hc2lzOm5hbWVzOnRjOm9wZW5kb2N1bWVudDp4bWxuczptYW5pZmVzdDoxLjAiLz4="]];
/* ===== 법인카드 정산 도우미 - 추천 엔진 (DOM 없음, node 테스트 가능) ===== */
const CORE = (() => {
  // 예산 = (자금명, 예산세목) 조합. SAP 예산선택 화면에서 읽거나, 없으면 DB의 최근 1년 사용 이력에서 만든다.
  const bkey = (fund, code) => `${fund}|${code}`;
  const isLabCode = code => /^4323/.test(String(code));          // 실험실습비 세목(학부 4323101·대학원 4323201 등)
  const isExpenseCode = code => /^4\d{6}$/.test(String(code));    // 비용 세목만 (13xxxxx 자산·비품은 구매오더 대상)
  function deriveBudgets(db) {
    const dates = db.map(r => r.date || '').filter(Boolean).sort();
    const last = dates[dates.length - 1] || '';
    const cut = last ? `${parseInt(last.slice(0, 4), 10) - 1}${last.slice(4)}` : '';
    const m = new Map();
    db.forEach(r => {
      if (!r.fund || !isExpenseCode(r.code) || (cut && (r.date || '') < cut)) return;
      const k = bkey(r.fund, r.code);
      if (!m.has(k)) m.set(k, { key: k, fund: r.fund, code: String(r.code), name: r.name || '', bal: null, n: 0 });
      m.get(k).n++;
    });
    return [...m.values()].sort((x, y) => y.n - x.n);
  }
  const LIMIT_GENERAL = 550000; // 부가세 포함 55만원 이하 → 일반비용 정산

  // 용도 분류
  const CATS = {
    SUPPLY:  { label: '소모품·재료',      lab: true  },
    BOOK:    { label: '도서',            lab: true  },
    PRINT:   { label: '인쇄·제본',        lab: true  },
    REPAIR:  { label: '수리·유지보수·렌탈', lab: true  },
    MEETING: { label: '회의비(식사·다과)',  lab: false },
    EVENT:   { label: '행사·간담회',       lab: false },
    ETC:     { label: '발송·기념품·기타',   lab: false },
  };

  const FOOD_IND = /한식|중국음식|서양음식|일식|스넥|위탁급식|음료식품|제과|커피|주점|뷔페|음식|레스토랑|치킨|피자|분식|베이커리/;
  const FOOD_NAME = /식당|국밥|치킨|피자|카페|커피|베이커리|제과|도시락|김밥|초밥|짬뽕|고기|한우|삼겹|해물|횟집|키친|테이블|밥|반점|족발|떡/;

  const norm = s => String(s || '')
    .replace(/\(주\)|주식회사|㈜|\(유\)|유한회사/g, '')
    .replace(/^(네이버페이|카카오페이|KCP결제|KCP_|키오스크_KICC_C|이니시스_D|갤럭시아_ARS|인터넷상거래\(회원제\)|에스에스지페이먼츠|카페24)[-_]?/i, '')
    .replace(/[\s()\[\]\-_.,·]/g, '')
    .toLowerCase();

  function bigrams(s) { const a = new Set(); for (let i = 0; i < s.length - 1; i++) a.add(s.slice(i, i + 2)); if (s.length === 1) a.add(s); return a; }
  function sim(a, b) {
    a = norm(a); b = norm(b); if (!a || !b) return 0;
    if (a === b) return 1;
    if (a.includes(b) || b.includes(a)) return 0.85;
    const A = bigrams(a), B = bigrams(b); let n = 0; A.forEach(x => B.has(x) && n++);
    return (2 * n) / (A.size + B.size || 1);
  }

  // 과거 기록 → 용도 분류
  function catOfRecord(r) {
    const t = (r.text || '') + ' ' + (r.who || '');
    const pre = (r.text || '').split('/')[0];
    if (/^28000/.test(r.text || '')) return null; // 구매오더 건
    if (r.code === '4323201') return 'SUPPLY';
    if (pre === '회의비' || /회의|위원회|논의/.test(t) && !/행사|체육|MT|학술제|워크샵/.test(t)) return 'MEETING';
    if (/행사|간담회|체육대회|MT|학술제|워크샵|축제|홈커밍|수여식|설명회|학생활동|다과/.test(t)) return 'EVENT';
    if (pre === '도서비' || /도서|교재|참고서|서적/.test(t)) return 'BOOK';
    if (pre === '인쇄비' || /인쇄|제본|규정집|출판/.test(t)) return 'PRINT';
    if (/수리|렌탈|유지보수|정비|교체|시건|잠금/.test(t)) return 'REPAIR';
    if (/발송|택배|우편|기념품|꽃|현수막|직인|상장/.test(t)) return 'ETC';
    if (r.code === '4323101' || /소모품|사무용품|재료|부품|전산|용지|토너|생수/.test(t)) return 'SUPPLY';
    return 'ETC';
  }

  // 업종/가맹점명 기반 사전 분류
  function priorCat(tx) {
    const ind = tx.industry || '', nm = tx.merchant || '';
    if (FOOD_IND.test(ind) || FOOD_NAME.test(nm)) return (tx.amount > 600000 || tx.people > 15) ? 'EVENT' : 'MEETING';
    if (/서적|도서|문고|예스24|교보|알라딘/.test(ind + nm)) return 'BOOK';
    if (/출판인쇄|인쇄/.test(ind)) return 'PRINT';
    if (/수리|정수기|렌탈|냉열|열쇠|잠금/.test(ind + nm)) return 'REPAIR';
    if (/공공요금|우체국|우정사업본부|화원|꽃|관광여행|콘도|숙박|고속버스/.test(ind + nm)) return 'ETC';
    if (/문구|사무기기|컴퓨터|공구|건축자재|철물|기계/.test(ind)) return 'SUPPLY';
    return null;
  }

  // 유사 과거 건 찾기
  function neighbors(tx, db, k = 8, dept) {
    const nowY = new Date().getFullYear();
    return db.map(r => {
      const s = sim(tx.merchant, r.merchant);
      const ind = tx.industry && r.industry && tx.industry === r.industry ? 1 : 0;
      const y = parseInt((r.date || '2013').slice(0, 4), 10);
      const rec = Math.max(0.25, 1 - (nowY - y) * 0.07); // 최근일수록 가중
      const amt = tx.amount && r.amount > 0 ? 1 - Math.min(1, Math.abs(Math.log(tx.amount / r.amount)) / 3) : 0;
      const dw = dept && r.deptCode ? (String(r.deptCode) === String(dept) ? 1.6 : 0.65) : 1;   // 사용부서 우선
      const score = (s * 3 + ind * 1.2 + amt * 0.4) * rec * dw;
      return { r, score, s };
    }).filter(x => x.score > 0.6 && x.r.text && !/^28000/.test(x.r.text))
      .sort((a, b) => b.score - a.score).slice(0, k);
  }

  function voteCat(tx, nb) {
    const v = {};
    const p = priorCat(tx); if (p) v[p] = (v[p] || 0) + 2.5;
    nb.forEach(n => { const c = catOfRecord(n.r); if (c) v[c] = (v[c] || 0) + n.score; });
    // 식사 업종이면 소모품 계열로는 절대 가지 않음
    if (p === 'MEETING' || p === 'EVENT') { delete v.SUPPLY; delete v.BOOK; delete v.PRINT; delete v.REPAIR; }
    const best = Object.entries(v).sort((a, b) => b[1] - a[1])[0];
    return best ? best[0] : 'SUPPLY';
  }

  // 용도 + 대학원 여부 + 잔액 + 과거 사례 → 예산 (부서 공통 규칙)
  function pickBudget(cat, grad, amount, budgets, nb) {
    const lab = CATS[cat].lab;
    const maxBal = Math.max(1, ...budgets.map(b => b.bal || 0));
    const scored = budgets.map(b => {
      let s = 0; const why = [];
      const labB = isLabCode(b.code), gradB = /대학원/.test(b.fund + b.name);
      if (!lab && labB) return { b, s: -1e9, why: ['실험실습비 세목은 식비·행사·기타 사용 불가'] };
      if (lab && labB) { s += 5; why.push('시행세칙 제5조②: 소모품·도서·인쇄·유지보수 → 실험실습비 세목'); }
      if (grad && gradB) s += 3; else if (grad !== gradB && (labB || gradB)) s -= 3;
      if (cat === 'EVENT' && /실험실습비/.test(b.fund) && !labB) s += 1.5;
      if ((cat === 'MEETING' || cat === 'ETC') && b.bal != null) s += 1.5 * (b.bal / maxBal);
      let v = 0; nb.forEach(n => { if (n.r.fund === b.fund && String(n.r.code) === b.code) v += n.score * (catOfRecord(n.r) === cat ? 1 : 0.3); });
      if (v > 0) { s += Math.min(4, v); why.push('비슷한 과거 정산에서 사용'); }
      s += Math.min(1, (b.n || 0) / 50) * 0.3;
      if (b.bal != null && b.bal < amount) { s -= 50; why.push('잔액 부족'); }
      return { b, s, why };
    }).sort((x, y) => y.s - x.s);
    const best = scored[0];
    if (!best || best.s < -1e8) return { budget: null, why: '', warn: '쓸 수 있는 예산을 찾지 못했어요 (예산선택 화면에서 직접 선택)' };
    let why = best.why.filter(w => w !== '잔액 부족').join(' · ') || (lab ? '소모품류' : '기타경비 세목');
    if (!lab) why = (cat === 'EVENT' ? '행사 경비 → 기타경비 세목' : '회의비·기타 → 기타경비 세목(잔액 많은 쪽 우대)') + (best.why.length ? ' · ' + best.why.join(' · ') : '');
    const warn = best.b.bal != null && best.b.bal < amount ? '추천 예산도 잔액이 부족해요' : '';
    return { budget: best.b, why, warn, ranked: scored.filter(x => x.s > -1e8).map(x => x.b) };
  }

  const REASON_DEFAULT = { SUPPLY: '기타', BOOK: '도서비', PRINT: '인쇄비', REPAIR: '기타', MEETING: '회의비', EVENT: '기타', ETC: '기타' };

  function reasonFor(cat, budget, nb) {
    // 같은 세목의 유사 과거 건에서 가장 많이 쓴 계정사유
    const v = {};
    nb.filter(n => n.r.code === budget.code && catOfRecord(n.r) === cat).forEach(n => {
      const p = (n.r.text || '').split('/')[0]; if (p && p.length < 8) v[p] = (v[p] || 0) + n.score;
    });
    const best = Object.entries(v).sort((a, b) => b[1] - a[1])[0];
    return best ? best[0] : REASON_DEFAULT[cat];
  }

  function userFor(cat, cfg, people) {
    const u = cfg.userName || '○○○';
    const n = parseInt(people, 10);
    if (cat === 'MEETING') return n > 1 ? `${u} 외 ${n - 1}인` : `${u} 외 ○인`;
    if (cat === 'EVENT') return n > 1 ? `${u} 학과장 외 재학생 ${n - 1}명` : `${u} 학과장 외 재학생 ○명`;
    return u;
  }

  function memoTemplates(cat, grad, item, people) {
    const it = item || '○○ 외 ○건';
    const n = parseInt(people, 10) > 1 ? `(${cfgUser()} 외 ${parseInt(people, 10) - 1}인 참석)` : '';
    const g = grad ? '대학원 ' : '학과 ';
    switch (cat) {
      case 'SUPPLY': return [`${g}실험운영실 기타 소모품 구입(${it})`, `${g}전산실습실 전산소모품 구입(${it})`, `${g}실험운영실 사무용품 구입(${it})`];
      case 'BOOK': return [`${g}공용 학습교재 구입(${it})`, `${g}전공 참고서 구입`];
      case 'PRINT': return [`${g}실험실 안전매뉴얼 제본비`, `${g}인쇄물 제작비(${it})`];
      case 'REPAIR': return [`${g}실험운영실 장비 렌탈비`, `${g}실험실 장비 수리비(${it})`];
      case 'MEETING': return [`${g}회의비 지출${n}`, `학과 인사위원회 회의비 지출${n}`, `학과 교육혁신위원회 회의비 지출${n}`];
      case 'EVENT': return [`학과 행사 간담회비 지출(○○ 행사)`, `학과 행사용 다과 구입(${it})`];
      default: return [`학과 실험장비(방사선계측기) 택배 발송비`, `${g}기타경비 지출(${it})`];
    }
  }
  let _cfg = { userName: '' };
  const cfgUser = () => _cfg.userName || '○○○';

  /** 메인: 거래 1건 → 추천 */
  function recommend(tx, db, opt = {}) {
    _cfg = Object.assign({ userName: '' }, opt.cfg || {});
    tx = Object.assign({ people: parseInt(opt.people, 10) || 0 }, tx);
    const dept = opt.deptCode || '';
    const deptRows = dept ? db.filter(r => String(r.deptCode || '') === String(dept)) : [];
    const nb = neighbors(tx, db, 8, dept);
    const cat = opt.cat && CATS[opt.cat] ? opt.cat : voteCat(tx, nb);
    const grad = !!opt.grad;
    const amount = tx.amount || 0;
    const type = amount <= LIMIT_GENERAL
      ? { code: 1, label: '1.일반비용 정산', note: '부가세 포함 55만원 이하' }
      : (CATS[cat].lab
        ? { code: 2, label: '2.구매오더 정산', note: '55만원 초과 소모품·비품 → 정산(구매오더)로 구매오더서 생성 후 구매관리에서 검수/비품등록' }
        : { code: 1, label: '1.일반비용 정산', note: '55만원 초과지만 식비·행사비 등 비용 성격 → 과거에도 일반비용으로 정산' });
    const budgets = (opt.budgets && opt.budgets.length ? opt.budgets : deriveBudgets(deptRows.length >= 5 ? deptRows : db));
    const b = pickBudget(cat, grad, amount, budgets, nb);
    if (!b.budget) b.budget = { key: '', fund: '(직접 선택)', code: '', name: '', bal: null };
    const reason = reasonFor(cat, b.budget, nb);
    const user = userFor(cat, _cfg, opt.people);
    // 적요 후보: 같은 용도의 유사 과거 적요 + 템플릿
    const past = [];
    nb.forEach(n => {
      if (catOfRecord(n.r) !== cat) return;
      const m = (n.r.text || '').split('/').slice(1).join('/').trim();
      if (m && !past.includes(m)) past.push(m);
    });
    const tmpl = memoTemplates(cat, grad, opt.item, opt.people);
    const memos = [...past.slice(0, 4), ...tmpl.filter(t => !past.includes(t))].slice(0, 7);
    const warns = [];
    if (b.warn) warns.push(b.warn);
    if (isLabCode(b.budget.code)) {
      if (/토너/.test((opt.item || '') + tx.merchant)) warns.push('프린터 토너는 실험실습비 사용 불가(시행세칙 제5조②1) → 기타경비로 변경');
      warns.push('실험실습비 집행 시 실험실습용품 관리대장 기재 필요(시행세칙 제6조)');
    }
    if (cat === 'MEETING' && !opt.people) warns.push('회의비: 실사용자에 참석 인원(○○ 외 N인) 입력 필수');
    return { cat, catLabel: CATS[cat].label, grad, type, budget: b.budget, budgetWhy: b.why, budgets, dept, deptRows: deptRows.length, reason, user, memos, memo: memos[0], neighbors: nb.slice(0, 5), warns };
  }

  return { CATS, LIMIT_GENERAL, recommend, catOfRecord, sim, norm, neighbors, deriveBudgets, bkey, isLabCode };
})();


/* ===== 영수증 첨부양식(hwpx) 생성 — 외부 라이브러리 없이 즉시(동기) 생성 ===== */
const RECEIPT = (() => {
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const para = (text, bullet) =>
    `<hp:p id="0" paraPrIDRef="${bullet ? 21 : 20}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">` +
    (text ? `<hp:run charPrIDRef="16"><hp:t>${esc(text)}</hp:t></hp:run>` : `<hp:run charPrIDRef="16"/>`) + `</hp:p>`;

  function defaultContent(cat, memo, info) {
    info = info || {};
    const t = memo || '';
    if (cat === 'EVENT') return [t, `• 일  시: ${info.when || '○○○○.○○.○○.(○) ○○:○○~○○:○○'}`, `• 장  소: ${info.where || '○○○'}`, `• 참석자: ${info.who || '방사선학과 ○○○ 학과장 외 재학생 ○명'}`].join('\n');
    if (cat === 'MEETING') return [t, `• 일  시: ${info.when || '○○○○.○○.○○.(○)'}`, `• 참석자: ${info.who || '○○○ 외 ○인'}`, '• 논의 안건', ' 1) ○○○○', ' 2) ○○○○'].join('\n');
    return `- ${t}`;
  }

  function section(tmpl, d) {
    const lines = String(d.content || '').split(/\r?\n/);
    const content = lines.map(l => {
      const bullet = /^\s*[•·▪*]\s*/.test(l);
      return para(bullet ? l.replace(/^\s*[•·▪*]\s*/, '') : l, bullet);
    }).join('');
    const amt = Number(d.amount || 0).toLocaleString('ko-KR');
    return tmpl
      .replace('{{VOUCHER}}', esc(d.voucher || ''))
      .replace('{{CONTENT}}', content)
      .replace('{{AMOUNT}}', esc(amt))
      .replace('{{SHEETS}}', esc(d.sheets || 1))
      .replace('{{DATE}}', esc(d.date || ''))
      .replace('{{DEPT}}', esc(d.dept || ''))
      .replace('{{USERSP}}', esc(String(d.user || '').split('').join('  ')))
      .replace('{{STAMP}}', d.stamp || '');
  }

  // 업로드한 도장 크기(px)에 맞춘 그림 개체 XML — 표시 높이는 원래 도장(약 1.3cm)과 같게, 오른쪽 끝 위치 유지
  function stampPic(tmpl, w, h, fname) {
    let H = 3780, W = Math.round(H * w / h);
    if (W > 5200) { W = 5200; H = Math.round(W * h / w); }
    const pw = Math.round(w * 75), ph = Math.round(h * 75);
    const right = 39836 + 2880;
    return tmpl
      .replace(/<hp:orgSz width="\d+" height="\d+"\/>/, `<hp:orgSz width="${W}" height="${H}"/>`)
      .replace(/centerX="\d+" centerY="\d+"/, `centerX="${Math.round(W / 2)}" centerY="${Math.round(H / 2)}"`)
      .replace(/<hc:pt1 x="\d+" y="0"\/>/, `<hc:pt1 x="${W}" y="0"/>`)
      .replace(/<hc:pt2 x="\d+" y="\d+"\/>/, `<hc:pt2 x="${W}" y="${H}"/>`)
      .replace(/<hc:pt3 x="0" y="\d+"\/>/, `<hc:pt3 x="0" y="${H}"/>`)
      .replace(/<hp:imgClip left="0" right="\d+" top="0" bottom="\d+"\/>/, `<hp:imgClip left="0" right="${pw}" top="0" bottom="${ph}"/>`)
      .replace(/<hp:imgDim dimwidth="\d+" dimheight="\d+"\/>/, `<hp:imgDim dimwidth="${pw}" dimheight="${ph}"/>`)
      .replace(/<hp:sz width="\d+" widthRelTo="ABSOLUTE" height="\d+"/, `<hp:sz width="${W}" widthRelTo="ABSOLUTE" height="${H}"`)
      .replace(/horzOffset="\d+"/, `horzOffset="${Math.max(30000, right - W)}"`)
      .replace(/원본 그림의 이름: [^\n<]*/, `원본 그림의 이름: ${esc(fname || '도장.png')}`)
      .replace(/원본 그림의 크기: [^<]*/, `원본 그림의 크기: 가로 ${w}pixel, 세로 ${h}pixel`);
  }
  // '2026.12.03' → '2026년  12월  3일'
  function koFromDate(s) {
    const m = /^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})/.exec(String(s || '').trim());
    return m ? `${m[1]}년  ${+m[2]}월  ${+m[3]}일` : '';
  }
  function koDate(dt) {
    dt = dt || new Date();
    return `${dt.getFullYear()}년  ${dt.getMonth() + 1}월  ${dt.getDate()}일`;
  }

  /* --- 최소 ZIP 작성기 (무압축 STORE, UTF-8 파일명) --- */
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u) { let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zipStore(files) {
    const enc = new TextEncoder(), parts = [], central = []; let off = 0;
    const now = new Date();
    const dtime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    const ddate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    for (const f of files) {
      const name = enc.encode(f.name), data = f.data, crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, dtime, true); lh.setUint16(12, ddate, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), name, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, dtime, true); ch.setUint16(14, ddate, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
      ch.setUint16(30, 0, true); ch.setUint16(32, 0, true); ch.setUint16(34, 0, true); ch.setUint16(36, 0, true); ch.setUint32(38, 0, true); ch.setUint32(42, off, true);
      central.push(new Uint8Array(ch.buffer), name);
      off += 30 + name.length + data.length;
    }
    const cdSize = central.reduce((a, b) => a + b.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, off, true);
    const all = [...parts, ...central, new Uint8Array(end.buffer)];
    const out = new Uint8Array(all.reduce((a, b) => a + b.length, 0)); let p = 0;
    for (const a of all) { out.set(a, p); p += a.length; }
    return out;
  }
  const b64 = s => { const bin = atob(s), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; };

  /** entries: [[이름, base64], ...] (mimetype 이 첫 항목) → hwpx 바이트 */
  function buildBytes(entries, tmplXml, d) {
    const enc = new TextEncoder();
    const files = entries.map(([name, data]) => {
      if (name === 'Contents/section0.xml') {
        const stamp = d.stampImg && d.stampPicTmpl ? stampPic(d.stampPicTmpl, d.stampImg.w, d.stampImg.h, d.stampImg.name) : '';
        return { name, data: enc.encode(section(tmplXml, Object.assign({}, d, { stamp }))) };
      }
      if (name === 'Preview/PrvText.txt') return { name, data: enc.encode(`영수증 첨부양식 ${d.voucher || ''}`) };
      if (name === 'BinData/image1.png' && d.stampImg) return { name, data: b64(d.stampImg.b64) };
      return { name, data: b64(data) };
    });
    return zipStore(files);
  }

  return { defaultContent, section, buildBytes, koDate, koFromDate, stampPic, zipStore };
})();


/* ===== 엑셀(.xlsx)·CSV 읽기 — 외부 라이브러리 없이 브라우저 기본 기능만 사용 ===== */
const XLSXLITE = (() => {
  const td = new TextDecoder('utf-8');

  async function inflateRaw(u8) {
    const ds = new DecompressionStream('deflate-raw');
    const buf = await new Response(new Blob([u8]).stream().pipeThrough(ds)).arrayBuffer();
    return new Uint8Array(buf);
  }
  // zip 목차 읽기 → { 이름: async () => Uint8Array }
  function unzipIndex(ab) {
    const u8 = new Uint8Array(ab), dv = new DataView(ab);
    let e = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
    if (e < 0) throw new Error('엑셀(xlsx) 파일이 아니에요. 엑셀에서 "다른 이름으로 저장 → .xlsx"로 저장해 주세요.');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true);
    const out = {};
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      const name = td.decode(u8.subarray(p + 46, p + 46 + nl));
      out[name] = async () => {
        const lnl = dv.getUint16(off + 26, true), lxl = dv.getUint16(off + 28, true);
        const data = u8.subarray(off + 30 + lnl + lxl, off + 30 + lnl + lxl + csize);
        return method === 0 ? data : await inflateRaw(data);
      };
      p += 46 + nl + xl + cl;
    }
    return out;
  }
  const colIdx = ref => { const m = /^([A-Z]+)/.exec(ref || ''); if (!m) return -1; let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const textOf = el => [...el.getElementsByTagName('t')].map(t => t.textContent).join('');

  async function readXlsx(ab) {
    const z = unzipIndex(ab);
    const xml = async name => z[name] ? new DOMParser().parseFromString(td.decode(await z[name]()), 'application/xml') : null;
    const ss = await xml('xl/sharedStrings.xml');
    const shared = ss ? [...ss.getElementsByTagName('si')].map(textOf) : [];
    // 첫 번째 시트 경로
    let sheet = 'xl/worksheets/sheet1.xml';
    const wb = await xml('xl/workbook.xml'), rels = await xml('xl/_rels/workbook.xml.rels');
    if (wb && rels) {
      const s1 = wb.getElementsByTagName('sheet')[0];
      const rid = s1 && (s1.getAttribute('r:id') || s1.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
      const rel = [...rels.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid);
      if (rel) { const t = rel.getAttribute('Target').replace(/^\//, ''); sheet = t.startsWith('xl/') ? t : 'xl/' + t; }
    }
    const sx = await xml(sheet);
    if (!sx) throw new Error('시트를 찾지 못했어요.');
    const rows = [];
    [...sx.getElementsByTagName('row')].forEach(r => {
      const arr = [];
      [...r.getElementsByTagName('c')].forEach(c => {
        const i = colIdx(c.getAttribute('r')), t = c.getAttribute('t');
        const v = c.getElementsByTagName('v')[0];
        let val = '';
        if (t === 's') val = shared[+(v && v.textContent)] || '';
        else if (t === 'inlineStr') val = textOf(c);
        else val = v ? v.textContent : '';
        if (i >= 0) arr[i] = val;
      });
      rows.push(arr);
    });
    return rows;
  }

  function readCsv(text) {
    const rows = []; let row = [], cur = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === ',' || ch === '\t') { row.push(cur); cur = ''; }
      else if (ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; }
      else if (ch !== '\r') cur += ch;
    }
    if (cur || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }

  // 머리글 이름으로 열 찾기 (SAP 법인카드 내역 엑셀 기준 + 비슷한 이름 허용)
  const COLS = {
    date: ['사용일자', '거래일자', '승인일자', '일자'],
    amount: ['결재금액', '총금액', '승인금액', '금액', '사용금액'],
    merchant: ['가맹점명', '가맹점', '사용처'],
    industry: ['업종', '업종구분', '업종명'],
    fund: ['자금명', '자금'],
    code: ['예산세목', 'G/L계정', '비용계정', '계정'],
    name: ['내역', '예산세목명', '세목명'],
    text: ['텍스트', '전표적요', '적요'],
    who: ['사용인원', '실사용자'],
    voucher: ['비용전표번호', '전표번호'],
    deptName: ['부서명', '처리부서명', '사용부서명'],
    deptCode: ['부서', '처리부서', '부서코드'],
  };
  function excelDate(v) {
    const s = String(v || '').trim();
    if (/^\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}/.test(s)) { const [y, m, d] = s.split(/[.\-/]/); return `${y}.${m.padStart(2, '0')}.${d.slice(0, 2).padStart(2, '0')}`; }
    if (/^\d{8}$/.test(s)) return `${s.slice(0, 4)}.${s.slice(4, 6)}.${s.slice(6)}`;
    if (/^\d{5}(\.\d+)?$/.test(s)) { const dt = new Date(Date.UTC(1899, 11, 30) + parseFloat(s) * 86400000); return `${dt.getUTCFullYear()}.${String(dt.getUTCMonth() + 1).padStart(2, '0')}.${String(dt.getUTCDate()).padStart(2, '0')}`; }
    return s;
  }
  function toRecords(table) {
    const hi = table.findIndex(r => r && r.some(x => /가맹점/.test(String(x || ''))));
    if (hi < 0) throw new Error('머리글에서 "가맹점명" 열을 찾지 못했어요.');
    const head = table[hi].map(x => String(x || '').replace(/\s+/g, ''));
    const idx = {}, missing = [];
    for (const k in COLS) { idx[k] = -1; for (const alias of COLS[k]) { const j = head.indexOf(alias); if (j >= 0) { idx[k] = j; break; } } }
    ['merchant', 'amount', 'code', 'text'].forEach(k => { if (idx[k] < 0) missing.push(COLS[k][0]); });
    if (missing.length) throw new Error('필수 열이 없어요: ' + missing.join(', '));
    const get = (r, k) => idx[k] >= 0 ? String(r[idx[k]] == null ? '' : r[idx[k]]).trim() : '';
    const out = [];
    table.slice(hi + 1).forEach(r => {
      if (!r) return;
      const amount = parseInt(get(r, 'amount').replace(/[^\d-]/g, ''), 10) || 0;
      const merchant = get(r, 'merchant');
      if (!merchant || amount <= 0) return;
      let fund = get(r, 'fund'); if (fund === '학과운영') fund = '학과운영지원';
      out.push({ date: excelDate(get(r, 'date')), amount, merchant, industry: get(r, 'industry'), fund, code: get(r, 'code').replace(/\.0$/, ''),
        name: get(r, 'name'), text: get(r, 'text'), who: get(r, 'who'), voucher: get(r, 'voucher').replace(/\.0$/, ''), deptName: get(r, 'deptName'), deptCode: get(r, 'deptCode').replace(/\.0$/, '') });
    });
    // 부서: 가장 많이 나온 '부서명(코드)' / 사용자: 최근 1년 실사용자 맨 앞 이름 중 최다
    const top = arr => { const m = {}; arr.forEach(v => v && (m[v] = (m[v] || 0) + 1)); return Object.entries(m).sort((a, b) => b[1] - a[1])[0]?.[0] || ''; };
    const dept = top(out.map(r => r.deptName ? (r.deptCode ? `${r.deptName}(${r.deptCode})` : r.deptName) : ''));
    const ds = out.map(r => r.date).filter(Boolean).sort(); const last = ds[ds.length - 1] || '';
    let cut = '';
    if (last) { const [y, m] = last.split('.').map(Number); const d = new Date(y, m - 1 - 3, 1); cut = `${d.getFullYear()}.${String(d.getMonth() + 1).padStart(2, '0')}.01`; } // 최근 3개월
    const nameOf = r => ((r.who || '').match(/^\s*([가-힣]{2,4})(?=\s|$|외|\(|,)/) || [])[1];
    const okName = n => n && !/학과장|교수|학생|재학생/.test(n);
    const user = top(out.filter(r => !cut || r.date >= cut).map(nameOf).filter(okName));
    // 부서코드별 부서명·최근 사용자
    const depts = {}, users = {};
    [...new Set(out.map(r => r.deptCode).filter(Boolean))].forEach(code => {
      const rs = out.filter(r => r.deptCode === code);
      depts[code] = top(rs.map(r => r.deptName)) || '';
      const ds2 = rs.map(r => r.date).filter(Boolean).sort(); const l2 = ds2[ds2.length - 1] || '';
      let c2 = ''; if (l2) { const [y, m] = l2.split('.').map(Number); const dd = new Date(y, m - 1 - 3, 1); c2 = `${dd.getFullYear()}.${String(dd.getMonth() + 1).padStart(2, '0')}.01`; }
      users[code] = top(rs.filter(r => !c2 || r.date >= c2).map(nameOf).filter(okName));
    });
    out.forEach(r => { if (!r.deptCode) delete r.deptCode; delete r.deptName; });
    return { rows: out, dept, user, depts, users, columns: Object.fromEntries(Object.entries(idx).map(([k, j]) => [k, j >= 0 ? table[hi][j] : null])) };
  }

  async function readFile(file) {
    const ab = await file.arrayBuffer();
    const u8 = new Uint8Array(ab);
    let table;
    if (u8[0] === 0x50 && u8[1] === 0x4b) table = await readXlsx(ab);
    else if (u8[0] === 0xD0 && u8[1] === 0xCF) throw new Error('예전 .xls 형식이에요. 엑셀에서 .xlsx로 다시 저장해 주세요.');
    else {
      let text = new TextDecoder('utf-8').decode(u8);
      if (text.includes('�')) text = new TextDecoder('euc-kr').decode(u8);
      table = readCsv(text.replace(/^﻿/, ''));
    }
    return toRecords(table);
  }
  return { readFile, readXlsx, readCsv, toRecords };
})();

/* ===== UI (SAP WebDynpro 프레임 안에서 동작) ===== */
(function () {
  'use strict';
  if (window.__CARD_HELPER__) return; window.__CARD_HELPER__ = true;

  const gmGet = (k, d) => { try { return typeof GM_getValue === 'function' ? GM_getValue(k, d) : JSON.parse(localStorage.getItem('cardhelper_' + k)) ?? d; } catch (e) { return d; } };
  const gmSet = (k, v) => { try { typeof GM_setValue === 'function' ? GM_setValue(k, v) : localStorage.setItem('cardhelper_' + k, JSON.stringify(v)); } catch (e) {} };
  const copy = t => { try { if (typeof GM_setClipboard === 'function') GM_setClipboard(t); else navigator.clipboard.writeText(t); } catch (e) {} };
  const won = n => Number(n || 0).toLocaleString('ko-KR');
  const toNum = s => parseInt(String(s || '').replace(/[^\d-]/g, ''), 10) || 0;

  const cfg = Object.assign({ userName: '', dept: '', stamp: false }, gmGet('cfg', {}));
  const learned = gmGet('learned', []);
  /* ---------- 부서별 프로필 (사용자명·도장) — 부서코드 기준 ---------- */
  const profiles = gmGet('profiles', {});           // { '8769': { dept, userName, stamp, stampImg:{b64,w,h,name} } }
  const deptCode = d => (String(d || '').match(/\((\d{3,6})\)\s*$/) || String(d || '').match(/^(\d{3,6})$/) || [])[1] || '';
  const curCode = () => deptCode(cfg.dept) || '_';
  // 지금 다루는 부서 = 선택한 거래의 사용부서(대체부서) → 없으면 기본정보 부서
  const activeCode = () => curCode();
  const deptLabel = code => { const n = (typeof allDepts === 'function' ? allDepts() : {})[code]; return n ? `${n}(${code})` : (code === curCode() ? cfg.dept : code); };
  const prof = (code) => { code = code || activeCode(); return profiles[code] || (profiles[code] = { dept: deptLabel(code) || '', userName: '', stamp: false, stampImg: null }); };
  const saveProfiles = () => gmSet('profiles', profiles);
  // 이전 버전의 단일 설정(사용자·도장)을 현재 부서 프로필로 1회 이전
  function migrateProfiles() {
    if (gmGet('profiles_migrated', false)) return;
    const oldStamp = gmGet('stamp_img', null);
    if (cfg.userName || oldStamp) {
      const p = prof(curCode()); if (!p.userName) p.userName = cfg.userName || ''; if (!p.stampImg && oldStamp) { p.stampImg = oldStamp; p.stamp = cfg.stamp !== false; }
      saveProfiles();
    }
    gmSet('profiles_migrated', true);
  }
  const curCfg = () => Object.assign({}, cfg, { userName: prof().userName || '' });
  // 사용부서 = 기본정보 부서 (못 읽으면 거래의 대체부서)
  const usageCode = tx => deptCode(cfg.dept) || (tx && tx.altDept) || '';
  // 여러 DB 파일: [{ id, file, at, rows, depts:{코드:부서명}, users:{코드:사용자} }]
  let dbs = gmGet('dbs', null);
  if (!dbs) { const old = gmGet('db_import', null); dbs = old && old.rows ? [{ id: 'db1', file: old.file, at: old.at, rows: old.rows, depts: {}, users: {} }] : []; gmSet('dbs', dbs); }
  // 부서별 DB: 각 파일은 owner(부서코드)를 가짐 — 현재 기본정보 부서의 파일만 추천에 사용
  if (dbs.some(d => !d.owner)) { dbs.forEach(d => { if (!d.owner) d.owner = deptCode(cfg.dept) || '_'; }); gmSet('dbs', dbs); }
  const myDbs = () => dbs.filter(d => d.owner === curCode());
  const hasDB = () => myDbs().some(d => d.rows && d.rows.length);
  const baseDB = () => [].concat(...myDbs().map(d => d.rows || []));
  const saveDbs = () => gmSet('dbs', dbs);
  const allUsers = () => Object.assign({}, ...dbs.map(d => d.users || {}));
  // 부서(자금관리센터) 목록 — 기본값 + '검색: 부서' 창에서 자동 수집
  const DEPT_DIR_DEFAULT = { '2805': '치위생학과', '2900': '보건과학대학', '2901': '보건행정학부', '2904': '재활학', '2907': '보건과학부',
    '2911': 'AI보건정보관리학과', '2916': '물리치료학과', '2917': '작업치료학과', '2918': '방사선학과', '2950': '디지털헬스케어학부',
    '7830': '보건과학대학원', '7892': '보건환경대학원(단기)', '8769': '미래방사선안전관리센터' };
  let deptDir = Object.assign({}, DEPT_DIR_DEFAULT, gmGet('dept_dir', {}));
  const allDepts = () => Object.assign({}, ...dbs.map(d => d.depts || {}), deptDir);
  // 설정 탭에서 편집 중인 부서 (기본: 기본정보 부서)
  let editSel = null;
  const editCode = () => editSel || curCode();
  const ownerLabel = code => { const p = profiles[code]; return (p && p.dept) || (allDepts()[code] ? `${allDepts()[code]}(${code})` : (code === '_' ? '부서 미지정' : code)); };
  const DB = () => baseDB().concat(learned.filter(r => (r.owner || curCode()) === curCode()));

  const state = { tx: null, rows: [], cat: '', grad: false, item: '', people: '', budgets: gmGet('budgets', null), rec: null, voucher: '' };

  /* ---------- 화면 읽기 (중첩 표 · 입력칸 셀 · 내부 프레임 모두 대응) ---------- */
  const visible = el => { try { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; } catch (e) { return false; } };
  // 이 창 + 같은 출처의 하위 프레임 문서 전부
  // 실제로 화면에 보이는지 (숨김·투명·화면 밖 제외)
  function shownBox(el) {
    try {
      const r = el.getBoundingClientRect(); if (r.width < 2 || r.height < 2) return false;
      const W = el.ownerDocument.defaultView;
      if (r.right <= 0 || r.bottom <= 0 || r.left >= W.innerWidth || r.top >= W.innerHeight) return false;
      if (el.checkVisibility && !el.checkVisibility({ visibilityProperty: true, opacityProperty: true })) return false;
      const cs = W.getComputedStyle(el); return cs.display !== 'none' && cs.visibility !== 'hidden';
    } catch (e) { return false; }
  }
  function docs() {
    const out = [];
    (function walk(d) {
      if (!d) return; out.push(d);
      d.querySelectorAll('iframe,frame').forEach(f => { try { if (shownBox(f)) walk(f.contentDocument); } catch (e) {} });
    })(document);
    return out;
  }
  const ROWSEL = 'tr,[role="row"]';
  const norm1 = s => String(s || '').replace(/\s+/g, ' ').trim();
  // 행 안의 "보이는 글자 조각"을 순서대로 (입력칸 값, title 포함)
  function leafTexts(row) {
    const out = [];
    row.querySelectorAll('*').forEach(el => {
      if (el.closest && host.contains(el)) return;
      if (el.tagName === 'INPUT' && /^(text|)$/i.test(el.type || '') ) { if (visible(el) && el.value) out.push(norm1(el.value)); return; }
      if (el.tagName === 'SCRIPT' || el.tagName === 'STYLE') return;
      const hasElemChild = [...el.children].some(c => !/^(BR|WBR|IMG)$/.test(c.tagName));
      if (hasElemChild) return;
      let t = norm1(el.textContent);
      if (!t || !visible(el)) return;
      const ti = el.getAttribute('title') || (el.parentElement && el.parentElement.getAttribute('title')) || '';
      if (/\.\.\.$|…$/.test(t) && ti && ti.length > t.length - 3) t = norm1(ti);
      if (out[out.length - 1] !== t) out.push(t);
    });
    return out;
  }
  const RE_CARD = /^\d{4}-?\d{4}-?\d{4}-?\d{4}$/, RE_DATE = /^\d{4}[.\-/]\d{2}[.\-/]\d{2}\.?$/, RE_TIME = /^\d{2}:\d{2}(:\d{2})?$/;
  // 조건을 만족하는 가장 안쪽 행들
  function innermostRows(test) {
    const hits = [];
    docs().forEach(d => d.querySelectorAll(ROWSEL).forEach(r => { if (visible(r) && !host.contains(r)) { const c = leafTexts(r); if (test(c, r)) hits.push({ r, c }); } }));
    return hits.filter(h => !hits.some(o => o !== h && h.r.contains(o.r)));
  }

  /* ---------- SAP 화면 조작 도우미 ---------- */
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  async function waitFor(fn, ms) { const end = Date.now() + (ms || 5000); while (Date.now() < end) { const v = fn(); if (v) return v; await sleep(150); } return null; }
  function realClick(el) {
    const W = el.ownerDocument.defaultView || window;
    try { el.scrollIntoView({ block: 'nearest' }); } catch (e) {}
    const r = el.getBoundingClientRect(), o = { bubbles: true, cancelable: true, view: W, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 };
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup'].forEach(t => el.dispatchEvent(new (W.PointerEvent && t.startsWith('pointer') ? W.PointerEvent : W.MouseEvent)(t, o)));
    if (typeof el.click === 'function') el.click(); else el.dispatchEvent(new W.MouseEvent('click', o));
  }
  // 보이는 글자가 정확히 text 인 요소 → 클릭 가능한 조상
  function findByText(text) {
    const want = text.replace(/\s+/g, '');
    for (const d of docs()) {
      const hit = [...d.querySelectorAll('body *')].find(e => !host.contains(e) && visible(e) &&
        ![...e.children].some(c => (c.textContent || '').replace(/\s+/g, '') === want) && (e.textContent || '').replace(/\s+/g, '') === want);
      if (hit) return hit.closest('button,a,[role=button],[class*="Button"],[class*="btn"],[ct="B"]') || hit;
    }
    return null;
  }
  // 같은 글자를 가진 요소 전부 → 버튼처럼 생긴 것 우선, 같은 조건이면 화면 아래쪽(나중) 것 우선
  const BTN_SEL = 'button,a,[role=button],[class*="Button"],[class*="btn"],[ct="B"],[ct="b"]';
  function findAllByText(text) {
    const want = text.replace(/\s+/g, ''), out = [];
    docs().forEach(d => [...d.querySelectorAll('body *')].forEach(e => {
      if (host.contains(e) || !visible(e)) return;
      if ((e.textContent || '').replace(/\s+/g, '') !== want) return;
      if ([...e.children].some(c => (c.textContent || '').replace(/\s+/g, '') === want)) return;
      const b = e.closest(BTN_SEL);
      out.push({ el: b || e, btn: !!b, order: out.length });
    }));
    return out.sort((a, b) => (b.btn - a.btn) || (b.order - a.order));
  }
  function pressEnter(el) {
    const W = el.ownerDocument.defaultView || window;
    try { el.focus(); } catch (e) {}
    ['keydown', 'keypress', 'keyup'].forEach(t => el.dispatchEvent(new W.KeyboardEvent(t, { bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 })));
  }
  const describe = el => el ? `<${el.tagName.toLowerCase()} class="${(el.className || '').toString().slice(0, 60)}" role="${el.getAttribute('role') || ''}" ct="${el.getAttribute('ct') || ''}" id="${(el.id || '').slice(0, 40)}">` : '';
  // 후보를 차례로 눌러보고 done() 이 참이 될 때까지
  async function clickUntil(text, done, waitMs) {
    let c = findAllByText(text); if (c.some(x => x.btn)) c = c.filter(x => x.btn);
    state.lastFail = { text, candidates: c.map(x => describe(x.el) + (x.btn ? ' [btn]' : '')) };
    for (const x of c) {
      realClick(x.el); if (await waitFor(done, waitMs || 1500)) return true;
      pressEnter(x.el); if (await waitFor(done, 1200)) return true;
      const inner = x.el.querySelector('span,div'); if (inner) { realClick(inner); if (await waitFor(done, 1200)) return true; }
    }
    return false;
  }
  // 눈에 보이는 곳에 글자 t 가 있는지
  function hasText(t) {
    for (const d of docs()) {
      if (!d.body) continue;
      const w = d.createTreeWalker(d.body, NodeFilter.SHOW_TEXT, { acceptNode: n => n.data.includes(t) ? 1 : 3 });
      let n; while ((n = w.nextNode())) { const p = n.parentElement; if (p && !host.contains(p) && shownBox(p)) return true; }
    }
    return false;
  }
  const CB_SEL = 'input[type=checkbox],[role=checkbox],[class*="CheckBox"],[class*="Checkbox"],[class*="checkbox"],[class*="RowSel"],[class*="rowSel"]';
  function rowCheckbox(tr) { return tr.querySelector(CB_SEL); }
  function isRowChecked(tr) {
    if (tr.getAttribute('aria-selected') === 'true') return true;
    const cb = rowCheckbox(tr); if (!cb) return false;
    if (cb.checked || cb.getAttribute('aria-checked') === 'true') return true;
    const cls = (cb.className && cb.className.baseVal !== undefined ? cb.className.baseVal : cb.className) || '';
    return /(^|[^n])Checked|CheckBoxOn|RowSel(?!.*Unsel)|Selected/.test(cls) && !/Unchecked|Unsel|Off\b/i.test(cls);
  }
  const rowKey = r => [r.card, r.date, r.time, r.amount].join('|');
  let busy = false;
  function hideAsk() { const a = root && root.getElementById('ask'); if (a) a.style.display = 'none'; }
  function askClose(r) {
    const a = root.getElementById('ask'); a.style.display = 'block';
    a.innerHTML = `정산(비용) 창이 아직 열려 있어요. <button id="ask_go" class="pri">창 취소하고 이 거래 열기</button> <button id="ask_no">그대로 두기</button><div class="muted">취소하면 그 창에 입력한 내용은 저장되지 않아요(전표는 생성되지 않음).</div>`;
    root.getElementById('ask_no').onclick = hideAsk;
    root.getElementById('ask_go').onclick = async () => {
      hideAsk();
      const ok = await clickUntil('취소', () => !hasText('전표입력사항'), 2000);
      if (!ok) { toast('열린 창의 [취소]를 못 눌렀어요. 직접 닫고 다시 거래를 클릭해주세요.'); return; }
      await sleep(500); busy = false; openSettle(r);
    };
  }
  // 거래 클릭 → SAP 표에서 그 행만 체크 → [정산(비용)] → (55만원 이하면) 1.일반비용 정산
  async function openSettle(r) {
    if (busy) return; busy = true;
    try {
      if (hasText('전표입력사항')) { askClose(r); return; }
      hideAsk();
      const key = rowKey(r);
      // 다른 행 체크 해제
      for (const o of scanRows()) if (rowKey(o) !== key && o.checked) { const cb = rowCheckbox(o.el); if (cb) { realClick(cb); await sleep(700); } }
      let t = scanRows().find(o => rowKey(o) === key);
      if (!t) { toast('SAP 표에서 이 거래 행을 못 찾았어요.'); return; }
      if (!t.checked) {
        const cb = rowCheckbox(t.el);
        if (!cb) { toast('선택 체크박스를 못 찾았어요. SAP 표에서 직접 체크 후 [정산(비용)]을 눌러주세요.'); return; }
        realClick(cb);
        t = await waitFor(() => { const x = scanRows().find(o => rowKey(o) === key); return x && x.checked ? x : null; }, 3000);
        if (!t) { toast('체크가 확인되지 않아요. SAP 표에서 직접 체크해주세요.'); return; }
      }
      await sleep(300);
      const btn = findByText('정산(비용)');
      if (!btn) { toast('[정산(비용)] 버튼을 못 찾았어요.'); return; }
      realClick(btn);
      const dlg = await waitFor(() => findAllByText('1.일반비용 정산').length ? true : null, 5000);
      if (!dlg) { toast('정산유형 선택창이 뜨지 않았어요. 화면을 확인해주세요.'); return; }
      if (state.rec && state.rec.type.code === 1) {
        await sleep(300);
        const ok = await clickUntil('1.일반비용 정산', () => hasText('전표입력사항'), 2500);
        if (ok) { state.lastFail = null; if (cfg.autoApply !== false) { busy = false; await sleep(500); await applyAll(); } else toast('정산(비용) 화면이 열렸어요 → [추천 적용]을 누르세요'); }
        else toast('[1.일반비용 정산]을 자동으로 못 눌렀어요. 직접 눌러주시고, [진단 복사] 내용을 보내주세요.');
      } else toast('55만원 초과 건이라 정산유형(일반비용/구매오더)은 직접 골라주세요');
    } catch (e) { console.error(e); toast('자동 이동 중 오류: ' + e.message); }
    finally { busy = false; }
  }

  function scanRows() {
    const out = [], seen = new Set();
    innermostRows(c => c.some(x => RE_CARD.test(x)) && c.some(x => RE_DATE.test(x)) && c.some(x => RE_TIME.test(x))).forEach(({ r: tr, c }) => {
      const i = c.findIndex(x => RE_CARD.test(x));
      const date = (c.slice(i + 1).find(x => RE_DATE.test(x)) || '').replace(/[-/]/g, '.').replace(/\.$/, '');
      const time = c.slice(i + 1).find(x => RE_TIME.test(x)) || '';
      const ti = c.indexOf(time);
      const amount = toNum(c.slice(ti + 1).find(x => /^[\d,]+$/.test(x) && toNum(x) > 0));
      const bi = c.findIndex((x, k) => k > ti && /^\d{3}-?\d{2}-?\d{5}$/.test(x));
      let merchant = '', industry = '';
      const before = c.slice(ti + 1, bi > 0 ? bi : c.length).filter(x => x && !/^[\d,.\-]+$/.test(x) && !/만원|KRW|^매입|^면세|^과세|^[●○]|^[월화수목금토일]$|다중계정|일시불|할부/.test(x));
      if (bi > 0) { industry = before[before.length - 1] || ''; merchant = before[before.length - 2] || ''; }
      else { merchant = before[0] || ''; industry = before[1] || ''; }
      const approval = (bi > 0 ? c.slice(bi + 1) : []).find(x => /^\d{6,10}$/.test(x)) || '';
      const gi = c.findIndex((x, k) => k > ti && /만원/.test(x));
      const altDept = gi >= 0 && /^\d{3,6}$/.test(c[gi + 1] || '') ? c[gi + 1] : '';
      const key = [c[i], date, time, amount].join('|');
      if (seen.has(key)) return; seen.add(key);
      out.push({ card: c[i].replace(/-/g, ''), altDept, date, time, amount, merchant: merchant.replace(/(\.\.\.|…)$/, ''), industry, approval,
        checked: isRowChecked(tr), el: tr });
    });
    return out;
  }

  // 예산선택 화면의 행: [선택] 자금명 · 예산세목(7자리) · 세목명 · 전체예산 · 집행금액 · 예산잔액
  function scanBudgets() {
    const list = [], rowsByKey = {};
    innermostRows(c => c.some(x => /^\d{7}$/.test(x)) && c.filter(x => /^-?[\d,]+$/.test(x) && x.includes(',')).length >= 2
      && !c.some(x => RE_CARD.test(x) || /^(19|51)\d{8}$/.test(x))).forEach(({ r, c }) => {
      const ci = c.findIndex(x => /^\d{7}$/.test(x));
      const fund = [...c.slice(0, ci)].reverse().find(x => x && !/^[\d,.\-]+$/.test(x) && x !== '선택') || '';
      const name = c.slice(ci + 1).find(x => x && !/^[\d,.\-]+$/.test(x)) || '';
      if (!fund) return;
      const nums = c.slice(ci + 1).filter(x => /^-?[\d,]+$/.test(x) && x.includes(',')).map(toNum);
      const key = CORE.bkey(fund, c[ci]);
      if (rowsByKey[key]) return;
      rowsByKey[key] = r; list.push({ key, fund, code: c[ci], name, bal: nums[nums.length - 1] });
    });
    return { list, rowsByKey };
  }
  function rememberBudgets(list) {
    if (!list || !list.length) return false;
    const before = JSON.stringify(state.budgets); state.budgets = list; gmSet('budgets', list);
    return before !== JSON.stringify(list);
  }

  function scanVouchers() {
    return innermostRows(c => c.some(x => /^(19|51)\d{8}$/.test(x))).map(({ c }) => {
      const t = c.join(' ');
      return { voucher: c.find(x => /^(19|51)\d{8}$/.test(x)), text: t.slice(0, 120), amountHit: !!(state.tx && t.includes(won(state.tx.amount))) };
    });
  }

  // 진단: 화면 구조 요약을 복사
  function diagnose() {
    const ds = docs(); const info = { frame: location.pathname.split('/').slice(0, 6).join('/'), top: window === window.top, sameOriginDocs: ds.length, perDoc: [] };
    ds.forEach(d => {
      const card = [...d.querySelectorAll('*')].filter(e => !e.children.length && /\d{16}|\d{4}-\d{4}-\d{4}-\d{4}/.test(e.textContent || '')).slice(0, 2);
      const inpCard = [...d.querySelectorAll('input')].filter(e => /^\d{16}$/.test(e.value || '')).slice(0, 2);
      const sample = [...card, ...inpCard].map(e => {
        const chain = []; let x = e; for (let k = 0; x && k < 8; k++, x = x.parentElement) chain.push(x.tagName + (x.getAttribute('role') ? '[' + x.getAttribute('role') + ']' : '') + (x.className && typeof x.className === 'string' ? '.' + x.className.split(' ')[0] : ''));
        const row = e.closest(ROWSEL); return { chain: chain.join(' < '), rowLeaf: row ? leafTexts(row).slice(0, 20) : null };
      });
      info.perDoc.push({ trs: d.querySelectorAll('tr').length, roleRows: d.querySelectorAll('[role=row]').length, iframes: d.querySelectorAll('iframe,frame').length, hasText: /정산대상/.test(d.body ? d.body.innerText : ''), sample });
    });
    info.rowsFound = scanRows().length;
    info.lastFail = state.lastFail || null;
    info.genBtn = findAllByText('1.일반비용 정산').map(x => describe(x.el) + (x.btn ? ' [btn]' : '') + ' ' + (x.el.outerHTML || '').slice(0, 300));
    return JSON.stringify(info, null, 1);
  }

  /* ---------- SAP 입력칸 채우기 ---------- */
  function findInputByLabel(label, allowRO) {
    for (const d of docs()) {
      const labs = [...d.querySelectorAll('label, span, td, div')].filter(e =>
        visible(e) && e.children.length <= 1 && (e.textContent || '').replace(/\s+/g, '').replace(/[:：*]/g, '') === label);
      for (const lab of labs) {
        const f = lab.htmlFor || lab.getAttribute('for');
        if (f) { const el = d.getElementById(f); if (el && el.tagName === 'INPUT' && (allowRO || !el.readOnly)) return el; }
        const r = lab.getBoundingClientRect(), cy = r.top + r.height / 2;
        let best = null, bd = 1e9;
        d.querySelectorAll('input:not([type]), input[type=text]').forEach(inp => {
          if (!visible(inp) || (!allowRO && (inp.readOnly || inp.disabled)) || host.contains(inp)) return;
          const q = inp.getBoundingClientRect(); const qy = q.top + q.height / 2;
          if (Math.abs(qy - cy) > 14 || q.left < r.left) return;
          const dd = q.left - r.right; if (dd < bd) { bd = dd; best = inp; }
        });
        if (best) return best;
      }
    }
    return null;
  }
  function fillField(label, value, quiet) {
    const inp = findInputByLabel(label);
    if (!inp) { if (!quiet) { copy(value); toast(`'${label}' 칸을 못 찾아서 복사만 했어요. 붙여넣기(Ctrl+V) 해주세요.`); } return false; }
    inp.focus();
    const W = inp.ownerDocument.defaultView || window;
    const setter = Object.getOwnPropertyDescriptor(W.HTMLInputElement.prototype, 'value').set;
    setter.call(inp, value);
    ['input', 'keyup', 'change'].forEach(ev => inp.dispatchEvent(new Event(ev, { bubbles: true })));
    inp.blur(); inp.dispatchEvent(new Event('blur', { bubbles: true }));
    inp.style.outline = '2px solid #2b7'; setTimeout(() => (inp.style.outline = ''), 2500);
    if (!quiet) toast(`'${label}' 입력 완료 — 화면 값 확인해주세요`);
    return true;
  }

  /* ---------- 기본정보의 부서 읽기 ---------- */
  function readBasicDept() {
    for (const d of docs()) {
      const labs = [...d.querySelectorAll('label, span, td, div')].filter(e => visible(e) && e.children.length <= 2 &&
        (e.textContent || '').replace(/\s+/g, '').replace(/[:：*＊]/g, '') === '부서');
      for (const lab of labs) {
        const r = lab.getBoundingClientRect(), cy = r.top + r.height / 2;
        const ins = [...d.querySelectorAll('input')].filter(i => !host.contains(i) && visible(i) && /^(text|)$/i.test(i.type || '')).map(i => ({ i, q: i.getBoundingClientRect() }))
          .filter(o => Math.abs(o.q.top + o.q.height / 2 - cy) <= 14 && o.q.left >= r.left).sort((a, b) => a.q.left - b.q.left);
        const codeI = ins.find(o => /^\d{3,6}$/.test((o.i.value || '').trim()));
        if (!codeI) continue;
        const nameI = ins.find(o => o.q.left > codeI.q.left && (o.i.value || '').trim() && !/^\d+$/.test(o.i.value.trim()));
        const code = codeI.i.value.trim(), name = nameI ? (nameI.i.value || nameI.i.title || '').trim().replace(/(\.\.\.|…)$/, '') : '';
        return name ? `${name}(${code})` : code;
      }
    }
    return '';
  }
  function syncDept() {
    const v = readBasicDept();
    if (v && v !== cfg.dept) {
      const before = cfg.dept; cfg.dept = v; gmSet('cfg', cfg); if ($('dept')) $('dept').value = v;
      editSel = null;
      const p = prof(curCode()); p.dept = v; saveProfiles();
      // 이전 부서의 선택 거래·추천·예산 목록 비우기
      state.tx = null; state.rec = null; state.budgets = null; gmSet('budgets', null); state.rdateFor = null;
      root.querySelectorAll('.tx.sel').forEach(x => x.classList.remove('sel'));
      $('sum').style.display = 'none'; hideAsk(); $('res').innerHTML = '<span class="muted">거래 탭에서 거래를 선택하세요.</span>';
      fillUserFromDb(); showDbInfo(); showProfile(); renderOnboard(); if (isOpen() && hasDB()) setTimeout(() => doScan(true), 0);
      if (before) toast(`부서 변경: ${v} → 사용자 ${p.userName || '미설정'} · ${p.stampImg ? '도장 있음' : '도장 없음'}`);
    }
    if ($('deptnote')) $('deptnote').textContent = v ? 'SAP 기본정보의 부서를 자동으로 따라요' : '기본정보에서 부서를 못 읽어 저장된 값을 써요';
  }

  /* ---------- '검색: 부서'(자금관리센터) 창에서 부서 목록 자동 수집 ---------- */
  let deptScanT = 0;
  function scanDeptPopup() {
    if (Date.now() - deptScanT < 1500 || !hasText('자금관리센터명')) return; deptScanT = Date.now();
    let added = 0;
    innermostRows(c => c.length >= 2 && /^\d{3,6}$/.test(c[0]) && c[1] && !/^[\d,.\-]+$/.test(c[1]) && !c.some(x => /,/.test(x))).forEach(({ c }) => {
      const code = c[0], name = c[1].replace(/(\.\.\.|…)$/, '').trim();
      if (name && deptDir[code] !== name) { deptDir[code] = name; added++; }
    });
    if (added) {
      const custom = {}; Object.keys(deptDir).forEach(k => { if (DEPT_DIR_DEFAULT[k] !== deptDir[k]) custom[k] = deptDir[k]; });
      gmSet('dept_dir', custom); showDbInfo(); toast(`부서 목록에 ${added}개를 반영했어요`);
    }
  }

  /* ---------- 추천 내용을 정산(비용) 화면에 적용 (전표생성은 누르지 않음) ---------- */
  const readVal = label => { const i = findInputByLabel(label, true); return i ? (i.value || '').trim() : ''; };
  async function openPicker() {
    if (scanBudgets().list.length) return true;
    return !!(await clickUntil('예산선택', () => scanBudgets().list.length, 4000));
  }
  async function selectBudget() {
    if (!(await openPicker())) return { ok: false, msg: '예산선택 창을 못 열었어요' };
    await sleep(300);
    if (rememberBudgets(scanBudgets().list)) run(false);      // 실제 예산 목록·잔액으로 추천 다시 계산
    const key = state.rec && state.rec.budget.key;
    const tr = key && scanBudgets().rowsByKey[key];
    if (!tr) return { ok: false, msg: '추천 예산이 목록에 없어요' };
    const cb = rowCheckbox(tr);
    if (!cb) return { ok: false, msg: '선택 체크박스를 못 찾았어요' };
    if (!isRowChecked(tr)) { realClick(cb); await waitFor(() => { const t = scanBudgets().rowsByKey[key]; return t && isRowChecked(t); }, 3000); }
    await sleep(250);
    const ok = await clickUntil('선택', () => !scanBudgets().rowsByKey[key], 2500);
    return { ok, msg: ok ? '' : '[선택]을 못 눌렀어요' };
  }
  async function selectReason(reason) {
    const inp = findInputByLabel('계정사유', true); if (!inp) return false;
    if (inp.value.trim() === reason) return true;
    const isOpt = x => !!x.el.closest('[role=option],[role=listbox],[class*="ListBox"],[class*="Listbox"],[class*="Item"],[class*="item"],li');
    const before = new Set(findAllByText(reason).map(x => x.el));
    const arrow = inp.parentElement && inp.parentElement.querySelector('[class*="Btn"],[class*="Button"],[class*="Arrow"],[class*="arrow"],img');
    for (const opener of [inp, arrow].filter(Boolean)) {
      realClick(opener);
      const opt = await waitFor(() => { const c = findAllByText(reason).filter(x => !before.has(x.el) || isOpt(x)); c.sort((a, b) => isOpt(b) - isOpt(a)); return c[0]; }, 2000);
      if (opt) { realClick(opt.el); if (await waitFor(() => (inp.value || '').trim() === reason || readVal('계정사유') === reason, 2000)) return true; }
    }
    pressEnter(inp);
    return false;
  }
  function markGenerate() {
    const b = findAllByText('전표생성').filter(x => x.btn)[0];
    if (b) { b.el.style.outline = '3px solid #e67e22'; b.el.style.outlineOffset = '2px'; }
    return !!b;
  }
  async function applyAll() {
    const rec = state.rec; if (!rec) return;
    if (!hasText('전표입력사항')) { toast('정산(비용) 화면이 열려 있지 않아요.'); return; }
    if (busy) return; busy = true;
    const log = [], line = (ok, t) => { log.push(`${ok ? '✅' : '⚠️'} ${t}`); const a = root.getElementById('ask'); a.style.display = 'block'; a.innerHTML = log.join('<br>') + '<div class="muted">진행 중…</div>'; };
    try {
      const memo = root.getElementById('r_memo_edit') ? root.getElementById('r_memo_edit').value : rec.memo;
      const user = root.getElementById('r_user') ? root.getElementById('r_user').value : rec.user;
      const sb = await selectBudget(); await sleep(600);
      const r2 = state.rec;                                   // 실제 예산 목록으로 다시 계산된 추천
      const acct = readVal('비용계정');
      line(sb.ok && (!acct || acct.includes(r2.budget.code)), `예산: ${r2.budget.fund} ${r2.budget.code}${acct ? ' (비용계정 ' + acct + ')' : ''}${sb.ok ? '' : ' — ' + sb.msg + ', 직접 선택'}`);
      const okR = await selectReason(r2.reason); await sleep(300);
      line(okR, `계정사유: ${r2.reason}${okR ? '' : ' — 드롭다운에서 직접 선택'}`);
      const okU = fillField('실사용자', user, true); await sleep(300);
      line(okU, `실사용자: ${user}`);
      const okM = fillField('전표적요', memo, true); await sleep(300);
      line(okM, `전표적요: ${memo}`);
      const g = markGenerate();
      const a = root.getElementById('ask');
      const okN = log.filter(l => l.startsWith('✅')).length;
      a.innerHTML = `<div style="display:flex;align-items:center;gap:6px"><b>${okN === log.length ? '✅' : '⚠️'} ${okN}/${log.length}개 자동 입력</b><span class="muted" style="flex:1">→ 확인 후 <b>[전표생성]</b>을 직접 눌러주세요${g ? ' (주황 테두리)' : ''}</span>
        <button id="ask_re" class="ghost" style="height:24px;padding:0 7px">다시 적용</button><button id="ask_x" class="ghost" style="height:24px;padding:0 7px">✕</button></div>
        <details${okN === log.length ? '' : ' open'}><summary>입력 내역</summary><div style="margin-top:4px;line-height:1.7">${log.join('<br>')}</div></details><div id="ask_v" class="muted"></div>`;
      root.getElementById('ask_x').onclick = hideAsk;
      root.getElementById('ask_re').onclick = () => applyAll();
      startAwait();
      setMini(`${okN === log.length ? '✅' : '⚠️'} ${okN}/${log.length} 입력 · 전표생성 대기`);
      root.getElementById('ask_v').textContent = '⏳ 전표생성 후 전표번호를 자동으로 확인합니다…';
    } catch (e) { console.error(e); toast('적용 중 오류: ' + e.message); }
    finally { busy = false; }
  }

  /* ---------- 전표생성 후 전표번호 자동 확인 ---------- */
  const VRE = /(?:^|\D)((?:19|51)\d{8})(?!\d)/g;
  function visibleVouchers() {
    const out = [];
    for (const d of docs()) {
      if (!d.body) continue;
      const w = d.createTreeWalker(d.body, NodeFilter.SHOW_TEXT, { acceptNode: n => /(?:19|51)\d{8}/.test(n.data) ? 1 : 3 });
      let n; while ((n = w.nextNode())) {
        const p = n.parentElement; if (!p || host.contains(p) || !shownBox(p)) continue;
        const ctx = ((p.closest('div,td,table') || p).textContent || '').slice(0, 300);
        let m; VRE.lastIndex = 0; while ((m = VRE.exec(n.data))) out.push({ v: m[1], hint: /전표|생성|저장/.test(ctx) });
      }
    }
    return out;
  }
  let baseline = new Set(), awaitT = null;
  function gotVoucher(v, how) {
    stopAwait(); baseline.add(v);
    $('vno').value = v; showTab('rcpt');
    const av = root.getElementById('ask_v'); if (av) av.innerHTML = `✅ 전표번호 <b>${v}</b> 자동 확인 (${how}) → 영수증 탭`;
    toast(`전표번호 ${v} 자동 확인 → [영수증 첨부양식 만들기]를 누르세요`);
    setMini(`✅ 전표 ${v} · 영수증 만들기 대기`);
  }
  function startAwait() {
    baseline = new Set(visibleVouchers().map(x => x.v));
    $('vno').value = '';
    stopAwait(); const until = Date.now() + 10 * 60 * 1000;
    awaitT = setInterval(() => {
      if (Date.now() > until) return stopAwait();
      const fresh = visibleVouchers().filter(x => !baseline.has(x.v));
      if (fresh.length) { fresh.sort((a, b) => b.hint - a.hint); gotVoucher(fresh[0].v, '화면'); }
    }, 700);
  }
  function stopAwait() { if (awaitT) clearInterval(awaitT); awaitT = null; }
  // 브라우저 기본 알림창(alert/confirm)으로 전표번호가 뜨는 경우 가로채기 — 모든 내부 프레임에 설치
  function hookWin(W) {
    if (!W) return;
    ['alert', 'confirm'].forEach(fn => {
      try {
        const orig = W[fn]; if (!orig || orig.__cardHooked) return;
        const wrapped = function (msg) {
          try { const m = String(msg || '').match(/(?:19|51)\d{8}/); if (m) setTimeout(() => gotVoucher(m[0], '알림창'), 0); } catch (e) {}
          return orig.apply(this, arguments);
        };
        wrapped.__cardHooked = true; W[fn] = wrapped;
      } catch (e) {}
    });
  }
  function hookAll() {
    hookWin((typeof unsafeWindow !== 'undefined' && unsafeWindow) || window);
    docs().forEach(d => { if (d !== document) hookWin(d.defaultView); });
  }
  hookAll(); setInterval(hookAll, 1500);

  /* ---------- 패널 ---------- */
  const host = document.createElement('div');
  host.style.cssText = 'position:fixed;right:12px;bottom:12px;z-index:2147483646;';
  const root = host.attachShadow({ mode: 'open' });
  const ICON_MIN = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><path d="M5 12h14"/></svg>';
  const ICON_MAX = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linejoin="round"><rect x="5" y="5" width="14" height="14" rx="2"/></svg>';
  const EMOJI = (px) => `<span style="font-family:'Segoe UI Emoji','Apple Color Emoji','Noto Color Emoji',sans-serif;font-size:${px}px;line-height:1;display:inline-block">💳</span>`;
  const ICON_CARD = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:-3px"><rect x="2.5" y="5" width="19" height="14" rx="2.5"/><path d="M2.5 10h19"/><path d="M6.5 15h4"/></svg>';
  root.innerHTML = `<style>
    :host{all:initial}
    *{box-sizing:border-box;font-family:Pretendard,'Apple SD Gothic Neo','Malgun Gothic',sans-serif;font-size:12.5px;letter-spacing:-.1px}
    #p{--c:#003876;--c2:#1e5fb8;--ink:#1d2735;--mut:#6b7789;--line:#e4e9f0;--soft:#f4f7fb;--ok:#1f8a5b;--warn:#c2410c;
       display:none;width:470px;max-height:86vh;flex-direction:column;background:#fff;border-radius:14px;overflow:hidden;color:var(--ink);
       box-shadow:0 18px 48px rgba(10,30,60,.22),0 2px 8px rgba(10,30,60,.10);border:1px solid rgba(0,56,118,.12);
       opacity:0;transform:translateY(-6px);transition:opacity .16s ease,transform .16s ease}
    #p.open{display:flex} #p.show{opacity:1;transform:none}
    .hdr{background:linear-gradient(135deg,#0a4aa0 0%,#003876 100%);color:#fff;padding:12px 14px 0}
    .hrow{display:flex;align-items:center;gap:8px}
    .logo{width:30px;height:30px;border-radius:9px;background:#fff;display:flex;align-items:center;justify-content:center;box-shadow:0 2px 6px rgba(0,0,0,.18);flex:none}
    .ttl{font-size:14px;font-weight:700;letter-spacing:-.3px}
    .sub{font-size:11px;opacity:.82;margin-top:1px}
    .hrow{cursor:grab;user-select:none;touch-action:none}
    .hrow.drag{cursor:grabbing}
    .hbtns{margin-left:auto;display:flex;gap:4px;flex:none}
    .x{background:rgba(255,255,255,.12);border:0;color:#fff;width:26px;height:26px;border-radius:8px;cursor:pointer;font-size:15px;line-height:1;display:inline-flex;align-items:center;justify-content:center;padding:0}
    #p.min{width:300px}
    #p.min .tabs,#p.min .body{display:none}
    #p.min .hdr{padding-bottom:10px}
    .mini{display:none;font-size:11px;margin-top:3px;background:rgba(255,255,255,.14);border-radius:6px;padding:2px 7px;width:max-content;max-width:190px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    #p.min .mini:not(:empty){display:block}
    #p.min .sub{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:190px}
    .x:hover{background:rgba(255,255,255,.24)}
    .tabs{display:flex;gap:2px;margin-top:12px}
    .tab{flex:1;text-align:center;padding:8px 0 9px;cursor:pointer;color:rgba(255,255,255,.72);font-weight:600;border-radius:9px 9px 0 0;transition:.12s}
    .tab:hover{color:#fff;background:rgba(255,255,255,.08)}
    .tab.on{background:#fff;color:var(--c)}
    .tab.dis{opacity:.4;pointer-events:none}
    .body{padding:12px 14px 14px;overflow:auto}
    .pane{display:none} .pane.on{display:block}
    h3{margin:14px 0 6px;font-size:11.5px;color:var(--mut);font-weight:700;letter-spacing:.2px}
    h3:first-child{margin-top:2px}
    .row{display:flex;gap:6px;align-items:center;margin:5px 0}
    .row>label{width:66px;color:var(--mut);flex:none;font-size:12px}
    input,select,textarea{border:1px solid var(--line);border-radius:8px;padding:0 9px;height:30px;flex:1;min-width:0;color:var(--ink);background:#fff;outline:none;transition:border-color .12s,box-shadow .12s}
    input[type=checkbox]{height:auto;flex:none;accent-color:var(--c)}
    input[type=file]{padding:5px 8px;height:auto;background:var(--soft)}
    textarea{width:100%;height:100px;padding:8px 9px;resize:vertical;line-height:1.55}
    input:focus,select:focus,textarea:focus{border-color:var(--c2);box-shadow:0 0 0 3px rgba(30,95,184,.14)}
    button{height:30px;padding:0 11px;border-radius:8px;border:1px solid var(--line);background:#fff;color:var(--ink);cursor:pointer;font-weight:600;white-space:nowrap;transition:.12s}
    button:hover{background:var(--soft);border-color:#cfd8e4}
    button.pri{background:var(--c);border-color:var(--c);color:#fff}
    button.pri:hover{background:var(--c2);border-color:var(--c2)}
    button.ghost{border-color:transparent;color:var(--mut);background:transparent}
    button.ghost:hover{background:var(--soft);color:var(--ink)}
    .chips{display:flex;flex-wrap:wrap;gap:5px;margin:2px 0 6px}
    .chip{padding:4px 10px;border-radius:999px;border:1px solid var(--line);background:#fff;cursor:pointer;color:#3a4657;transition:.12s}
    .chip:hover{border-color:#b8c6d8}
    .chip.on{background:var(--c);color:#fff;border-color:var(--c)}
    .card{background:var(--soft);border:1px solid var(--line);border-radius:10px;padding:10px 11px;margin:6px 0}
    .box{background:var(--soft);border:1px solid var(--line);border-radius:10px;padding:9px 10px;margin:4px 0}
    .big{font-size:13.5px;font-weight:700;color:var(--c)}
    .warn{color:var(--warn);margin:3px 0}
    .muted{color:var(--mut);font-size:11.5px;line-height:1.5}
    .sum{display:none;background:#eef4fc;border:1px solid #d7e4f5;border-radius:10px;padding:8px 10px;margin-bottom:8px;line-height:1.45}
    .sum b{color:var(--c)}
    .steps{background:#fff8eb;border:1px solid #f3dfb4;border-radius:10px;padding:9px 11px;margin:0 0 8px;line-height:1.7}
    .kv{display:grid;grid-template-columns:64px 1fr;gap:6px 10px;align-items:center;background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 12px}
    .kv>span:nth-child(odd){color:var(--mut);font-size:12px}
    .stabs{display:flex;gap:5px;margin-top:10px}
    .stab{padding:3px 10px;border-radius:999px;cursor:pointer;background:var(--soft);color:#3a4657;border:1px solid var(--line)}
    .stab.on{background:#3d5f8c;color:#fff;border-color:#3d5f8c}
    .spane{display:none;margin-top:6px} .spane.on{display:block}
    table{border-collapse:collapse;width:100%}
    td,th{border-bottom:1px solid var(--line);padding:4px 4px;text-align:left;vertical-align:top;font-size:11.5px}
    .list{border:1px solid var(--line);border-radius:10px;overflow:hidden}
    .tx{display:flex;align-items:center;gap:10px;padding:9px 11px;cursor:pointer;border-bottom:1px solid var(--line);transition:background .1s}
    .tx:last-child{border-bottom:0}
    .tx:hover{background:#f6f9fd} .tx.sel{background:#eaf2fd;box-shadow:inset 3px 0 0 var(--c)}
    .tx .m{font-weight:700;color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .tx .d{color:var(--mut);font-size:11.5px;margin-top:1px}
    .tx .a{margin-left:auto;font-weight:700;font-variant-numeric:tabular-nums;white-space:nowrap}
    .badge{display:inline-block;padding:1px 6px;border-radius:999px;font-size:10.5px;font-weight:700;background:#fde8dc;color:var(--warn);margin-left:5px}
    .empty{text-align:center;padding:22px 12px;color:var(--mut)}
    .onb{text-align:center;padding:20px 14px 16px;border:1.5px dashed #c9d6e8;border-radius:12px;background:linear-gradient(180deg,#f8fbff,#f2f6fc)}
    .onb .ic{width:44px;height:44px;border-radius:12px;background:var(--c);color:#fff;display:inline-flex;align-items:center;justify-content:center;margin-bottom:8px}
    .onb b{display:block;font-size:14px;color:var(--ink);margin-bottom:4px}
    .onb .drop{margin-top:12px}
    .onb label.btn{display:inline-flex;align-items:center;gap:6px;height:34px;padding:0 16px;border-radius:9px;background:var(--c);color:#fff;font-weight:700;cursor:pointer}
    .onb label.btn:hover{background:var(--c2)}
    .onb input[type=file]{display:none}
    .cols{display:flex;flex-wrap:wrap;gap:4px;justify-content:center;margin-top:10px}
    .cols span{background:#fff;border:1px solid var(--line);border-radius:6px;padding:1px 6px;font-size:11px;color:#3a4657}
    .cols span.req{border-color:#b9cbe6;color:var(--c);font-weight:700}
    details summary{cursor:pointer;color:var(--mut);margin-top:8px;font-size:12px}
    a{color:var(--c2);font-weight:700}
    #fab{position:fixed;right:18px;bottom:18px;display:inline-flex;align-items:center;gap:7px;background:#fff;color:#0b2e5c;border:1px solid #c9d6e8;border-radius:999px;padding:0 14px 0 11px;height:40px;cursor:grab;
      box-shadow:0 8px 22px rgba(10,40,80,.22),0 1px 3px rgba(10,40,80,.12);font-weight:700;font-size:13px;user-select:none;touch-action:none;transition:box-shadow .15s,transform .15s,border-color .15s}
    #fab:hover{border-color:#7aa7e6;box-shadow:0 10px 26px rgba(10,40,80,.28),0 1px 3px rgba(10,40,80,.12);transform:translateY(-1px)}
    #fab.drag{cursor:grabbing;transform:scale(1.03);box-shadow:0 14px 32px rgba(10,40,80,.32)}
    #fab.on{border-color:#1e5fb8;box-shadow:0 0 0 3px rgba(30,95,184,.15),0 8px 22px rgba(10,40,80,.22)}
    #fab .bd{display:none;min-width:18px;height:18px;padding:0 5px;border-radius:999px;background:#f59e0b;color:#fff;font-size:11px;font-weight:800;line-height:18px;text-align:center}
    #toast{position:fixed;left:50%;transform:translateX(-50%);bottom:22px;background:rgba(22,30,42,.94);color:#fff;padding:9px 13px;border-radius:10px;display:none;max-width:360px;box-shadow:0 8px 24px rgba(0,0,0,.25);line-height:1.45}
  </style>
  <div id="p">
    <div class="hdr">
      <div class="hrow">
        <div class="logo">${EMOJI(18)}</div>
        <div style="min-width:0"><div class="ttl" id="ttl" title="끌어서 이동 · 더블클릭하면 버튼 옆으로">법인카드 정산 도우미</div><div class="sub" id="hdrsub"></div><div class="mini" id="ministat"></div></div>
        <div class="hbtns"><button class="x" id="minbtn" title="최소화">${ICON_MIN}</button><button class="x" id="close" title="닫기">×</button></div>
      </div>
      <div class="tabs"><span class="tab on" data-t="tx">거래</span><span class="tab" data-t="rec">추천</span><span class="tab" data-t="rcpt">영수증</span><span class="tab" data-t="set">설정</span></div>
    </div>
    <div class="body">
      <div class="sum" id="sum"></div>
      <div class="steps" id="ask" style="display:none"></div>
      <div class="pane on" id="pane_tx">
        <div id="onboard"></div>
        <div id="txwrap">
          <div class="row" style="margin-top:0"><button id="scan" class="pri">↻ 화면에서 읽기</button><span class="muted" style="flex:1">거래를 누르면 정산(비용) 화면이 열리고 추천이 적용돼요</span><button id="diag" class="ghost" title="읽기가 안 될 때 화면 구조를 복사">진단</button></div>
          <div class="list" id="txs"></div>
          <details><summary>직접 입력</summary>
            <div class="row"><label>가맹점명</label><input id="m"><label style="width:30px">업종</label><input id="ind" style="flex:.6"></div>
            <div class="row"><label>총금액</label><input id="amt" placeholder="부가세 포함"><label style="width:30px">일자</label><input id="dt" style="flex:.6" placeholder="2026.12.03"></div>
            <div class="row"><label></label><button id="manualgo">이 값으로 추천</button></div>
          </details>
        </div>
      </div>
      <div class="pane" id="pane_rec">
        <h3>용도</h3>
        <div class="chips" id="cats"></div>
        <div class="row"><label>품목/내용</label><input id="item" placeholder="예: 멀티탭 4구 외 7건 / 학과 인사위원회"></div>
        <div class="row"><label>참석 인원</label><input id="ppl" placeholder="회의·행사 총 인원" style="flex:.55"><label style="width:auto;display:flex;align-items:center;gap:5px;color:var(--ink)"><input type="checkbox" id="grad"> 대학원</label></div>
        <h3>추천 결과</h3>
        <div id="res" class="muted">거래 탭에서 거래를 선택하세요.</div>
        <div class="row" style="margin-top:10px"><button class="pri" id="applybtn" style="flex:1">추천 내용을 정산(비용) 화면에 적용</button></div>
        <div class="muted" style="text-align:center">전표생성 버튼은 확인 후 직접 눌러주세요</div>
      </div>
      <div class="pane" id="pane_rcpt">
        <div class="steps">① SAP에서 <b>[전표생성]</b> 직접 클릭 → 전표번호 <b>자동 입력</b><br>② 자동으로 안 들어오면 <b>[찾기]</b><br>③ 사용내용 확인 → <b>영수증 만들기</b></div>
        <div class="row"><label>전표번호</label><input id="vno" placeholder="19xxxxxxxx"><button id="vscan">찾기</button></div>
        <div id="vlist"></div>
        <h3>사용내용 <span style="font-weight:400">(• 로 시작하면 글머리표 줄)</span></h3>
        <textarea id="content"></textarea>
        <div class="row"><label>사용금액</label><input id="ramt"><label style="width:30px">매수</label><input id="sheets" value="1" style="flex:.3"></div>
        <div class="row"><label>작성일</label><input id="rdate"><span class="muted" style="flex:none">거래일자 기준</span></div>
        <div class="row" style="margin-top:10px"><button class="pri" id="mk" style="flex:1">영수증 첨부양식 만들기 (hwpx)</button><button id="save" title="이 정산을 DB에 추가해 다음 추천에 반영">DB에 기록</button></div>
        <div id="mkres" style="margin-top:6px"></div>
      </div>
      <div class="pane" id="pane_set">
        <h3>부서</h3>
        <div class="row"><label>편집할 부서</label><select id="editdept"></select></div>
        <div class="muted" id="editnote" style="margin:-1px 0 4px 72px"></div>
        <h3>정산 DB</h3>
        <div id="dbinfo" class="card"></div>
        <div class="row"><input type="file" id="dbfile" accept=".xlsx,.csv,.txt" multiple></div>
        <div class="muted">올린 파일은 <b>위에서 고른 부서</b>의 DB로 저장돼요 (여러 파일이면 합쳐서 사용, 같은 파일명은 교체)</div>
        <div class="row"><button id="dbdel">이 부서 DB 삭제</button><button id="lclear">학습 기록 지우기</button></div>
        <h3>부서별 사용자·도장 (영수증 양식)</h3>
        <div id="profhdr" style="margin:2px 0 6px"></div>
        <div class="row"><label>부서(코드)</label><input id="dept" readonly style="background:var(--soft)" placeholder="기본정보 부서를 자동으로 읽어요"></div>
        <div class="muted" id="deptnote" style="margin:-2px 0 4px 72px"></div>
        <div class="row"><label>사용자명</label><input id="uname" placeholder="영수증 '사용자' 칸"></div>
        <div class="row" style="align-items:flex-start"><label>도장</label>
          <div style="flex:1">
            <div style="display:flex;gap:10px;align-items:center">
              <div id="stampprev" style="width:58px;height:58px;border:1px dashed #c9d6e8;border-radius:10px;display:flex;align-items:center;justify-content:center;background:repeating-conic-gradient(#f3f5f8 0% 25%,#fff 0% 50%) 50%/12px 12px;color:var(--mut);font-size:11px;flex:none">없음</div>
              <div style="flex:1;min-width:0">
                <input type="file" id="stampfile" accept="image/png,image/jpeg,image/gif,image/bmp,image/webp">
                <div style="display:flex;gap:10px;margin-top:5px;flex-wrap:wrap">
                  <label style="display:flex;align-items:center;gap:5px;color:var(--ink)"><input type="checkbox" id="stampclear" checked> 흰 배경 투명하게</label>
                  <label style="display:flex;align-items:center;gap:5px;color:var(--ink)"><input type="checkbox" id="stamp"> 영수증에 도장 넣기</label>
                  <button id="stampdel" class="ghost" style="height:22px;padding:0 6px">삭제</button>
                </div>
              </div>
            </div>
            <div class="muted" style="margin-top:3px">PNG 권장 · 영수증의 '(인)' 옆, 원래 도장 크기(약 1.3cm)로 들어가요</div>
          </div></div>
        <div class="row"><button id="cfgsave" class="pri">이 부서 사용자·도장 저장</button></div>
        <h3>저장된 부서</h3>
        <div class="list" id="proflist"></div>
        <div class="muted" style="margin-top:4px">기본정보의 부서가 바뀌면 그 부서의 DB·사용자·도장으로 자동 전환돼요.</div>
        <h3>자동화</h3>
        <div class="row"><label style="width:auto;display:flex;align-items:center;gap:6px;color:var(--ink)"><input type="checkbox" id="autoopen"> 거래 클릭 시 SAP 정산(비용) 화면 자동으로 열기</label></div>
        <div class="row"><label style="width:auto;display:flex;align-items:center;gap:6px;color:var(--ink)"><input type="checkbox" id="autoapply"> 화면이 열리면 추천 내용 자동 적용 (전표생성은 항상 직접)</label></div>
        <div class="muted" id="lcount"></div>
      </div>
    </div>
  </div>
  <button id="fab" title="끌어서 이동 · 눌러서 열기">${EMOJI(18)}<span>정산도우미</span><span class="bd" id="fabbd"></span></button>
  <div id="toast"></div>`;
  const $ = s => root.getElementById(s);
  let toastT;
  function toast(msg) { const t = $('toast'); t.textContent = msg; t.style.display = 'block'; clearTimeout(toastT); toastT = setTimeout(() => (t.style.display = 'none'), 3500); }

  function showTab(t) {
    root.querySelectorAll('.tab').forEach(x => x.classList.toggle('on', x.dataset.t === t));
    root.querySelectorAll('.pane').forEach(x => x.classList.toggle('on', x.id === 'pane_' + t));
  }
  root.querySelector('.tabs').onclick = e => { const t = e.target.dataset && e.target.dataset.t; if (t && !e.target.classList.contains('dis')) showTab(t); };

  const ICON_UP = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4"/><path d="m6 10 6-6 6 6"/><path d="M4 20h16"/></svg>';
  $('dept').value = cfg.dept || '';
  function showDbInfo() {
    const n = baseDB().length, esc1 = t => String(t || '').replace(/</g, '&lt;');
    const owners = [...new Set([curCode(), ...Object.keys(deptDir), ...Object.keys(profiles), ...dbs.map(d => d.owner), ...Object.keys(allDepts())])]
      .filter(k => k && (k !== '_' || dbs.some(d => d.owner === k))).sort((x, y) => (x === curCode() ? -1 : y === curCode() ? 1 : x.localeCompare(y)));
    const sel = d => `<select data-dbown="${d.id}" style="height:24px;flex:none;width:auto;max-width:170px;font-size:11.5px">${owners.map(k => `<option value="${k}"${k === d.owner ? ' selected' : ''}>${esc1(ownerLabel(k))}</option>`).join('')}</select>`;
    const row = d => { const ds = (d.rows || []).map(r => r.date).filter(Boolean).sort();
      return `<div style="display:flex;align-items:center;gap:8px;padding:6px 8px;border-bottom:1px solid var(--line)"><span>📗</span>
        <div style="flex:1;min-width:0"><div style="font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc1(d.file)}</div>
        <div class="muted">${(d.rows || []).length.toLocaleString()}건 · ${ds[0] || ''} ~ ${ds[ds.length - 1] || ''}</div></div>
        ${sel(d)}<button class="ghost" data-dbdel="${d.id}" style="height:24px;padding:0 7px">삭제</button></div>`; };
    const ed = editCode(), mine = dbs.filter(d => d.owner === ed), others = dbs.filter(d => d.owner !== ed);
    const nEd = mine.reduce((a, d) => a + (d.rows || []).length, 0);
    $('dbinfo').innerHTML = `<div style="display:flex;justify-content:space-between;align-items:baseline"><b>${esc1(ownerLabel(ed))} DB ${nEd.toLocaleString()}건</b><span class="muted">${mine.length}개 파일 · 학습 ${learned.filter(r => (r.owner || curCode()) === ed).length}건</span></div>`
      + (mine.length ? `<div class="list" style="margin-top:6px;background:#fff">${mine.map(row).join('')}</div>` : `<div class="muted" style="margin-top:4px">이 부서 DB가 아직 없어요. 아래에서 올려주세요.</div>`)
      + (others.length ? `<details style="margin-top:6px"><summary>다른 부서 DB ${others.length}개 (${[...new Set(others.map(d => d.owner))].map(k => esc1(ownerLabel(k))).join(', ')})</summary><div class="list" style="margin-top:6px;background:#fff">${others.map(row).join('')}</div><div class="muted" style="margin-top:3px">파일 오른쪽에서 부서를 바꾸면 그 부서 DB로 옮겨져요.</div></details>` : '');
    $('hdrsub').textContent = hasDB() ? `${cfg.dept || '부서 미설정'} · DB ${n.toLocaleString()}건` : `${cfg.dept || ''} 정산 DB를 올려주세요`;
    root.querySelectorAll('.tab[data-t=rec],.tab[data-t=rcpt]').forEach(t => t.classList.toggle('dis', !hasDB()));
    renderEditSel();
  }
  function renderOnboard() {
    const ob = $('onboard');
    if (hasDB()) { ob.innerHTML = ''; $('txwrap').style.display = ''; return; }
    $('txwrap').style.display = 'none';
    ob.innerHTML = `<div class="onb"><div class="ic" style="background:#fff;box-shadow:0 4px 12px rgba(0,56,118,.18)">${EMOJI(26)}</div>
      <b>${(cfg.dept || '이 부서').replace(/</g, '&lt;')} 정산 DB를 올려주세요</b><div class="muted" style="margin-bottom:4px">부서마다 DB를 따로 저장해요 · 여러 파일을 한 번에 올려도 돼요${dbs.length ? ` · 다른 부서 DB ${dbs.length}개 저장됨(설정 탭)` : ''}</div>
      <div class="muted">SAP 법인카드 정산내역을 엑셀(.xlsx)로 내려받아 그대로 올리면,<br>과거 정산을 바탕으로 예산·계정사유·적요를 추천해요.</div>
      <div class="drop"><label class="btn">${ICON_UP} 엑셀 파일 선택<input type="file" id="dbfile2" accept=".xlsx,.csv,.txt" multiple></label></div>
      <div class="cols"><span class="req">가맹점명</span><span class="req">결재금액</span><span class="req">예산세목</span><span class="req">텍스트</span><span>사용일자</span><span>업종</span><span>자금명</span><span>내역</span><span>사용인원</span><span>부서명</span></div>
      <div class="muted" style="margin-top:6px">파란 열은 꼭 필요해요. 파일은 이 PC의 브라우저에만 저장돼요.</div></div>`;
    root.getElementById('dbfile2').onchange = e => loadDb(e.target.files, e.target, curCode());
  }
  async function loadDb(files, input, owner) {
    owner = owner || curCode();
    files = [...(files || [])]; if (!files.length) return;
    let added = 0; const fails = [];
    for (const f of files) {
      toast(`엑셀 읽는 중… ${f.name}`);
      try {
        const res = await XLSXLITE.readFile(f);
        if (!res.rows.length) throw new Error('읽을 수 있는 정산 행이 없어요.');
        const same = dbs.findIndex(d => d.file === f.name && d.owner === owner);   // 그 부서에서 같은 이름이면 교체
        const entry = { id: 'db' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), owner, file: f.name, at: new Date().toLocaleString('ko-KR'), rows: res.rows, depts: res.depts || {}, users: res.users || {}, user: res.user || '' };
        if (same >= 0) dbs[same] = entry; else dbs.push(entry);
        added += res.rows.length;
        if (!readBasicDept() && !cfg.dept && res.dept) cfg.dept = res.dept;
      } catch (e) { console.error(e); fails.push(`${f.name}: ${e.message || e}`); }
    }
    saveDbs(); state.budgets = null; gmSet('budgets', null); gmSet('cfg', cfg);
    fillUserFromDb(); $('dept').value = cfg.dept || ''; showProfile();
    showDbInfo(); renderOnboard(); doScan(true);
    toast(fails.length ? `일부 실패 — ${fails.join(' / ')}` : `${files.length}개 파일 · ${added.toLocaleString()}건을 불러왔어요`);
    if (state.tx) run(true);
    if (input) input.value = '';
  }
  // 현재 부서 프로필에 사용자명이 없으면, 그 부서코드의 DB 최근 사용자로 채움
  function fillUserFromDb() {
    const code = activeCode(), p = prof(code), u = (myDbs().map(d => d.user).filter(Boolean).pop()) || allUsers()[code];
    if (!p.userName && u) { p.userName = u; saveProfiles(); }
  }
  $('dbfile').onchange = () => loadDb($('dbfile').files, $('dbfile'), editCode());
  $('dbinfo').onclick = e => { const id = e.target.dataset && e.target.dataset.dbdel; if (!id) return; dbs = dbs.filter(d => d.id !== id); saveDbs(); state.budgets = null; showDbInfo(); renderOnboard(); toast('파일을 DB에서 뺐어요'); if (state.tx && hasDB()) run(true); };
  $('dbinfo').onchange = e => { const id = e.target.dataset && e.target.dataset.dbown; if (!id) return; const d = dbs.find(x => x.id === id); if (!d || !e.target.value) return; d.owner = e.target.value; saveDbs(); state.budgets = null; fillUserFromDb(); showDbInfo(); showProfile(); renderOnboard(); toast(`${d.file} → ${ownerLabel(d.owner)} DB로 지정했어요`); if (state.tx && hasDB()) run(true); };
  $('dbdel').onclick = () => { const ed = editCode(); dbs = dbs.filter(d => d.owner !== ed); saveDbs(); state.budgets = null; gmSet('budgets', null); state.tx = null; state.rec = null; $('sum').style.display = 'none'; showDbInfo(); showTab('tx'); renderOnboard(); toast('이 부서 DB를 삭제했어요'); };
  $('lclear').onclick = () => { learned.length = 0; gmSet('learned', []); showDbInfo(); toast('학습 기록을 지웠어요'); };
  $('close').onclick = closePanel;
  $('autoopen').checked = cfg.autoOpen !== false;
  $('autoapply').checked = cfg.autoApply !== false;
  $('autoapply').onchange = () => { cfg.autoApply = $('autoapply').checked; gmSet('cfg', cfg); toast('저장됨'); };
  $('applybtn').onclick = () => applyAll();
  $('autoopen').onchange = () => { cfg.autoOpen = $('autoopen').checked; gmSet('cfg', cfg); toast('저장됨'); };
  function renderEditSel() {
    const sel = $('editdept'); if (!sel) return;
    const cur = curCode(), ed = editCode();
    const codes = [...new Set([cur, ...Object.keys(deptDir), ...Object.keys(profiles).filter(k => profiles[k] && (profiles[k].userName || profiles[k].stampImg)), ...dbs.map(d => d.owner)])]
      .filter(k => k && k !== '_').sort((x, y) => (x === cur ? -1 : y === cur ? 1 : x.localeCompare(y)));
    const mark = k => { const p = profiles[k] || {}, nDb = dbs.filter(d => d.owner === k).length; return [nDb ? 'DB' : '', p.userName ? '사용자' : '', p.stampImg ? '도장' : ''].filter(Boolean).join('·'); };
    sel.innerHTML = codes.map(k => `<option value="${k}"${k === ed ? ' selected' : ''}>${String(ownerLabel(k)).replace(/</g, '&lt;')}${k === cur ? ' — 현재(기본정보)' : ''}${mark(k) ? '  ✓' + mark(k) : ''}</option>`).join('');
    $('editnote').textContent = ed === cur ? '기본정보 부서를 편집 중이에요. 다른 부서를 고르면 그 부서로 바꾸기 전에 DB·사용자·도장을 미리 등록할 수 있어요.'
      : `${ownerLabel(ed)}를 미리 설정 중이에요. 기본정보 부서를 이 부서로 바꾸면 자동으로 적용돼요.`;
  }
  function showStamp() {
    const p = prof(editCode()), pv = $('stampprev');
    pv.innerHTML = p.stampImg ? `<img src="data:image/png;base64,${p.stampImg.b64}" style="max-width:52px;max-height:52px">` : '없음';
    $('stamp').disabled = !p.stampImg; $('stamp').checked = !!(p.stampImg && p.stamp);
  }
  function showProfile() {
    const ed = editCode(), p = prof(ed);
    if (!p.dept || /^\d+$/.test(p.dept)) p.dept = ownerLabel(ed);
    $('uname').value = p.userName || '';
    $('dept').value = ownerLabel(ed);
    $('profhdr').innerHTML = `<b>${String(ownerLabel(ed) || '부서 미확인').replace(/</g, '&lt;')}</b> <span class="muted">의 사용자·도장${ed === curCode() ? ' (기본정보 부서)' : ' (미리 설정)'}</span>`;
    showStamp(); renderProfiles();
  }
  function renderProfiles() {
    renderEditSel();
    const codes = Object.keys(profiles).filter(k => profiles[k] && (profiles[k].userName || profiles[k].stampImg));
    $('proflist').innerHTML = codes.length ? codes.map(k => {
      const p = profiles[k], cur = k === curCode();
      return `<div style="display:flex;align-items:center;gap:8px;padding:6px 8px;border-bottom:1px solid var(--line);${cur ? 'background:#eef4fc' : ''}">
        <div style="width:28px;height:28px;flex:none;display:flex;align-items:center;justify-content:center">${p.stampImg ? `<img src="data:image/png;base64,${p.stampImg.b64}" style="max-width:28px;max-height:28px">` : '<span class="muted">-</span>'}</div>
        <div style="flex:1;min-width:0"><div style="font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${(p.dept || k).replace(/</g, '&lt;')}${k === activeCode() ? ' <span class="badge" style="background:#dbe8fb;color:#003876">현재</span>' : ''}</div>
          <div class="muted">${(p.userName || '사용자 미설정').replace(/</g, '&lt;')} · ${p.stampImg ? (p.stamp ? '도장 사용' : '도장 꺼짐') : '도장 없음'}</div></div>
        ${k !== editCode() ? `<button class="ghost" data-pcopy="${k}" style="height:24px;padding:0 7px" title="이 사용자·도장을 편집 중인 부서로 복사">편집 부서로 복사</button>` : ''}
        <button class="ghost" data-pdel="${k}" style="height:24px;padding:0 7px" title="이 부서 프로필 삭제">삭제</button></div>`;
    }).join('') : '<div class="muted" style="padding:8px">아직 저장된 부서가 없어요.</div>';
  }
  // 이미지 → (선택) 흰 배경 투명 → 너무 크면 축소 → PNG
  function processStamp(file, clearWhite) {
    return new Promise((res, rej) => {
      const fr = new FileReader();
      fr.onerror = () => rej(new Error('파일을 읽지 못했어요'));
      fr.onload = () => {
        const im = new Image();
        im.onerror = () => rej(new Error('이미지 형식을 읽지 못했어요 (PNG/JPG 권장)'));
        im.onload = () => {
          let w = im.naturalWidth, h = im.naturalHeight; const max = 400;
          if (Math.max(w, h) > max) { const k = max / Math.max(w, h); w = Math.round(w * k); h = Math.round(h * k); }
          const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
          const cx = cv.getContext('2d'); cx.drawImage(im, 0, 0, w, h);
          if (clearWhite) {
            const id = cx.getImageData(0, 0, w, h), p = id.data;
            for (let i = 0; i < p.length; i += 4) {
              const mn = Math.min(p[i], p[i + 1], p[i + 2]);
              if (mn > 235) p[i + 3] = 0; else if (mn > 200) p[i + 3] = Math.min(p[i + 3], Math.round((235 - mn) / 35 * 255));
            }
            cx.putImageData(id, 0, 0);
          }
          const b64 = cv.toDataURL('image/png').split(',')[1];
          res({ b64, w, h, name: file.name.replace(/\.[^.]+$/, '') + '.png' });
        };
        im.src = fr.result;
      };
      fr.readAsDataURL(file);
    });
  }
  $('stampfile').onchange = async () => {
    const f = $('stampfile').files[0]; if (!f) return;
    try {
      const img = await processStamp(f, $('stampclear').checked);
      const p = prof(editCode()); p.stampImg = img; p.stamp = true; saveProfiles(); showStamp(); renderProfiles();
      toast(`${ownerLabel(editCode())} 도장을 저장했어요 (${img.w}×${img.h}px)`);
    } catch (e) { toast('도장 불러오기 실패: ' + e.message); }
    $('stampfile').value = '';
  };
  $('stampdel').onclick = () => { const p = prof(editCode()); p.stampImg = null; p.stamp = false; saveProfiles(); showProfile(); toast('이 부서의 도장 이미지를 삭제했어요'); };
  $('stamp').onchange = () => { prof(editCode()).stamp = $('stamp').checked; saveProfiles(); renderProfiles(); };
  $('editdept').onchange = () => { const v = $('editdept').value; editSel = v === curCode() ? null : v; showDbInfo(); showProfile(); };
  $('proflist').onclick = e => {
    const ds = e.target.dataset || {};
    if (ds.pcopy) { const src = profiles[ds.pcopy], p = prof(editCode()); if (!src) return; p.userName = src.userName || p.userName; if (src.stampImg) { p.stampImg = src.stampImg; p.stamp = src.stamp; } saveProfiles(); showProfile(); toast(`${src.dept || ds.pcopy} → ${ownerLabel(editCode())}로 복사했어요`); if (state.tx) run(true); return; }
    if (ds.pdel) { delete profiles[ds.pdel]; saveProfiles(); showProfile(); toast('부서 프로필을 삭제했어요'); }
  };
  migrateProfiles(); showProfile();
  $('cfgsave').onclick = () => { const p = prof(editCode()); p.userName = $('uname').value.trim(); p.stamp = $('stamp').checked && !!p.stampImg; saveProfiles(); renderProfiles(); toast(`${ownerLabel(editCode())} 사용자 저장됨`); if (state.tx) run(true); };

  // 용도 칩
  const catKeys = ['', ...Object.keys(CORE.CATS)];
  $('cats').innerHTML = catKeys.map(k => `<span class="chip" data-k="${k}">${k ? CORE.CATS[k].label : '자동'}</span>`).join('');
  $('cats').onclick = e => { const k = e.target.dataset && e.target.dataset.k; if (k === undefined) return; state.cat = k; run(true); };

  $('manualgo').onclick = () => { if (!hasDB()) { toast('먼저 정산 DB 엑셀을 올려주세요'); return; } state.tx = readManual(); state.cat = ''; run(true); showTab('rec'); };
  $('item').addEventListener('input', () => { state.item = $('item').value; run(true); });
  $('ppl').addEventListener('input', () => { state.people = $('ppl').value; run(true); });
  $('grad').addEventListener('change', () => { state.grad = $('grad').checked; run(true); });

  function readManual() { return { merchant: $('m').value.trim(), industry: $('ind').value.trim(), amount: toNum($('amt').value), date: $('dt').value.trim() }; }
  function setManual(tx) { $('m').value = tx.merchant; $('ind').value = tx.industry; $('amt').value = won(tx.amount); $('dt').value = tx.date; }

  function doScan(quiet) {
    syncDept();
    state.rows = scanRows();
    if (state.tx && state.tx.el && !state.rows.some(r => rowKey(r) === rowKey(state.tx))) { state.tx = null; state.rec = null; $('sum').style.display = 'none'; }
    const tb = $('txs');
    const h = t => String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;');
    if (!state.rows.length) tb.innerHTML = `<div class="empty">정산대상 표에서 거래를 못 읽었어요.<br>SAP에서 <b>조회</b> 후 <b>↻ 화면에서 읽기</b>를 눌러주세요.</div>`;
    else tb.innerHTML = state.rows.map((r, i) =>
      `<div class="tx${state.tx && state.tx.card === r.card && state.tx.time === r.time ? ' sel' : ''}" data-i="${i}">
        <div style="min-width:0"><div class="m">${h(r.merchant) || '(가맹점 미상)'}</div><div class="d">${r.date} · ${h(r.industry)}</div></div>
        <div class="a">${won(r.amount)}원${r.amount > CORE.LIMIT_GENERAL ? '<span class="badge">55만↑</span>' : ''}</div></div>`).join('');
    updateBadge();
    if (!state.tx && hasDB()) { const c = state.rows.find(r => r.checked) || (state.rows.length === 1 ? state.rows[0] : null); if (c) pick(c); }
    if (!quiet) toast(`거래 ${state.rows.length}건 읽음`);
    rememberBudgets(scanBudgets().list);
  }
  $('scan').onclick = () => doScan(false);
  $('diag').onclick = () => { const t = diagnose(); copy(t); console.log('[정산도우미 진단]', t); toast('진단 내용을 복사했어요. 대화창에 붙여넣어 보내주세요.'); };
  $('txs').onclick = e => { const tr = e.target.closest('.tx'); if (!tr) return; if (!hasDB()) { renderOnboard(); toast('먼저 정산 DB 엑셀을 올려주세요'); return; } pick(state.rows[+tr.dataset.i], true); };
  function pick(r, go) { setMini(`▶ ${r.merchant || ''} ${won(r.amount)}원`); state.tx = r; setManual(r); state.cat = ''; fillUserFromDb(); showProfile(); doScan(true); run(true); showTab('rec'); if (go && cfg.autoOpen !== false && r.el) openSettle(r); }

  let lastContentAuto = '';
  function run(resetContent) {
    root.querySelectorAll('.chip').forEach(c => c.classList.toggle('on', c.dataset.k === state.cat));
    const tx = state.tx; if (!tx || !(tx.merchant || tx.amount)) return;
    const rec = CORE.recommend(tx, DB(), { cat: state.cat || null, grad: state.grad, item: state.item, people: state.people, budgets: state.budgets, cfg: curCfg() });
    state.rec = rec;
    const bal = rec.budget.bal;
    const balTxt = bal != null ? `잔액 ${won(bal)}원` : '잔액: 예산선택 팝업을 열면 자동으로 읽어요';
    const sub = state.sub || '';
    const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
    $('sum').style.display = 'block';
    $('sum').innerHTML = `<b>${esc(tx.merchant || '')}</b> ${won(tx.amount)}원 → <b>${rec.type.label.slice(2)}</b> · <b>${rec.budget.fund} ${rec.budget.code}</b> · ${esc(rec.reason)}${rec.warns.length ? ' · <span style="color:#b3261e">⚠' + rec.warns.length + '</span>' : ''}`
      + `<div class="muted" style="margin-top:2px"><b style="color:inherit">${esc(cfg.dept || '부서 미확인')}</b> DB ${baseDB().length.toLocaleString()}건 기준${tx.altDept && tx.altDept !== curCode() ? ` · 대체부서 ${esc(tx.altDept)}` : ''}</div>`;
    $('res').className = '';
    $('res').innerHTML = `
      <div class="kv">
        <span>정산유형</span><span class="big">${rec.type.label}</span>
        <span>예산</span><span class="big">${rec.budget.fund} · ${rec.budget.code}</span>
        <span>계정사유</span><span><b>${esc(rec.reason)}</b> <span class="muted">(드롭다운에서 선택)</span></span>
      </div>
      <div class="row" style="margin-top:6px"><label>실사용자</label><input id="r_user" value="${esc(rec.user)}"><button id="f_user">입력</button><button id="c_user">복사</button></div>
      <div class="row"><label>전표적요</label><select id="r_memo">${rec.memos.map(m => `<option>${esc(m)}</option>`).join('')}</select></div>
      <div class="row"><label></label><input id="r_memo_edit" value="${esc(rec.memo)}"><button id="f_memo">입력</button><button id="c_memo">복사</button></div>
      <input type="hidden" id="r_reason" value="${esc(rec.reason)}">
      <div class="stabs">
        <span class="stab${sub === 'why' ? ' on' : ''}" data-s="why">근거·잔액</span>
        <span class="stab${sub === 'past' ? ' on' : ''}" data-s="past">과거 사례 ${rec.neighbors.length}</span>
        <span class="stab${sub === 'warn' ? ' on' : ''}" data-s="warn">주의 ${rec.warns.length}</span>
      </div>
      <div class="spane${sub === 'why' ? ' on' : ''}" id="s_why"><div class="box">
        <div>${state.cat ? '선택한 용도: ' : '자동 분류: '}<b>${rec.catLabel}</b></div>
        <div class="muted">${rec.type.note}</div><div class="muted">${rec.budgetWhy} · ${balTxt}</div>
        <table style="margin-top:4px">${rec.budgets.map(b => `<tr${b.key === rec.budget.key ? ' style="font-weight:bold;color:#003876"' : ''}><td>${esc(b.fund)}</td><td>${b.code}</td><td>${esc(b.name || '')}</td><td style="text-align:right">${b.bal != null ? won(b.bal) : '-'}</td></tr>`).join('')}</table>
        <div class="muted">${state.budgets ? 'SAP 예산선택 화면에서 읽은 목록' : 'DB 최근 1년 사용 예산 (예산선택 화면을 열면 실제 목록·잔액으로 바뀜)'}</div>
      </div></div>
      <div class="spane${sub === 'past' ? ' on' : ''}" id="s_past"><table>${rec.neighbors.map(n => `<tr><td>${n.r.date}</td><td>${esc(n.r.merchant)}</td><td>${n.r.fund}/${n.r.code}</td><td>${esc(n.r.text)}</td></tr>`).join('')}</table></div>
      <div class="spane${sub === 'warn' ? ' on' : ''}" id="s_warn">${rec.warns.map(w => `<div class="warn">⚠ ${esc(w)}</div>`).join('') || '<div class="muted">없음</div>'}</div>`;
    root.querySelector('.stabs').onclick = e => { const k = e.target.dataset && e.target.dataset.s; if (!k) return; state.sub = state.sub === k ? '' : k;
      root.querySelectorAll('.stab').forEach(x => x.classList.toggle('on', x.dataset.s === state.sub));
      root.querySelectorAll('.spane').forEach(x => x.classList.toggle('on', x.id === 's_' + state.sub)); };
    $('r_memo').onchange = () => { $('r_memo_edit').value = $('r_memo').value; syncContent(); };
    $('r_memo_edit').oninput = syncContent;
    $('f_user').onclick = () => fillField('실사용자', $('r_user').value);
    $('c_user').onclick = () => { copy($('r_user').value); toast('복사됨'); };
    $('f_memo').onclick = () => fillField('전표적요', $('r_memo_edit').value);
    $('c_memo').onclick = () => { copy($('r_memo_edit').value); toast('복사됨'); };
    $('ramt').value = won(tx.amount);
    const dKey = `${tx.card || ''}|${tx.date || ''}|${tx.time || ''}|${tx.amount}`;
    if (state.rdateFor !== dKey) { state.rdateFor = dKey; $('rdate').value = RECEIPT.koFromDate(tx.date) || RECEIPT.koDate(); }
    if (resetContent) syncContent(true);
    highlightBudget();
  }
  function syncContent(force) {
    const ta = $('content');
    if (!force && ta.value && ta.value !== lastContentAuto) return; // 사용자가 고친 내용은 보존
    const rec = state.rec; if (!rec) return;
    const memo = $('r_memo_edit') ? $('r_memo_edit').value : rec.memo;
    const who = rec.cat === 'MEETING' || rec.cat === 'EVENT' ? $('r_user') && $('r_user').value : '';
    const v = RECEIPT.defaultContent(rec.cat, memo, { who, when: state.tx.date ? state.tx.date + '.' : '' });
    if (force || !ta.value || ta.value === lastContentAuto) { ta.value = v; lastContentAuto = v; }
  }

  // 예산선택 팝업에서 추천 행 강조 + 잔액 갱신
  let hl = [];
  function highlightBudget() {
    hl.forEach(tr => (tr.style.outline = '')); hl = [];
    const b = scanBudgets();
    if (rememberBudgets(b.list) && state.rec && !busy) setTimeout(() => run(false), 0);
    if (state.rec && b.rowsByKey[state.rec.budget.key]) { const tr = b.rowsByKey[state.rec.budget.key]; tr.style.outline = '3px solid #f39c12'; hl.push(tr); }
  }

  // 전표번호 찾기
  $('vscan').onclick = () => {
    stopAwait();
    const v = scanVouchers();
    if (!v.length) { $('vlist').innerHTML = '<div class="muted">화면에서 전표번호를 못 찾았어요. 그룹웨어 결재대상조회(조회 버튼) 후 다시 누르거나 직접 입력하세요.</div>'; return; }
    v.sort((a, b) => b.amountHit - a.amountHit);
    $('vlist').innerHTML = v.slice(0, 6).map(x => `<div><button data-v="${x.voucher}">${x.voucher}</button> <span class="muted">${x.amountHit ? '금액 일치 · ' : ''}${x.text.replace(/</g, '&lt;')}</span></div>`).join('');
    if (v[0].amountHit) $('vno').value = v[0].voucher;
  };
  $('vlist').onclick = e => { if (e.target.dataset.v) $('vno').value = e.target.dataset.v; };

  // hwpx 생성
  function b64ToBytes(b64) { const s = atob(b64), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
  // 파일 저장: ① Tampermonkey 다운로드 → ② 일반 다운로드 → ③ 직접 누르는 저장 링크(항상 표시)
  async function saveFile(blob, name) {
    const url = URL.createObjectURL(blob);
    const box = $('mkres');
    box.innerHTML = `<a id="mklink" href="${url}" download="${name}">⬇ ${name}</a><div class="muted">자동 저장이 안 되면 위 링크를 직접 클릭하세요.</div>`;
    let how = '', gmErr = '';
    if (typeof GM_download === 'function') {
      const r = await new Promise(res => {
        const t = setTimeout(() => res('noresponse'), 6000);
        try { GM_download({ url, name, saveAs: false, onload: () => { clearTimeout(t); res('ok'); }, onerror: e => { clearTimeout(t); res((e && (e.error || e.details)) || 'error'); }, ontimeout: () => { clearTimeout(t); res('timeout'); } }); }
        catch (e) { clearTimeout(t); res(e.message); }
      });
      if (r === 'ok') how = 'GM'; else gmErr = r;
    }
    if (!how) {
      try { const a = document.createElement('a'); a.href = url; a.download = name; a.style.display = 'none'; document.body.appendChild(a); a.click(); setTimeout(() => a.remove(), 3000); how = 'anchor'; }
      catch (e) { gmErr += ' / ' + e.message; }
    }
    if (gmErr) box.innerHTML += `<div class="muted">자동저장 참고: ${String(gmErr).replace(/</g, '&lt;')}${/whitelist/i.test(gmErr) ? ' → Tampermonkey 설정 › 다운로드 › 허용 확장자에 <b>.hwpx</b> 추가' : ''}</div>`;
    setTimeout(() => URL.revokeObjectURL(url), 10 * 60 * 1000);
    return how;
  }
  $('mk').onclick = async () => {
    const voucher = $('vno').value.trim();
    if (!voucher) { toast('전표번호를 먼저 넣어주세요 (전표생성 후)'); return; }
    $('mkres').textContent = '만드는 중…';
    let blob;
    try {
      const bytes = RECEIPT.buildBytes(EMBED_HWPX_ENTRIES, EMBED_SECTION_TMPL,
        { voucher, content: $('content').value, amount: toNum($('ramt').value), sheets: $('sheets').value || 1, date: $('rdate').value,
          dept: prof().dept || deptLabel(activeCode()) || cfg.dept, user: prof().userName || '', stampImg: prof().stamp && prof().stampImg ? prof().stampImg : null, stampPicTmpl: EMBED_STAMP_PIC });
      blob = new Blob([bytes], { type: 'application/hwp+zip' });
    } catch (e) { console.error(e); $('mkres').innerHTML = `<div class="warn">hwpx 생성 실패: ${String(e && e.message || e).replace(/</g, '&lt;')}</div>`; return; }
    const name = `영수증첨부_${voucher}_${(state.tx && state.tx.merchant || '').replace(/[^\w가-힣]/g, '').slice(0, 12)}.hwpx`;
    const how = await saveFile(blob, name);
    toast(how ? '저장 요청 완료: ' + name : '자동 저장이 막혔어요. 패널의 링크를 클릭하세요.');
    setMini(`📄 영수증 저장 · ${voucher}`);
  };

  // 학습 기록
  $('save').onclick = () => {
    const rec = state.rec, tx = state.tx; if (!rec || !tx) return;
    learned.push({ owner: curCode(), date: tx.date || '', amount: tx.amount, merchant: tx.merchant, industry: tx.industry, fund: rec.budget.fund, code: rec.budget.code,
      text: `${$('r_reason').value}/${$('r_memo_edit').value}`, who: $('r_user').value, voucher: $('vno').value.trim() });
    gmSet('learned', learned); showDbInfo(); toast('기록됨 — 다음 추천부터 반영');
  };

  // 정산 화면일 때만 버튼 표시
  let obsT;
  // [도움말] 버튼 왼쪽에 실행 버튼 넣기 (못 찾으면 화면 오른쪽 아래 둥근 버튼)
  let launcher = null, helpEl = null;
  const isOpen = () => $('p').classList.contains('open');
  function openPanel() { const p = $('p'); p.classList.add('open'); setMin(!!gmGet('panel_min', false)); layout(); requestAnimationFrame(() => p.classList.add('show')); renderOnboard(); if (hasDB()) doScan(true); }
  function closePanel() { const p = $('p'); p.classList.remove('show'); setTimeout(() => { p.classList.remove('open'); $('fab').classList.remove('on'); }, 160); }
  function togglePanel() { isOpen() ? closePanel() : openPanel(); }
  const btnLike = el => !!el && el.nodeType === 1 && (/^(BUTTON|A)$/.test(el.tagName) || el.getAttribute('role') === 'button' ||
    /button|btn/i.test(typeof el.className === 'string' ? el.className : '') || /^b$/i.test(el.getAttribute('ct') || ''));
  const plain = el => (el.textContent || '').replace(/💳\s*정산도우미/g, '').replace(/\s+/g, '');
  // '도움말' 글자에서 위로 올라가며, 내용이 여전히 '도움말'뿐인 가장 바깥 버튼을 찾음
  function outerHelpButton(el) {
    let cur = el;
    for (let k = 0; k < 8; k++) {
      const p = cur.parentElement; if (!p || p === p.ownerDocument.body) break;
      if (plain(p).replace(/[>›▶]/g, '') === '도움말' || (btnLike(p) && plain(p).includes('도움말') && plain(p).length <= 6)) cur = p; else break;
    }
    // 그래도 버튼 계열 조상 안에 있으면 그 밖으로
    let up = cur.parentElement;
    for (let k = 0; k < 4 && up && up !== up.ownerDocument.body; k++, up = up.parentElement) if (btnLike(up) && plain(up).length <= 8) cur = up;
    return cur;
  }
  function placeLauncher() {
    if (launcher && launcher.isConnected && shownBox(launcher) && !btnLike(launcher.parentElement) && helpEl && helpEl.isConnected) return true;
    if (launcher && launcher.isConnected) launcher.remove();
    const help = findAllByText('도움말').filter(x => !host.contains(x.el))[0];
    if (!help) return false;
    const target = outerHelpButton(help.el); helpEl = target;
    const d = target.ownerDocument;
    launcher = d.createElement('span');
    launcher.setAttribute('data-card-helper', '1');
    launcher.title = '법인카드 정산 도우미';
    // 도움말 버튼의 실제 모양을 그대로 따라 함 (배경·테두리·모서리·글꼴·높이)
    const W = d.defaultView, hs = W.getComputedStyle(target), hr = target.getBoundingClientRect();
    const bw = hs.borderTopWidth !== '0px' ? hs.borderTopWidth : '1px', bc = hs.borderTopStyle !== 'none' ? hs.borderTopColor : '#c5ccd6';
    const bg = /rgba\(0, 0, 0, 0\)|transparent/.test(hs.backgroundColor) ? '#fff' : hs.backgroundColor;
    const fs = parseFloat(hs.fontSize) || 13, h = Math.round(hr.height) || 30;
    launcher.innerHTML = EMOJI(Math.round(fs * 1.2))
      + `<span>정산도우미</span><span data-badge style="display:none;min-width:${Math.round(fs * 1.3)}px;height:${Math.round(fs * 1.3)}px;padding:0 5px;border-radius:999px;background:#f59e0b;color:#fff;font-size:${Math.round(fs * .78)}px;font-weight:700;line-height:${Math.round(fs * 1.3)}px;text-align:center;box-sizing:border-box"></span>`;
    launcher.style.cssText = [
      'display:inline-flex', 'align-items:center', `gap:${Math.round(fs * .45)}px`, 'box-sizing:border-box', `height:${h}px`,
      `padding:0 ${Math.max(10, parseFloat(hs.paddingRight) || 10)}px 0 ${Math.max(8, parseFloat(hs.paddingLeft) || 8)}px`,
      `background:${bg}`, `border:${bw} solid ${bc}`, `border-radius:${hs.borderRadius || '4px'}`, `color:${hs.color}`,
      `font-family:${hs.fontFamily}`, `font-size:${hs.fontSize}`, `font-weight:${hs.fontWeight}`, 'line-height:1', 'white-space:nowrap',
      'cursor:pointer', 'user-select:none', 'vertical-align:middle', 'position:relative', 'z-index:5', 'transition:background-color .12s,border-color .12s,box-shadow .12s',
      `box-shadow:${hs.boxShadow && hs.boxShadow !== 'none' ? hs.boxShadow : 'none'}`].join(';');
    launcher.addEventListener('mouseenter', () => { launcher.style.backgroundColor = '#f2f7ff'; launcher.style.borderColor = '#7aa7e6'; });
    launcher.addEventListener('mouseleave', () => { launcher.style.backgroundColor = bg; launcher.style.borderColor = bc; });
    // SAP 쪽으로 클릭·마우스 이벤트가 넘어가지 않게 차단
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click', 'dblclick', 'keydown'].forEach(t =>
      launcher.addEventListener(t, e => { e.stopPropagation(); e.stopImmediatePropagation(); if (t === 'click') { e.preventDefault(); togglePanel(); } }, true));
    target.parentNode.insertBefore(launcher, target);
    alignLauncher();
    return true;
  }
  // 도움말과 세로 중앙·간격 맞추기 (도움말 위치가 바뀌어도 매번 다시 맞춤)
  function alignLauncher() {
    if (!launcher || !helpEl || !helpEl.isConnected) return;
    launcher.style.top = '0px'; launcher.style.left = '0px'; launcher.style.marginRight = '0px';
    const hr = helpEl.getBoundingClientRect(), lr = launcher.getBoundingClientRect();
    if (hr.height && Math.abs(lr.height - hr.height) > 1) launcher.style.height = Math.round(hr.height) + 'px';
    const lr2 = launcher.getBoundingClientRect();
    const dy = Math.round((hr.top + hr.height / 2) - (lr2.top + lr2.height / 2));
    const gap = 6, dx = Math.round((hr.left - gap) - lr2.right);   // 도움말 왼쪽 6px 간격
    launcher.style.top = dy + 'px';
    if (Math.abs(dx) > 1) launcher.style.left = dx + 'px';
  }
  let badgeT = 0;
  function updateBadge(force) {
    if (!force && Date.now() - badgeT < 3000) return; badgeT = Date.now();
    const n = (isOpen() ? state.rows : scanRows()).length;
    const bd = $('fabbd'); bd.textContent = n; bd.style.display = n ? 'inline-block' : 'none';
    $('fab').title = (n ? `정산대상 ${n}건 · ` : '') + '끌어서 이동 · 눌러서 열기';
  }
  /* ---------- 이동·최소화 ---------- */
  let panelPos = gmGet('panel_pos', null);       // { x, y } (화면 기준 왼쪽 위)
  function placeAt(x, y) {
    const W = document.documentElement.clientWidth, H = window.innerHeight;
    const pw = $('p').offsetWidth || 470;
    x = Math.min(Math.max(4, x), Math.max(4, W - Math.min(pw, W) - 4)); y = Math.min(Math.max(4, y), Math.max(4, H - 48));
    host.style.left = x + 'px'; host.style.top = y + 'px'; host.style.right = 'auto'; host.style.bottom = 'auto';
    $('p').style.maxHeight = `calc(100vh - ${Math.round(y + 12)}px)`;
    return { x, y };
  }
  (function enableDrag() {
    const bar = root.querySelector('.hrow'); let st = null;
    bar.addEventListener('pointerdown', e => {
      if (e.button !== 0 || e.target.closest('button')) return;
      const r = host.getBoundingClientRect();
      st = { dx: e.clientX - r.left, dy: e.clientY - r.top, moved: false };
      bar.setPointerCapture(e.pointerId); bar.classList.add('drag'); e.preventDefault();
    });
    bar.addEventListener('pointermove', e => {
      if (!st) return; st.moved = true;
      panelPos = placeAt(e.clientX - st.dx, e.clientY - st.dy);
    });
    const end = () => { if (!st) return; bar.classList.remove('drag'); if (st.moved) gmSet('panel_pos', panelPos); st = null; };
    bar.addEventListener('pointerup', end); bar.addEventListener('pointercancel', end);
    // 제목 더블클릭 → 기본 위치(도움말 아래)로
    bar.addEventListener('dblclick', e => { if (e.target.closest('button')) return; panelPos = null; gmSet('panel_pos', null); layout(); toast('버튼 옆으로 돌아왔어요'); });
    window.addEventListener('resize', () => { if (panelPos) panelPos = placeAt(panelPos.x, panelPos.y); });
  })();
  function setMin(on) {
    $('p').classList.toggle('min', on); gmSet('panel_min', on);
    $('minbtn').innerHTML = on ? ICON_MAX : ICON_MIN; $('minbtn').title = on ? '펼치기' : '최소화';
    if (panelPos) panelPos = placeAt(panelPos.x, panelPos.y); else if (isOpen()) anchorPanel();
  }
  $('minbtn').onclick = () => setMin(!$('p').classList.contains('min'));
  const setMini = t => { $('ministat').textContent = t || ''; };
  // 떠 있는 버튼 위치 (끌어서 옮기면 기억)
  let fabPos = gmGet('fab_pos', null);
  function placeFab() {
    const f = $('fab'), W = document.documentElement.clientWidth, H = window.innerHeight;
    if (!fabPos) { f.style.left = 'auto'; f.style.top = 'auto'; f.style.right = '18px'; f.style.bottom = '18px'; return; }
    const w = f.offsetWidth || 130, h = f.offsetHeight || 40;
    const x = Math.min(Math.max(4, fabPos.x), W - w - 4), y = Math.min(Math.max(4, fabPos.y), H - h - 4);
    f.style.left = x + 'px'; f.style.top = y + 'px'; f.style.right = 'auto'; f.style.bottom = 'auto';
  }
  // 패널: 따로 옮긴 적이 있으면 그 자리, 아니면 버튼 옆(위/아래 공간 큰 쪽)
  function anchorPanel() {
    const fr = $('fab').getBoundingClientRect(), W = document.documentElement.clientWidth, H = window.innerHeight;
    const pw = Math.min($('p').offsetWidth || 470, W - 8);
    const x = Math.min(Math.max(4, fr.right - pw), W - pw - 4);
    host.style.left = x + 'px'; host.style.right = 'auto';
    if (fr.top > H / 2) { host.style.top = 'auto'; host.style.bottom = Math.round(H - fr.top + 8) + 'px'; $('p').style.maxHeight = Math.round(fr.top - 16) + 'px'; }
    else { host.style.bottom = 'auto'; host.style.top = Math.round(fr.bottom + 8) + 'px'; $('p').style.maxHeight = Math.round(H - fr.bottom - 16) + 'px'; }
  }
  function layout() {
    placeFab(); updateBadge();
    $('fab').classList.toggle('on', isOpen());
    if (panelPos) placeAt(panelPos.x, panelPos.y); else anchorPanel();
  }
  (function fabDrag() {
    const f = $('fab'); let st = null;
    f.addEventListener('pointerdown', e => {
      if (e.button !== 0) return;
      const r = f.getBoundingClientRect(); st = { dx: e.clientX - r.left, dy: e.clientY - r.top, x0: e.clientX, y0: e.clientY, moved: false };
      f.setPointerCapture(e.pointerId); e.preventDefault();
    });
    f.addEventListener('pointermove', e => {
      if (!st) return;
      if (!st.moved && Math.hypot(e.clientX - st.x0, e.clientY - st.y0) < 5) return;
      st.moved = true; f.classList.add('drag');
      fabPos = { x: e.clientX - st.dx, y: e.clientY - st.dy }; placeFab(); if (isOpen() && !panelPos) anchorPanel();
    });
    const end = () => {
      if (!st) return; const moved = st.moved; st = null; f.classList.remove('drag');
      if (moved) { const r = f.getBoundingClientRect(); fabPos = { x: Math.round(r.left), y: Math.round(r.top) }; gmSet('fab_pos', fabPos); }
      else { togglePanel(); setTimeout(layout, 20); }
    };
    f.addEventListener('pointerup', end); f.addEventListener('pointercancel', () => { st = null; f.classList.remove('drag'); });
    f.addEventListener('dblclick', e => { e.preventDefault(); });
    window.addEventListener('resize', () => { placeFab(); if (!panelPos && isOpen()) anchorPanel(); });
  })();
  function attach() {
    const txt = docs().map(d => d.body ? d.body.innerText : '').join(' ');
    // 법인카드 '정산' 화면(정산대상조회)과 그 팝업(정산(비용)·예산선택)에서만 표시
    // — 사용내역 리포트·담당자·카드보유현황 등 다른 법인카드 화면에서는 숨김
    const settleScreen = /법인카드\s*정산대상조회|전표입력사항|지출예산내역/.test(txt);
    const otherScreen = /사용내역\s*리포트|\[법인카드\]\s*담당자|카드보유현황/.test(txt) && !/정산대상조회/.test(txt);
    const on = settleScreen && !otherScreen;
    if (on && !host.isConnected) document.body.appendChild(host);
    if (on) layout();
    if (!on && host.isConnected) { if (isOpen()) closePanel(); host.remove(); }
  }
  new MutationObserver(() => { clearTimeout(obsT); obsT = setTimeout(() => { attach(); if (host.isConnected) { syncDept(); scanDeptPopup(); } if (host.isConnected && isOpen()) highlightBudget(); }, 400); })
    .observe(document.documentElement, { childList: true, subtree: true });
  showDbInfo(); renderOnboard(); attach();
})();
