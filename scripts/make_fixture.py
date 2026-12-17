"""Builds scripts/fixtures/multi.hwpx from the app's sample HWPX: several articles, a 비고 column, a 별표 heading,
an article spread over two rows and blue marks in only some articles. Example text, not real law."""
import re, sys, zipfile
from pathlib import Path
from xml.sax.saxutils import escape

here = Path(__file__).resolve().parent / 'fixtures'
src = zipfile.ZipFile(here / 'sample.hwpx')
section = src.read('Contents/section0.xml').decode('utf-8')

def cell(row, col, paras):
    ps = ''
    for runs in paras:
        rs = ''.join('<hp:run charPrIDRef="%s"><hp:t>%s</hp:t></hp:run>' % ('53' if blue else '40', escape(text)) for text, blue in runs)
        ps += '<hp:p paraPrIDRef="30" styleIDRef="0">%s</hp:p>' % rs
    return ('<hp:tc><hp:subList>%s</hp:subList><hp:cellAddr colAddr="%d" rowAddr="%d"/><hp:cellSpan colSpan="1" rowSpan="1"/></hp:tc>' % (ps, col, row))
N = lambda t: [(t, False)]
rows = [
    [[N('현      행')], [N('개   정   안')], [N('비 고')]],
    [[N('제1조(목적) 이 규칙은 시험법에서 위임한 사항을 정한다.')], [N('제1조(목적) (현행과 같음)')], [N('검토의견: 변경 없음')]],
    [[N('제2조(검사) ① 관리주체는 매년 1회 검사를 받아야 한다.')], [[('제2조(검사) ① ---------- ', False), ('6개월마다', True), (' ----------.', False)]], [N('')]],
    [[N('② 검사 결과는 시장에게 보고한다.')], [[('② ---------- ', False), ('7일 이내에', True), (' ----------.', False)]], [N('')]],
    [[N('[별표 1] 시설기준(제3조 관련)')], [N('[별표 1] 시설기준(제3조 관련)')], [N('')]],
    [[N('1. 작업장은 환기시설을 갖출 것')], [N('1. (현행과 같음)')], [N('')]],
    [[N('2. 창고는 50제곱미터 이상일 것')], [[('2. 창고는 ', False), ('30제곱미터', True), (' 이상일 것', False)]], [N('')]],
]
body = ''.join('<hp:tr>%s</hp:tr>' % ''.join(cell(r, c, paras) for c, paras in enumerate(row)) for r, row in enumerate(rows))
table = '<hp:tbl id="1000000099" rowCnt="%d" colCnt="3">%s</hp:tbl>' % (len(rows), body)
# Replace the sample's comparison table (the second table) with this one.
tables = [m for m in re.finditer(r'<hp:tbl\b.*?</hp:tbl>', section, re.S)]
section = section[:tables[1].start()] + table + section[tables[1].end():]
with zipfile.ZipFile(here / 'multi.hwpx', 'w') as out:
    for info in src.infolist():
        data = section.encode('utf-8') if info.filename == 'Contents/section0.xml' else src.read(info.filename)
        out.writestr(info, data, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
print('wrote', here / 'multi.hwpx')
