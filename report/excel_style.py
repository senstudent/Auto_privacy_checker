"""통합 점검 결과를 이용하여 엑셀 보고서의 시트, 표, 차트 및 문서 서식을 구성합니다.

input 데이터 :
    report_summary.py에서 집계한 ReportSummary 객체를 전달받습니다.

        reference_date : 검사 기준일

        rules_version : 적용한 규칙 설정 파일의 버전

        files : 파일별 전체 행 수, 개인정보 탐지 및 최종 판정 집계 결과

        detections : 원본 파일 및 칼럼별 개인정보 탐지 결과

        by_type : 개인정보 종류별 탐지 건수 합계

        dates : 날짜 규칙별 점검 결과 및 최종 처리 판정

        rules : R01~R05 규칙별 점검 통계, 검토 기준 및 관련 법적 근거

        records : 원본 행별 파기 검토, 분리보관, 유지, 보류 판정 결과

        issues : 추가 확인이 필요한 기록과 권장 확인 사항

        review_records : 중복을 제거한 날짜 검토 대상 기록 수

        metrics : 전체 점검 결과를 요약한 주요 통계

        issue_counts : 판정 사유와 권장 확인 사항별 발생 건수

처리 내용 :
    보고서 번호와 생성 일시를 자동으로 생성하고 검사 기준일 및 규칙 버전을 표시합니다.

    각 시트의 제목, 글꼴, 배경색, 칼럼 너비, 행 높이, 정렬 및 숫자 서식을 설정합니다.

    파기 검토, 분리보관, 유지, 보류 판정에 따라 글자 색상을 구분합니다.

    개인정보 탐지 유형별 가로 막대그래프, 최종 판정 분포 도넛 차트,
    파일별 처리 결과 누적 막대그래프를 생성합니다.

    상세 데이터 확인을 위한 자동 필터, 틀 고정 및 시트 이동 링크를 설정합니다.

    담당자가 직접 작성할 수 있는 검토 의견란과 후속 조치 입력 영역을 구성하고
    확인 상태를 선택할 수 있도록 드롭다운 목록을 설정합니다.

    각 시트의 인쇄 방향, 용지 크기, 인쇄 영역 및 바닥글을 설정합니다.

output 데이터 :
    Workbook : 개인정보 처리실태 자체점검 결과보고서의 엑셀 객체를 반환합니다.

        01_점검결과 총괄 시트 : 보고서 정보, 점검 목적, 파일별 점검결과 총괄표,
            주요 통계, 개인정보 탐지 및 처리 판정 차트, 주요 확인 사항,
            작성자, 검토자 및 종합 검토 의견란을 구성합니다.

        02_점검대상 현황 시트 : 원본 파일별 행 수, 개인정보 탐지 건수,
            최종 판정 결과 및 파일별 누적 막대그래프를 구성합니다.

        03_개인정보 탐지 현황 시트 : 개인정보 종류별 탐지 건수와 원본 파일 및
            칼럼별 탐지 결과를 표시하고 탐지 건수에 데이터 막대 서식을 적용합니다.

        04_보유기간 점검 결과 시트 : R01~R05 규칙별 점검 통계와 개별 기록의
            날짜 판정 결과 및 최종 처리 판정을 표로 구성합니다.

        05_파기 및 분리보관 검토 시트 : 원본 행별 판정 결과, 판정 사유,
            적용 규칙, 기간 만료일, 보관예외사유 및 결과 파일 위치를 표시합니다.

        06_검토 및 조치관리 시트 : 추가 확인이 필요한 기록과 권장 확인 사항을 표시합니다.
            담당자, 조치 예정일, 확인 상태, 담당자 검토 의견, 조치 내용 및 증빙을
            직접 작성할 수 있도록 구성하고 적용 규칙에 관련 근거 시트 이동 링크를 설정합니다.

        07_점검기준 및 관련 근거 시트 : 적용 규칙별 점검 대상, 기준 날짜 칼럼,
            검토 시작 시점, 기준 기간, 조치 내용 및 관련 법적 근거를 표시합니다.

주의사항 :
    이 파일에서는 개인정보 탐지, 날짜 계산 및 파기 여부를 직접 판정하지 않습니다.
    report_summary.py에서 집계한 데이터를 이용하여 엑셀의 화면과 문서 서식만 구성합니다.
    생성된 Workbook 객체는 integrated_report.py에서 실제 엑셀 파일로 저장합니다.

"""

from datetime import datetime
from numbers import Number
from unicodedata import east_asian_width

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins

from report.report_summary import DECISIONS

NAVY, INK, MUTED = "112D46", "193D57", "506A81"
TEAL, BLUE, WHITE = "007F79", "2266AA", "FFFFFF"
PALE, STRIPE = "E7F1F6", "F3F7FA"
COLORS = dict(zip(DECISIONS, ["B83950", "7056AE", TEAL, "B15B10"]))
TABS = ["01_점검결과 총괄", "02_점검대상 현황", "03_개인정보 탐지 현황", "04_보유기간 점검 결과",
        "05_파기 및 분리보관 검토", "06_검토 및 조치관리", "07_점검기준 및 관련 근거"]


def cell(ws, row, col, value, bg=WHITE, color=INK, size=10, bold=False, align="left"):
    item = ws.cell(row, col, value)
    if isinstance(value, str):
        item.data_type = "s"  # 파일명이나 설명에 '='가 있어도 수식으로 실행하지 않는다.
    elif isinstance(value, Number):
        item.number_format = "#,##0"
    item.font = Font(name="맑은 고딕", size=size, bold=bold, color=color)
    item.fill = PatternFill("solid", fgColor=bg)
    item.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True,
                               indent=0 if align == "center" else 1)
    return item


def band(ws, row, start, end, *args, **kwargs):
    if end > start:
        ws.merge_cells(start_row=row, end_row=row, start_column=start, end_column=end)
    return cell(ws, row, start, *args, **kwargs)


def link(item, tab):
    item.hyperlink = Hyperlink(ref=item.coordinate, location=f"'{tab}'!A1", display=item.value)


def page(ws, widths, day, note, accent):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = accent
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3 if sum(widths) > 190 else ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=.28, right=.28, top=.4, bottom=.5, header=.2, footer=.2)
    ws.oddFooter.left.text = f"내부 검토용    /    {day}"
    ws.oddFooter.right.text = "&P  /  &N"
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for i, h in enumerate([23, 38, 29, 9], 1):
        ws.row_dimensions[i].height = h
    index = TABS.index(ws.title)
    end = len(widths)
    band(ws, 1, 1, end, f"AUTO PRIVACY CHECKER     /     {index+1:02}     /     검사 기준일  {day}",
         NAVY, "92DAD8", 10, True)
    if index:
        band(ws, 2, 1, end - 1, ws.title.split("_")[1], NAVY, WHITE, 18, True)
        link(cell(ws, 2, end, "결과 총괄", PALE, BLUE, 10, True, "center"), TABS[0])
    else:
        band(ws, 2, 1, end, "개인정보 보호 통합 점검 보고서", NAVY, WHITE, 20, True)
    band(ws, 3, 1, end, note, PALE, INK, 10)


def table(ws, start, frame, *, filters=True, fixed=1, height=24):
    for col, name in enumerate(frame.columns, 1):
        cell(ws, start, col, name, "244C69", WHITE, 10, True, "center")
    ws.row_dimensions[start].height = 32
    for i, values in enumerate(frame.itertuples(index=False, name=None), start + 1):
        lines = 1
        for j, value in enumerate(values, 1):
            width = ws.column_dimensions[get_column_letter(j)].width
            length = sum(2 if east_asian_width(c) in "WF" else 1 for c in str(value))
            lines = max(lines, int(length / max(6, width - 5)) + 1)
            color = COLORS.get(value)
            cell(ws, i, j, value, WHITE if (i-start)%2 else STRIPE, color or INK, 10,
                 bool(color), "right" if isinstance(value, Number) else "left")
        ws.row_dimensions[i].height = max(height, 17 * lines + 6)
    if filters:
        last = get_column_letter(len(frame.columns))
        ws.auto_filter.ref = f"A{start}:{last}{start+len(frame)}"
        ws.freeze_panes = ws.cell(start+1, fixed+1)
        ws.print_title_rows = f"1:{start}"
    if frame.empty:
        band(ws, start+1, 1, len(frame.columns), "해당 기록이 없습니다.", STRIPE, MUTED)
    return start + len(frame)


def file_chart(ws):
    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "bar", "stacked", 100
    chart.title = "파일별 최종 판정  (원본 행)"
    chart.width, chart.height = 24, 9
    chart.legend.position = "b"
    chart.add_data(Reference(ws, min_col=4, max_col=7, min_row=5, max_row=9), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=6, max_row=9))
    for series, (name, color) in zip(chart.series, COLORS.items()):
        series.tx = SeriesLabel(v=name)
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.noFill = True
    ws.add_chart(chart, "A12")


def details(book, data):
    _, files, hits, dates, records, issues, rules = book.worksheets
    day = data.reference_date
    page(files, [29, 14, 16, 16, 16, 14, 14, 32], day,
         "탐지 건수는 셀에서 발견한 유형별 횟수입니다. 오른쪽 네 판정의 합은 파일별 원본 행 수와 같습니다.", BLUE)
    table(files, 5, data.files)
    file_chart(files)
    files.print_area = "A1:H32"

    page(hits, [33, 30, 27, 21], day,
         "같은 셀의 전화번호 두 개는 한 건으로, 전화번호와 이메일은 각 한 건으로 셉니다.", TEAL)
    types = data.by_type.reset_index()
    last = table(hits, 5, types, filters=False)
    if len(types):
        hits.conditional_formatting.add(f"B6:B{last}", DataBarRule(start_type="num", start_value=0,
                                                                  end_type="max", color="6BC6C1"))
    band(hits, last+2, 1, 4, "파일 및 열별 탐지 내역    /    탐지 건수만으로 마스킹 성공 여부를 판단할 수 없습니다.", PALE)
    hits.row_dimensions[last+2].height = 26
    table(hits, last+3, data.detections)

    page(dates, [15, 19, 33, 17, 18, 18, 18, 17, 26, 17, 16, 16, 16], day,
         "주문에는 R02와 R03이 함께 적용될 수 있습니다. 날짜가 비어 점검하지 않은 행은 상단 ‘빈 날짜’에만 포함됩니다.", BLUE)
    columns = ["규칙 ID", "대상", "날짜 열", "점검", "검토 후보", "미도래", "날짜 이상", "빈 날짜"]
    last = table(dates, 5, data.rules[columns], filters=False)
    band(dates, last+2, 1, 8, "규칙별 상세 내역    /    검토 후보에는 사전 검토가 포함됩니다. 최종 판정은 ‘판정’ 열에서 확인하세요.", PALE)
    dates.row_dimensions[last+2].height = 25
    table(dates, last+3, data.dates, fixed=2)

    page(records, [16, 42, 25, 17, 14, 14, 14, 18, 17, 17, 31, 22, 35, 17], day,
         "원본은 보존됩니다. 파기 검토 행은 사본에서만 제외하며 실제 파기 완료 여부는 별도로 확인합니다.", "7056AE")
    table(records, 5, data.records, fixed=2)

    page(issues, [16, 41, 40, 16, 18, 18, 32, 32, 19, 22, 25, 17, 14, 14, 14, 16], day,
         "원본 행별로 한 번씩 집계합니다. D~H열은 담당자가 작성합니다. I열은 실제 점검에 쓰인 규칙이며 날짜가 누락되면 일부 규칙이 빠질 수 있습니다.", "A95612")
    actions = data.issues.copy()
    for index, name in enumerate(["담당자", "조치 예정일", "확인 상태", "담당자 검토 의견", "조치 내용 및 증빙"], 3):
        actions.insert(index, name, "")
    last = table(issues, 5, actions, fixed=2)
    if len(actions):
        status = DataValidation(type="list", formula1='"미확인,확인 중,추가 자료 요청,확인 완료"',
                                allow_blank=True, showErrorMessage=True)
        issues.add_data_validation(status)
        status.add(f"F6:F{last}")
        for row in issues.iter_rows(min_row=6, max_row=last, min_col=4, max_col=8):
            for item in row:
                item.fill = PatternFill("solid", fgColor="FFF6E4")
            row[1].number_format = "yyyy-mm-dd"
        for row in range(6, last+1):
            item = issues.cell(row, 9)
            if item.value:
                link(item, TABS[6])

    page(rules, [14, 33, 16, 17, 17, 33, 44, 59], day,
         "rules_application.json에 설정된 검토 기준입니다. R01은 처리기한, R02~R05는 보존기간입니다. 휴일 연장은 계산에 포함되지 않습니다.", TEAL)
    table(rules, 5, data.rules[["규칙 ID", "대상", "날짜 열", "검토 시작", "기준 기간", "조치", "근거", "비고"]], height=88)


def decision_table(ws, data):
    """각 행은 파일 하나, 오른쪽 네 판정의 합은 해당 파일의 원본 행 수다."""
    columns = ["원본 파일", "행 수", "탐지 건수", *DECISIONS]
    headers = ["점검대상 파일", "원본 행", "탐지 건수", *DECISIONS]
    for index, label in enumerate(headers):
        start = 1 if index == 0 else 3 + index*2
        band(ws, 11, start, 4 if index == 0 else start+1, label, PALE, INK, 10, True, "center")
    ws.row_dimensions[11].height = 22
    entries = list(data.files[columns].itertuples(index=False, name=None))
    entries.append(("합계", *(data.files[name].sum() for name in columns[1:])))
    for row, values in enumerate(entries, 12):
        total = row == 11 + len(entries)
        bg = INK if total else (WHITE if row%2 else STRIPE)
        band(ws, row, 1, 4, values[0], bg, WHITE if total else INK, 10, total)
        for i, count in enumerate(values[1:]):
            color = COLORS.get(columns[i+1], INK)
            band(ws, row, 5+i*2, 6+i*2, count, bg, WHITE if total else color, 10, total, "right")
        ws.row_dimensions[row].height = 21 if total else 19


def result_charts(ws, data):
    metrics = data.metrics
    band(ws, 20, 9, 16, "개인정보 탐지 순위   ·   셀 및 유형별 건수", PALE, INK, 10, True)
    band(ws, 20, 1, 8, "처리 판정별 구성   ·   원본 행 기준", PALE, INK, 10, True)
    ws.row_dimensions[20].height = 22
    for row in range(21, 29):
        ws.row_dimensions[row].height = 21
    if len(data.by_type):
        hits = ws.parent[TABS[2]]
        bar = BarChart()
        bar.type, bar.width, bar.height = "bar", 10.5, 5.7
        bar.legend = None
        bar.add_data(Reference(hits, min_col=2, min_row=6, max_row=5+len(data.by_type)))
        bar.set_categories(Reference(hits, min_col=1, min_row=6, max_row=5+len(data.by_type)))
        bar.series[0].graphicalProperties.solidFill = TEAL
        bar.y_axis.scaling.min = 0
        bar.x_axis.scaling.orientation = "maxMin"
        bar.y_axis.crosses = "max"
        ws.add_chart(bar, "I21")
    else:
        band(ws, 21, 9, 16, "탐지된 항목이 없습니다.", STRIPE)

    for i, name in enumerate(DECISIONS):
        row = 21 + i*2
        band(ws, row, 5, 6, name, STRIPE, COLORS[name], 10, True)
        band(ws, row, 7, 8, metrics[name], STRIPE, INK, 11, True, "right")
    if len(data.records):
        ring = DoughnutChart()
        ring.width, ring.height, ring.holeSize = 5.1, 5.6, 62
        ring.legend = None
        ring.add_data(Reference(ws, min_col=7, min_row=21, max_row=27))
        ring.set_categories(Reference(ws, min_col=5, min_row=21, max_row=27))
        for i, color in enumerate(COLORS.values()):
            point = DataPoint(idx=i*2)
            point.graphicalProperties.solidFill = color
            ring.series[0].data_points.append(point)
        ws.add_chart(ring, "A21")


def report_summary(ws, data, report_id, created):
    metrics = data.metrics
    purpose = "Ⅰ. 점검 개요    |    점검 목적    개인정보가 포함된 항목을 파악하고, 보유기간에 따른 파기 검토 및 분리보관 대상을 확인합니다."
    page(ws, [7.8]*16, data.reference_date, purpose, TEAL)
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToHeight = 1
    ws.print_area = "A1:P46"
    ws["A1"] = "개인정보 보호   /   자체점검                                                내부 검토용"
    ws["A2"] = "개인정보 처리실태 자체점검 결과보고서"
    headers = [
        ("보고서 번호", report_id, "검사 기준일", data.reference_date),
        ("생성 일시", created.strftime("%Y-%m-%d %H:%M:%S %z"), "규칙 버전", data.rules_version),
        ("점검 범위", "회원 · 주문 · 분쟁 · 광고", "적용 규칙", "R01 ~ R05   /   수신동의 제외"),
    ]
    for row, (left, value, right, detail) in enumerate(headers, 5):
        for col, label, text in [(1, left, value), (9, right, detail)]:
            band(ws, row, col, col+2, label, STRIPE, MUTED, 10, True)
            band(ws, row, col+3, col+7, text)
        ws.row_dimensions[row].height = 23

    for row, title in [(9, "Ⅱ. 점검결과 총괄"), (30, "Ⅲ. 주요 확인 사항 및 조치 방향"),
                       (37, "Ⅳ. 종합 검토 의견"), (44, "붙임    세부 점검 내역 및 판단기준")]:
        band(ws, row, 1, 16, title, NAVY, WHITE, 11, True)
        ws.row_dimensions[row].height = 25
        ws.row_dimensions[row-1].height = 8

    band(ws, 10, 1, 16, f"원본 {metrics['원본 파일']}개 파일의 {metrics['원본 행']:,}행을 점검했습니다. "
         f"파기 검토 대상은 {metrics[DECISIONS[0]]:,}행이며, 담당자가 확인할 기록은 {metrics['확인 필요']:,}행입니다.",
         WHITE, INK, 12, True)
    ws.row_dimensions[10].height = 32
    decision_table(ws, data)
    band(ws, 17, 1, 16, "※ 탐지 건수는 셀과 개인정보 유형별로 셉니다. 파기 검토 행은 사본에서만 제외하며, 원본 파기 여부는 별도 확인이 필요합니다.",
         WHITE, MUTED, 9)
    ws.row_dimensions[17].height = 22
    checks = [("날짜 규칙 점검", "건"), ("검토 후보", "건"), ("검토 대상 행", "행"), ("날짜 이상", "건")]
    for i, (key, unit) in enumerate(checks):
        col = 1 + i*4
        bg = STRIPE if i%2 else PALE
        label = {"검토 후보": "규칙별 검토 후보", "검토 대상 행": "중복 제외 검토 기록"}.get(key, key)
        band(ws, 18, col, col+3, label, bg, MUTED, 10, True, "center")
        item = band(ws, 19, col, col+3, metrics[key], bg, TEAL, 14, True, "center")
        item.number_format = f'#,##0"{unit}"'
    ws.row_dimensions[18].height = 19
    ws.row_dimensions[19].height = 24
    result_charts(ws, data)

    band(ws, 31, 1, 7, "주요 사유  ·  건수 상위 3개", PALE, INK, 10, True)
    band(ws, 31, 8, 9, "행 수", PALE, INK, 10, True, "center")
    band(ws, 31, 10, 16, "권장 확인 사항", PALE, INK, 10, True)
    ws.row_dimensions[31].height = 21
    for row in range(32, 35):
        ws.row_dimensions[row].height = 35
    for row, ((reason, action), count) in enumerate(data.issue_counts.head(3).items(), 32):
        band(ws, row, 1, 7, reason, STRIPE)
        band(ws, row, 8, 9, count, PALE, COLORS[DECISIONS[-1]], 11, True, "center")
        band(ws, row, 10, 16, action, STRIPE)
    if data.issues.empty:
        band(ws, 32, 1, 16, "보류 또는 날짜 이상으로 확인할 기록이 없습니다.", STRIPE)
    band(ws, 35, 1, 11, "발생 건수 순으로 표시합니다. 개별 기록의 판단기준과 조치 내용은 06번에서 확인하세요.", WHITE, MUTED)
    link(band(ws, 35, 12, 16, "06   조치 목록 보기  →", PALE, BLUE, 10, True, "center"), TABS[5])
    ws.row_dimensions[35].height = 33

    for col, label in [(1, "작성자"), (9, "검토자")]:
        band(ws, 38, col, col+2, label, PALE, INK, 10, True)
        band(ws, 38, col+3, col+7, "", "FFF6E4")
    ws.row_dimensions[38].height = 24
    ws.merge_cells("A39:P41")
    cell(ws, 39, 1, "", "FFF9EE")
    band(ws, 42, 1, 16, "연한 노란색 칸에 의견을 작성한 뒤 별도 사본으로 저장하세요. 같은 경로에 다시 생성하면 작성 내용이 교체됩니다.",
         WHITE, MUTED, 9)
    ws.row_dimensions[42].height = 21
    for i, tab in enumerate(TABS[1:]):
        row, col = 45 + i//3, (1, 6, 11)[i%3]
        link(band(ws, row, col, col+4+(i%3==2), tab.replace("_", "   "),
                  PALE if i%2 == 0 else STRIPE, BLUE, 10, True, "center"), tab)
        ws.row_dimensions[row].height = 24


def make_workbook(summary):
    book = Workbook()
    created = datetime.now().astimezone()
    report_id = created.strftime("APC-%Y%m%d-%H%M%S-%f")
    book.properties.identifier = report_id
    book.properties.title = "개인정보 처리실태 자체점검 결과보고서"
    book.active.title = TABS[0]
    for tab in TABS[1:]:
        book.create_sheet(tab)
    details(book, summary)
    report_summary(book.active, summary, report_id, created)
    for ws in book:
        ws.oddFooter.center.text = report_id
    return book
