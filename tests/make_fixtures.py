"""Make fake resumes and a fake portfolio for testing career-docs.

    python -X utf8 make_fixtures.py <output folder>

Everything here is invented: the person, the companies, the numbers.
Three resume shapes (paragraphs, a table layout, a text box) and one portfolio.
"""

import sys
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt
import pptx
from pptx.util import Inches, Pt as PPt

NAME = "한예시"


def bullet(d, text, bold_part=None):
    p = d.add_paragraph(style="List Bullet")
    if bold_part and text.startswith(bold_part):
        r = p.add_run(bold_part)
        r.bold = True
        p.add_run(text[len(bold_part):])
    else:
        p.add_run(text)
    return p


def paragraph_resume(path: Path):
    d = docx.Document()
    d.core_properties.title = "Master 이력서"
    d.core_properties.author = NAME
    d.add_heading(NAME, 0)
    d.add_paragraph("데이터로 운영의 병목을 찾고 고치는 6년 차 데이터 분석가입니다.")
    d.add_heading("핵심 역량", 1)
    bullet(d, "지표 체계 설계 및 대시보드 구축: 부서마다 다른 지표 정의를 하나로 정리", "지표 체계 설계 및 대시보드 구축")
    bullet(d, "실험 설계 및 효과 검증: 쿠폰·푸시 A/B 테스트 설계와 결과 해석", "실험 설계 및 효과 검증")
    d.add_heading("경력", 1)
    d.add_heading("예시커머스 (2022.03 - 현재) | 데이터 분석가", 2)
    bullet(d, "주문 데이터 마트 구축: 주문·회원·상품 테이블을 일 단위로 집계하는 마트 설계")
    bullet(d, "재구매 분석: 첫 구매 뒤 30일 안 재구매 고객의 공통 행동 분석")
    bullet(d, "성과 : 재구매율 4.1%p 상승, 주간 리포트 작성 시간 6시간에서 1시간으로 단축")
    d.add_heading("샘플랩 (2019.07 - 2022.02) | 사업 분석 담당", 2)
    bullet(d, "월간 매출 리포트: 지점별 매출과 객단가를 매월 정리해 경영진에 보고")
    bullet(d, "가격 실험: 구독 요금 두 가지 안의 전환율 비교")
    bullet(d, "성과 : 구독 전환율 2.3%p 상승")
    d.add_heading("스킬", 1)
    d.add_paragraph("SQL(BigQuery), Tableau, Excel, Python(pandas)")
    d.add_heading("학력", 1)
    d.add_paragraph("가상대학교 통계학과 졸업 (2019)")
    d.save(path)


def table_resume(path: Path):
    d = docx.Document()
    d.core_properties.title = "이력서_예시커머스"
    d.core_properties.author = NAME
    t = d.add_table(rows=3, cols=2)
    t.style = "Table Grid"
    t.cell(0, 0).text = "이름"
    t.cell(0, 1).text = NAME
    t.cell(1, 0).text = "연락처"
    t.cell(1, 1).text = "010-0000-0000 / example@example.com"
    t.cell(2, 0).text = "소개"
    t.cell(2, 1).text = "데이터로 운영의 병목을 찾고 고치는 데이터 분석가입니다."
    d.add_paragraph("")
    d.add_paragraph("경력")
    t2 = d.add_table(rows=3, cols=3)
    t2.style = "Table Grid"
    hdr = ["회사", "기간", "한 일"]
    for c, h in enumerate(hdr):
        t2.cell(0, c).text = h
    t2.cell(1, 0).text = "예시커머스"
    t2.cell(1, 1).text = "2022.03 - 현재"
    c = t2.cell(1, 2)
    c.text = "주문 데이터 마트 구축"
    c.add_paragraph("재구매 분석으로 재구매율 4.1%p 상승")
    t2.cell(2, 0).text = "샘플랩"
    t2.cell(2, 1).text = "2019.07 - 2022.02"
    c = t2.cell(2, 2)
    c.text = "월간 매출 리포트 작성"
    c.add_paragraph("가격 실험으로 구독 전환율 2.3%p 상승")
    d.add_paragraph("스킬: SQL(BigQuery), Tableau, Excel")
    d.save(path)


TEXTBOX = (
    '<w:p %s><w:r><w:pict><v:shape style="width:300pt;height:40pt" stroked="t">'
    '<v:textbox><w:txbxContent><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:txbxContent></v:textbox>'
    "</v:shape></w:pict></w:r></w:p>"
)


def textbox_resume(path: Path):
    d = docx.Document()
    d.core_properties.title = "이력서_샘플랩"
    d.core_properties.author = NAME
    d.add_heading(NAME, 0)
    tb = parse_xml(TEXTBOX % (nsdecls("w") + ' xmlns:v="urn:schemas-microsoft-com:vml"', "데이터 분석가 | 6년 차 | SQL · Tableau"))
    d.element.body.insert(len(d.element.body) - 1, tb)
    d.add_heading("경력", 1)
    d.add_paragraph("샘플랩 (2019.07 - 2022.02) 사업 분석 담당")
    bullet(d, "가격 실험: 구독 요금 두 가지 안의 전환율 비교")
    bullet(d, "성과 : 구독 전환율 2.3%p 상승")
    d.add_paragraph("예시커머스 (2022.03 - 현재) 데이터 분석가")
    bullet(d, "재구매 분석: 첫 구매 뒤 30일 안 재구매 고객의 공통 행동 분석")
    d.save(path)


def portfolio(path: Path):
    prs = pptx.Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.title = "Master 포트폴리오"
    prs.core_properties.author = NAME
    blank = prs.slide_layouts[5]  # title only

    def slide(title, lines):
        s = prs.slides.add_slide(blank)
        s.shapes.title.text = title
        box = s.shapes.add_textbox(Inches(0.6), Inches(1.6), Inches(12), Inches(4.5))
        tf = box.text_frame
        tf.text = lines[0]
        for ln in lines[1:]:
            tf.add_paragraph().text = ln
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = PPt(18)
        return s

    slide(f"{NAME} 포트폴리오", ["데이터 분석가", "2026"])
    s = slide("사례 1. 주문 데이터 마트 구축", ["대상: 예시커머스 주문 데이터", "기간: 2022.03 - 2022.09", "역할: 설계 및 구축 전담"])
    rows, cols = 4, 3
    tbl = s.shapes.add_table(rows, cols, Inches(0.6), Inches(4.2), Inches(12), Inches(2)).table
    for c, h in enumerate(["문제 정의", "해결 방안", "성과"]):
        tbl.cell(0, c).text = h
    tbl.cell(1, 0).text = "부서마다 다른 주문 집계 기준"
    tbl.cell(1, 1).text = "일 단위 주문 마트 설계"
    tbl.cell(1, 2).text = "리포트 작성 시간 6시간에서 1시간"
    slide("1. 일 단위 주문 마트 설계", ["문제 정의: 부서마다 다른 주문 집계 기준", "해결 방안: 주문·회원·상품을 묶는 일 단위 마트"])
    slide("사례 2. 재구매 분석", ["대상: 예시커머스 첫 구매 고객", "기간: 2023.01 - 2023.04", "역할: 분석 전담"])
    slide("1. 첫 구매 뒤 30일 행동 비교", ["문제 정의: 재구매율 정체", "해결 방안: 재구매 고객의 공통 행동 찾기", "성과: 재구매율 4.1%p 상승"])
    slide("사례 3. 구독 가격 실험", ["대상: 샘플랩 구독 요금", "기간: 2021.05 - 2021.08", "역할: 실험 설계와 결과 정리"])
    prs.save(path)


def company_form(path: Path):
    """A company's own application form: a label column and empty answer cells."""
    d = docx.Document()
    d.add_heading("입사지원서 (가람페이)", 1)
    t = d.add_table(rows=5, cols=2)
    t.style = "Table Grid"
    for r, label in enumerate(["성명", "지원 분야", "최근 경력(회사 / 기간)", "보유 기술", "주요 성과"]):
        t.cell(r, 0).text = label
    d.add_paragraph("")
    d.add_paragraph("자기소개 (공백 포함 500자 이내)")
    t2 = d.add_table(rows=1, cols=1)
    t2.style = "Table Grid"
    d.save(path)


def main():
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "fixtures")
    out.mkdir(parents=True, exist_ok=True)
    paragraph_resume(out / "이력서_Master.docx")
    table_resume(out / "이력서_예시커머스.docx")
    textbox_resume(out / "이력서_샘플랩.docx")
    portfolio(out / "포트폴리오_Master.pptx")
    company_form(out / "지정양식_가람페이.docx")
    print(f"만듦: {out}")


if __name__ == "__main__":
    main()
