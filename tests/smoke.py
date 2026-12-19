"""Quick checks for office.py on the fake fixtures. No Word or PowerPoint needed.

    python -X utf8 tests/smoke.py

Makes fixtures in tests/out/smoke/, runs map/text/build/scan/props, and checks
the results. Prints PASS or the first failure.
"""

import json
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
OFFICE = HERE.parent / "skills" / "apply" / "scripts" / "office.py"
OUT = HERE / "out" / "smoke"


def run(*args, ok=True):
    r = subprocess.run([sys.executable, "-X", "utf8", str(OFFICE), *map(str, args)],
                       capture_output=True, text=True, encoding="utf-8", cwd=OUT)
    if ok and r.returncode != 0:
        raise SystemExit(f"FAIL: office.py {' '.join(map(str, args))}\n{r.stdout}{r.stderr}")
    if not ok and r.returncode == 0:
        raise SystemExit(f"FAIL (should have failed): office.py {' '.join(map(str, args))}\n{r.stdout}")
    return r.stdout


def check(cond, msg):
    if not cond:
        raise SystemExit(f"FAIL: {msg}")


def plan(name, ops):
    p = OUT / name
    p.write_text(json.dumps({"ops": ops}, ensure_ascii=False), encoding="utf-8")
    return p.name


def main():
    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir(parents=True)
    subprocess.run([sys.executable, "-X", "utf8", str(HERE / "make_fixtures.py"), str(OUT)], check=True, capture_output=True)

    for f in ["이력서_Master.docx", "이력서_예시커머스.docx", "이력서_샘플랩.docx", "포트폴리오_Master.pptx"]:
        run("map", f)
        run("map", f, "--json")
        run("text", f)
    check("[글상자:" in run("map", "이력서_샘플랩.docx"), "text box content shown in map")

    # docx paragraphs: delete, move, replace across runs, insert, keep
    p = plan("p1.json", [
        {"op": "delete", "from": "10", "to": "13", "expect": "샘플랩"},
        {"op": "move", "from": "4", "to": "4", "before": "3"},
        {"op": "replace", "at": "3", "old": "구축: 부서마다", "new": "구축: 부서별"},
        {"op": "insert_after", "at": "8", "like": "8", "lines": ["코호트 분석: 가입 월별 잔존율 추적"]},
        {"op": "keep", "from": "6", "to": "9"},
    ])
    run("build", "이력서_Master.docx", "a.docx", p)
    t = run("text", "a.docx")
    check("샘플랩" not in t, "deleted block gone")
    check(t.index("실험 설계 및 효과 검증") < t.index("지표 체계 설계"), "move worked")
    check("구축: 부서별 다른" in t, "replace across runs")
    check("코호트 분석: 가입 월별 잔존율 추적" in t, "insert_after")
    run("build", "이력서_Master.docx", "a.docx", p, ok=False)  # exists, no --overwrite
    run("build", "이력서_Master.docx", "a.docx", p, "--overwrite")
    check(any((OUT / "backup").glob("a_*.docx")), "backup made before overwrite")
    run("build", "이력서_Master.docx", "b.docx", plan("bad1.json", [{"op": "delete", "from": "10", "to": "13", "expect": "없는말"}]), ok=False)
    run("build", "이력서_Master.docx", "b.docx", plan("bad2.json", [{"op": "replace", "at": "9", "old": "시간", "new": "X"}]), ok=False)
    check(not (OUT / "b.docx").exists(), "failed build writes nothing")

    # ops aimed at a deleted place must fail, not lose text silently
    run("build", "이력서_Master.docx", "c.docx", plan("bad3.json", [
        {"op": "delete", "from": "10", "to": "13"},
        {"op": "move", "from": "14", "to": "15", "before": "11"}]), ok=False)
    run("build", "이력서_Master.docx", "c.docx", plan("bad4.json", [
        {"op": "delete", "from": "10", "to": "13"},
        {"op": "replace", "at": "12", "old": "가격", "new": "요금"}]), ok=False)
    check(not (OUT / "c.docx").exists(), "nothing written after failed ops")

    # insert_after keeps a bold label and a plain body
    import docx as _docx
    out = _docx.Document(str(OUT / "a.docx"))
    para = [p for p in out.paragraphs if p.text.startswith("코호트 분석")][0]
    runs = [(r.text, bool(r.bold)) for r in para.runs]
    check(runs == [("코호트 분석: 가입 월별 잔존율 추적", False)], f"plain like stays plain {runs}")
    run("build", "이력서_Master.docx", "lb.docx", plan("lb.json", [
        {"op": "insert_after", "at": "4", "like": "3", "lines": ["데이터 품질 관리: 지표 정의서 검수"]}]))
    para = [p for p in _docx.Document(str(OUT / "lb.docx")).paragraphs if p.text.startswith("데이터 품질")][0]
    runs = [(r.text, bool(r.bold)) for r in para.runs]
    check(runs == [("데이터 품질 관리: ", True), ("지표 정의서 검수", False)], f"bold label kept, body plain {runs}")

    # a hand-edited build result is not overwritten without --force
    d2 = _docx.Document(str(OUT / "a.docx")); d2.add_paragraph("직접 고친 줄"); d2.save(str(OUT / "a.docx"))
    run("build", "이력서_Master.docx", "a.docx", p, "--overwrite", ok=False)
    run("build", "이력서_Master.docx", "a.docx", p, "--overwrite", "--force")

    # docx tables
    run("build", "이력서_예시커머스.docx", "t.docx", plan("p2.json", [
        {"op": "replace", "at": "3/r1c2/p1", "old": "4.1%p", "new": "4.1%p(6개월)"},
        {"op": "insert_after", "at": "3/r1c2/p1", "lines": ["코호트 분석 체계 구축"]},
        {"op": "replace", "at": "0/r2c1/p0", "old": None, "new": "새 소개 문장"},
    ]))
    run("build", "이력서_예시커머스.docx", "t2.docx", plan("rm.json", [
        {"op": "remove", "at": "3/r1c2/p1", "expect": "재구매"},
        {"op": "remove", "at": "3/r2c0/p0", "expect": "샘플랩"}]))
    t2 = run("text", "t2.docx")
    check("재구매 분석으로" not in t2 and "주문 데이터 마트 구축" in t2 and "샘플랩" not in t2, "remove cell paragraphs")
    run("build", "포트폴리오_Master.pptx", "rm.pptx", plan("rm2.json", [
        {"op": "remove", "at": "s5/#3/p2", "expect": "성과"}]))
    check("성과: 재구매율" not in run("text", "rm.pptx"), "remove pptx paragraph")
    t = run("text", "t.docx")
    check("4.1%p(6개월)" in t and "코호트 분석 체계 구축" in t and "새 소개 문장" in t, "table cell edits")

    # pptx
    p3 = plan("p3.json", [
        {"op": "delete", "slides": [6]},
        {"op": "move", "slide": 4, "before": 2},
        {"op": "move", "slide": 5, "before": 2},
        {"op": "replace", "at": "s2/#4/r1c2/p0", "old": "6시간에서 1시간", "new": "83% 단축", "expect": "리포트"},
        {"op": "insert_after", "at": "s5/#3/p2", "lines": ["추가 줄"]},
    ])
    run("build", "포트폴리오_Master.pptx", "pf.pptx", p3)
    t = run("text", "pf.pptx")
    check("구독 가격 실험" not in t, "slide deleted")
    check(t.index("사례 2") < t.index("사례 1"), "slide moved")
    check("83% 단축" in t and "추가 줄" in t, "pptx text edits")

    run("build", "포트폴리오_Master.pptx", "pf2.pptx", plan("bad5.json", [
        {"op": "delete", "slides": [6], "expect": "없는말"}]), ok=False)
    run("build", "포트폴리오_Master.pptx", "pf2.pptx", plan("bad6.json", [
        {"op": "delete", "slides": [3]},
        {"op": "replace", "at": "s3/#3/p0", "old": "문제", "new": "과제"}]), ok=False)

    # a company form: empty cells are listed and can be filled
    m = run("map", "지정양식_가람페이.docx")
    check("| 1/r0c1/p0 | 칸 문단 |  |  | 빈 칸 |" in m, "empty form cell listed")
    run("build", "지정양식_가람페이.docx", "form.docx", plan("form.json", [
        {"op": "replace", "at": "1/r0c1/p0", "old": None, "new": "한예시"},
        {"op": "replace", "at": "1/r4c1/p0", "old": None, "new": "재구매율 4.1%p 상승"},
        {"op": "insert_after", "at": "1/r4c1/p0", "like": "1/r4c0/p0", "lines": ["리포트 작성 시간 83% 단축"]},
        {"op": "replace", "at": "4/r0c0/p0", "old": None, "new": "자기소개 첫 문단"}]))
    t = run("text", "form.docx")
    check("한예시" in t and "재구매율 4.1%p 상승" in t and "83% 단축" in t and "자기소개 첫 문단" in t, "form cells filled")
    (OUT / "answers.md").write_text("# 입력본\n> 메모\n## 자기소개\n데이터로 일합니다.\n둘째 줄\n## 빈 칸\n", encoding="utf-8")
    c = run("count", "answers.md")
    check("| 자기소개 | 15 | 12 | 26 |" in c, f"count {c}")

    # props and scan; props must not count as a hand edit
    run("props", "pf.pptx", "--title", "한예시 포트폴리오", "--author", "한예시")
    s = run("scan", "pf.pptx", "Master", "샘플랩")
    check("[없음] Master" in s and "[없음] 샘플랩" in s, "scan: no Master, no deleted company")
    run("build", "포트폴리오_Master.pptx", "pf.pptx", p3, "--overwrite")
    check("[없음] X" in run("scan", "이력서_Master.docx", "X"), "ascii word boundary (X inside Excel)")
    check("[있음] 샘플랩" in run("scan", "이력서_샘플랩.docx", "샘플랩"), "scan finds words")
    print("PASS")


if __name__ == "__main__":
    main()
