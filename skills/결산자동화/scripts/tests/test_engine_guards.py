# -*- coding: utf-8 -*-
"""Claude 가 원본을 엔진 모양으로 바꿔 넣을 때 엔진이 조용히 틀리던 빈틈 네 가지(2026-12-17).

1 모르는 통장 라벨(빈칸 포함)은 분개 없이 빠졌다 → 분개 전에 멈춘다. 규칙 건수는 실제 처리 라벨만 센다
2 기준표를 빼면 가상 회사(profile_sample)로 돌았다 → 멈추고 지정하라고 알린다
3 거래처마스터의 임시 코드를 진짜 코드와 구분 못했다 → 비고 '임시' 면 '확인 필요' 로 알린다
4 미분류 '왜 미분류인가' 가 모든 줄에 같은 문장이었다 → 통장 '사유' 열이 있으면 그 값을 쓴다
"""
import os, sys, json, types

import openpyxl
import pytest

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import close_engine as CE
import profile_sample
from test_verification_integrity import 돌리기, 업로드쓰기, 성한_매출

은행_헤더 = ["거래일시", "계좌별칭", "입금", "출금", "적요", "거래구분", "계정 라벨", "거래처 라벨"]


def _xlsx(path, head, body):
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(head)
    for r in body:
        ws.append(r)
    wb.save(path)


def raw쓰기(d, bank, bank_head=은행_헤더):
    """엔진이 도는 가장 작은 raw 폴더. 4월 매출 한 건과 그 회수, 통장 행은 인자로 준다."""
    _xlsx(d / "00_전기이월분개장.xlsx", ["일자", "구분", "계정코드", "계정", "차변", "대변", "거래처", "적요"],
          [["2026-03-31", "전기이월", 103, "보통예금", 1000000, 0, None, "이월"],
           ["2026-03-31", "전기이월", 331, "자본금", 0, 1000000, None, "이월"]])
    _xlsx(d / "05_세금계산서.xlsx", ["작성일자", "매출매입", "과세유형", "거래처상호", "거래처사업자번호",
                                   "대표품목", "공급가액", "세액", "합계금액", "입금예정일"],
          [["2026-04-10", "매출", "일반", "스마트리테일", "1088612345", "밀키트 도매", 100000, 10000, 110000, None]])
    _xlsx(d / "03_은행거래내역.xlsx", bank_head, bank)
    _xlsx(d / "04_카드승인내역.xlsx", ["승인일시", "카드사", "카드번호", "가맹점명", "업종", "사업자번호",
                                     "승인금액", "취소금액"], [])
    _xlsx(d / "02_급여대장.xlsx", ["귀속월"] + [f"c{i}" for i in range(14)], [])
    _xlsx(d / "거래처마스터.xlsx", ["거래처코드", "거래처명", "구분", "사업자(주민)등록번호", "비고"],
          [["00103", "스마트리테일", "매출처", "1088612345", None]])
    return str(d)


회수 = ["2026-04-25", "주거래", 110000, None, "매출대금", "입금", "매출채권회수", "스마트리테일"]


def _P(**kw):
    P = types.SimpleNamespace(**{k: getattr(profile_sample, k) for k in dir(profile_sample)
                                 if not k.startswith("_")})
    for k, v in kw.items():
        setattr(P, k, v)
    return P


# ── 1) 모르는 통장 라벨 ─────────────────────────────────────
@pytest.mark.parametrize("라벨, 보일말", [("잡비", "'잡비'"), (None, "(빈칸)"), ("", "(빈칸)"),
                                       (" 매입", "' 매입'")])
def test_모르는_라벨과_빈칸은_분개_전에_멈춘다(tmp_path, 라벨, 보일말):
    bank = [회수, ["2026-04-26", "주거래", None, 5000, "뭔가", "출금", 라벨, "누군가"]]
    eng = CE.Engine(raw쓰기(tmp_path, bank), "2026Q2", _P())
    with pytest.raises(CE.라벨오류) as e:
        eng.run()
    msg = str(e.value)
    assert f"3행 {보일말}" in msg, msg          # 엑셀 줄 번호(머리줄이 1행)
    assert "쓸 수 있는 라벨" in msg and "매출채권회수" in msg and "임차료" in msg, msg
    assert eng.J == []                           # 분개를 하나도 만들지 않았다


def test_미분류는_가계정이_있을_때만_쓸_수_있다(tmp_path):
    bank = [회수, ["2026-04-26", "주거래", None, 5000, "뭔가", "출금", "미분류", "누군가"]]
    with pytest.raises(CE.라벨오류, match="미분류_계정"):
        CE.Engine(raw쓰기(tmp_path, bank), "2026Q2", _P()).run()


def test_라벨_분류는_엔진이_실제로_분개하는_것과_같다():
    P = _P(은행라벨_규칙={"차입금상환": {}}, 미분류_계정={"출금": (134, "가지급금"), "입금": (257, "가수금")})
    k = lambda lab, 적요="": CE.bank_label_kind(("2026-04-01", "", 0, 1, 적요, "", lab, ""), P)
    for lab in ("매출채권회수", "신용카드대금", "4대보험", "보험료", "세금과공과", "이자비용",
                "이자수익", "부가세납부", "차입금상환"):
        assert k(lab) == "분개", lab
    assert k("매입", "상품매입대금 결제") == "분개"
    assert k("매입", "경비 이체") == "다른원천"      # 세금계산서 경비 지급 전표가 닫는다
    assert k("급여") == "다른원천" and k("임차료") == "다른원천"   # 급여대장 · 기준표 BANK_SKIP
    assert k("미분류") == "미분류"
    assert k("자본금") is None and k(None) is None and k(3) is None


def test_run_close_규칙_건수는_실제_처리_라벨만_센다(tmp_path):
    (tmp_path / "raw").mkdir()
    raw = raw쓰기(tmp_path / "raw",
                  [회수,["2026-04-20", "주거래", None, 5500, "임차료", "출금", "임차료", "역삼빌딩관리"]])
    code, out = 돌리기("run_close.py", [raw, str(tmp_path / "out"), "2026Q2", "profile_sample"])
    assert code == 0, out
    assert "통장 2건 = 규칙 2(통장 분개 1 · 다른 원천이 처리 1) + 미분류 0 (합계 일치)" in out, out


def test_run_close_모르는_라벨이면_멈추고_행과_라벨을_알린다(tmp_path):
    (tmp_path / "raw").mkdir()
    raw = raw쓰기(tmp_path / "raw", [회수, ["2026-04-26", "주거래", None, 5000, "뭔가", "출금", "잡비", "x"]])
    code, out = 돌리기("run_close.py", [raw, str(tmp_path / "out"), "2026Q2", "profile_sample"])
    assert code != 0 and "[멈춤]" in out and "3행 '잡비'" in out and "Traceback" not in out, out
    assert not (tmp_path / "out" / "결산확정_2026Q2.xlsx").exists()


# ── 2) 기준표 기본값 ─────────────────────────────────────────
@pytest.mark.parametrize("script", ["run_close.py", "build_docx.py", "review_items.py"])
def test_기준표를_빼면_멈춘다(tmp_path, script):
    (tmp_path / "raw").mkdir()
    raw = raw쓰기(tmp_path / "raw", [회수])
    code, out = 돌리기(script, [raw, str(tmp_path / "out"), "2026Q2"])
    assert code != 0 and "회사 기준표를 지정하라" in out and "profile_sample 을 명시" in out, out
    assert not (tmp_path / "out" / "결산확정_2026Q2.xlsx").exists()


def test_profile_sample_을_명시하면_돌고_가상_회사라고_알린다(tmp_path):
    (tmp_path / "raw").mkdir()
    raw = raw쓰기(tmp_path / "raw", [회수])
    code, out = 돌리기("run_close.py", [raw, str(tmp_path / "out"), "2026Q2", "profile_sample"])
    assert code == 0 and "[주의] 가상 회사 기준표 profile_sample" in out, out


# ── 3) 임시 거래처 코드 ──────────────────────────────────────
외상매입_임시 = [6, 15, 3, 251, "외상매입금", "00901", "새거래처", "상품매입대금 결제", 5000, None]
보통예금 = [6, 15, 4, 103, "보통예금", None, "새거래처", "상품매입대금 결제", None, 5000]


def 마스터(d, 비고):
    p = d / "거래처마스터.xlsx"
    _xlsx(p, ["거래처코드", "거래처명", "구분", "사업자(주민)등록번호", "비고"],
          [["00901", "새거래처", "매입처", None, 비고], ["00101", "거래처00101", "매입처", None, None]])
    return str(p)


def test_임시_거래처_코드는_FAIL_이_아니라_확인_필요다(tmp_path):
    업로드쓰기(tmp_path, [외상매입_임시, 보통예금], [성한_매출])
    code, out = 돌리기("verify_upload.py", [str(tmp_path), "2026-06", "profile_sample", 마스터(tmp_path, "임시")])
    assert code == 0, out
    assert "확인 필요: 임시 거래처 코드 1개(더존 등록 코드와 대조 후 올릴 것): 00901 '새거래처'" in out, out
    d = json.load(open(tmp_path / "_검증_업로드_2026-06.json", encoding="utf-8"))
    assert d["임시거래처코드"] == ["00901"] and d["pass"]
    assert any(m.startswith("확인 필요: 임시 거래처 코드 1개") for m in d["확인"])

    # 확인사항 문서가 읽는 두 길(⑥ 검증 결과 표, ①-2 확인 항목)에 그 항목이 실린다
    import build_docx, review_items
    rows = [(이름, m) for 이름, dd in build_docx.검증결과(str(tmp_path), "2026-06") for m in dd.get("확인", [])]
    assert any("임시 거래처 코드" in m for _, m in rows)
    eng = types.SimpleNamespace(P=types.SimpleNamespace(), dropped={}, unclassified_rows=[], card=[],
                                party_miss={}, _by_period=lambda v: v)
    items = review_items.collect(eng, str(tmp_path), "2026-06")
    assert any(it["구분"] == "업로드 사전검증 확인" and "임시 거래처 코드" in it["내용"] for it in items)


def test_임시_표시가_없으면_알리지_않는다(tmp_path):
    업로드쓰기(tmp_path, [외상매입_임시, 보통예금], [성한_매출])
    code, out = 돌리기("verify_upload.py", [str(tmp_path), "2026-06", "profile_sample", 마스터(tmp_path, None)])
    assert code == 0 and "임시 거래처 코드" not in out, out


# ── 4) 미분류 사유 ──────────────────────────────────────────
가계정 = {"출금": (134, "가지급금"), "입금": (257, "가수금")}


def test_사유_열이_있으면_그_값을_쓴다(tmp_path):
    head = 은행_헤더 + ["사유"]
    bank = [회수 + [None],
            ["2026-04-26", "주거래", None, 5000, "이체 공구", "출금", "미분류", "x", "전기에 없던 공구 구입, 증빙 없음"],
            ["2026-04-27", "주거래", None, 7000, "이체", "출금", "미분류", "x", None]]
    eng = CE.Engine(raw쓰기(tmp_path, bank, head), "2026Q2", _P(미분류_계정=가계정)).run()
    assert [r[5] for r in eng.unclassified_rows] == [
        "전기에 없던 공구 구입, 증빙 없음", "전기에 없던 거래이고 적요가 성격을 설명하지 않는다"]


def test_사유_열이_없는_기존_자료는_그대로_돈다(tmp_path):
    bank = [회수, ["2026-04-26", "주거래", None, 5000, "이체", "출금", "미분류", "x"]]
    eng = CE.Engine(raw쓰기(tmp_path, bank), "2026Q2", _P(미분류_계정=가계정)).run()
    assert eng.unclassified_rows == [["2026-04-26", "주거래", "출금", 5000, "이체",
                                      "전기에 없던 거래이고 적요가 성격을 설명하지 않는다"]]
    # 미분류 출금은 가지급금으로 분개됐다
    assert any(l["code"] == 134 and l["debit"] == 5000 for l in eng.J)
