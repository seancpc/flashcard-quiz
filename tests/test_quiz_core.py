import json
import subprocess
from pathlib import Path

CORE = Path(__file__).resolve().parent.parent / "quiz-core.js"


def run_core(expr):
    script = f"const C = require({json.dumps(str(CORE))});\nprocess.stdout.write(JSON.stringify({expr}));"
    out = subprocess.run(["node", "-e", script], capture_output=True, text=True, encoding="utf-8", check=True)
    return json.loads(out.stdout)


def bank(nums):
    return json.dumps([{"qNum": n, "question": f"Q{n}"} for n in nums])


def test_ac1_random_mode_keeps_subquestions_consecutive_and_ordered():
    nums = ["1", "19-1", "2", "19-3", "3", "19-2", "4", "20-2", "20-1", "5"]
    for seed in range(30):
        expr = (
            f"(() => {{ let s = {seed + 1}; const rng = () => (s = (s * 16807) % 2147483647) / 2147483647;"
            f" return C.orderQuestions({bank(nums)}, 'random', rng).map(q => q.qNum); }})()"
        )
        got = run_core(expr)
        assert sorted(got) == sorted(nums)
        i = got.index("19-1")
        assert got[i:i + 3] == ["19-1", "19-2", "19-3"]
        j = got.index("20-1")
        assert got[j:j + 2] == ["20-1", "20-2"]


def test_ac2_sequential_mode_groups_at_first_appearance_sorted_by_sub():
    got = run_core(f"C.orderQuestions({bank(['19-2', '5', '19-1'])}, 'sequential').map(q => q.qNum)")
    assert got == ["19-1", "19-2", "5"]


def test_ac3_previous_subquestions_only_earlier_siblings():
    nums = ["5", "19-1", "19-2", "19-3", "6"]
    prev = run_core(f"C.previousSubquestions({bank(nums)}, 3).map(q => q.qNum)")
    assert prev == ["19-1", "19-2"]
    first = run_core(f"C.previousSubquestions({bank(nums)}, 1).map(q => q.qNum)")
    assert first == []
    plain = run_core(f"C.previousSubquestions({bank(nums)}, 4).map(q => q.qNum)")
    assert plain == []


def test_ac5_wrong_subquestion_brings_whole_group():
    pool = bank(["5", "19-1", "19-2", "19-3", "6", "7"])
    expr = (
        f"(() => {{ const pool = {pool};"
        " const wrong = [pool[3], pool[5]];"
        " return C.withWholeGroups(wrong, pool).map(q => q.qNum); })()"
    )
    got = run_core(expr)
    assert sorted(got) == ["19-1", "19-2", "19-3", "7"]
    assert len(got) == 4


def test_ac6_invalid_question_numbers_are_reported_with_excel_row():
    rows = (
        "[['題號','題目'], [31,'a'], ['31-1','b'], [' 32-4 ','c'],"
        " [new Date(2026,0,31),'d'], ['31－2','e'], ['', 'f'], ['31-x','g'], [], ['33','h']]"
    )
    got = run_core(f"C.findInvalidQNums({rows}, 0, 1)")
    assert [g["row"] for g in got] == [5, 6, 7, 8]
    assert got[1]["value"] == "31－2"
    assert got[2]["value"] == ""


def test_ac7_sample_sheet_covers_all_types_and_a_subquestion_group():
    rows = run_core("C.toSheetRows(C.SAMPLE_QUESTIONS)")
    header, body = rows[0], rows[1:]
    assert header[:2] == ["題號", "題目"]
    assert {"正確答案", "題型", "解釋", "選項A", "選項H"} <= set(header)
    types = {r[header.index("題型")] for r in body}
    assert types == {"single", "multi", "tf", "order"}
    nums = [r[0] for r in body]
    subs = [n for n in nums if "-" in n]
    assert len(subs) >= 2 and len({n.split("-")[0] for n in subs}) == 1
    assert run_core(f"C.findInvalidQNums({json.dumps(rows, ensure_ascii=False)}, 0, 1)") == []


def test_ac6_all_valid_question_numbers_pass():
    rows = "[['題號','題目'], [1,'a'], ['31-1','b'], ['31-2','c']]"
    assert run_core(f"C.findInvalidQNums({rows}, 0, 1)") == []


# ===== 考試模式 =====
def exam_run(steps):
    return run_core(f"(() => {{ {steps} }})()")


def test_ac1_exam_time_per_question_accumulates_and_sums_to_total():
    got = exam_run(
        "const c = C.createExamClock(3, null, 1000);"
        " C.examSwitch(c, 1, 4000);"   # 第 0 題 3 秒
        " C.examSwitch(c, 0, 9000);"   # 第 1 題 5 秒
        " C.examSwitch(c, 2, 11000);"  # 回到第 0 題再 2 秒
        " return C.examFinish(c, 18000);"  # 第 2 題 7 秒
    )
    assert got["spent"] == [5000, 5000, 7000]
    assert got["totalMs"] == 17000 == sum(got["spent"])


def test_ac2_exam_grading_unanswered_counts_wrong():
    got = exam_run(
        "return ["
        " C.gradeSelection('single', ['B'], ['B']),"
        " C.gradeSelection('multi', ['A','C'], ['C','A']),"
        " C.gradeSelection('order', ['B','A','C'], ['A','B','C']),"
        " C.gradeSelection('single', ['B'], []),"
        " C.summarizeExam([{answered:true, correct:true}, {answered:true, correct:false}, {answered:false, correct:false}])"
        "];"
    )
    assert got[:4] == [True, True, False, False]
    assert got[4] == {"total": 3, "correct": 1, "wrong": 1, "unanswered": 1}


def test_ac3_exam_countdown_clamps_and_expires():
    got = exam_run(
        "const c = C.createExamClock(2, 60000, 0);"
        " const r = [C.examRemaining(c, 15000), C.examRemaining(c, 90000)];"
        " const f = C.examFinish(c, 90000);"
        " return [r, f.totalMs, C.examRemaining(C.createExamClock(1, null, 0), 5000)];"
    )
    assert got[0] == [45000, 0]
    assert got[1] == 60000
    assert got[2] is None


# ===== 練習計時與解析篩選 =====
def test_ac1_practice_time_counts_until_submit_and_sums():
    got = run_core(
        "[C.practiceElapsed(1000, 4500), C.practiceElapsed(5000, 4000),"
        " C.sumTimes([{ms: 3500}, {ms: 1200}, {ms: 0}])]"
    )
    assert got == [3500, 0, 4700]


def test_ac2_review_filter_all_or_wrong_keeps_order():
    items = json.dumps([
        {"qNum": "1", "userCorrect": True},
        {"qNum": "2", "userCorrect": False},
        {"qNum": "3", "userCorrect": False, "answered": False},
        {"qNum": "4", "userCorrect": True},
    ])
    got = run_core(
        f"[C.filterReview({items}, 'all').map(i => i.qNum), C.filterReview({items}, 'wrong').map(i => i.qNum)]"
    )
    assert got == [["1", "2", "3", "4"], ["2", "3"]]
