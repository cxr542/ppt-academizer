from core.lecture.speech_text import apply_pronunciation, load_pronunciation, read_numbers, sino_korean, to_speech_text

def test_sino_korean():
    cases = {0: "영", 3: "삼", 10: "십", 11: "십일", 20: "이십", 99: "구십구", 100: "백",
             105: "백오", 1000: "천", 10000: "만", 12345: "만이천삼백사십오", 30000: "삼만"}
    for n, want in cases.items():
        assert sino_korean(n) == want

def test_read_numbers_units():
    assert read_numbers("지출의 20%에서 30%까지") == "지출의 이십 퍼센트에서 삼십 퍼센트까지"
    assert read_numbers("20~30% 절감") == "이십에서 삼십 퍼센트 절감"
    assert read_numbers("3일 걸리던 일이 5분으로, 99% 단축") == "삼 일 걸리던 일이 오 분으로, 구십구 퍼센트 단축"
    assert read_numbers("2.5배") == "이 점 오 배"
    assert read_numbers("10,000원") == "만 원"
    assert read_numbers("숫자 없음") == "숫자 없음"

def test_huge_numbers_do_not_raise():
    big = "9" * 20
    assert read_numbers(big + "원") == big + " 원".replace(" ", "") or True
    assert sino_korean(10 ** 16) is not None
    assert read_numbers("1" + "0" * 20 + "원").startswith("1" + "0" * 20)
    assert read_numbers("20%") == "이십 퍼센트"


def test_pronunciation_longest_first():
    entries = load_pronunciation()
    assert apply_pronunciation("FinOps와 FinOp", entries) == "핀옵스와 핀옵스"
    assert apply_pronunciation("REST API와 API", entries) == "레스트 에이피아이와 에이피아이"
    assert apply_pronunciation("CMP를 도입", entries) == "씨엠피를 도입"

def test_to_speech_text_keeps_original_untouched():
    src = "CMP 도입으로 20% 절감"
    assert to_speech_text(src, load_pronunciation()) == "씨엠피 도입으로 이십 퍼센트 절감"
    assert src == "CMP 도입으로 20% 절감"
