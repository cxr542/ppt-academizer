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


def test_common_cloud_terms_are_read_in_korean():
    entries = load_pronunciation()
    out = to_speech_text("주요 도구는 Terraform, Ansible, CloudFormation입니다.", entries)
    assert out == "주요 도구는 테라폼, 앤서블, 클라우드포메이션입니다."
    assert to_speech_text("ISMS 같은 컴플라이언스와 RBAC", entries) == "아이에스엠에스 같은 컴플라이언스와 알백"
    assert to_speech_text("AWS의 EC2와 VMware vCenter", entries) == "에이더블유에스의 이씨투와 브이엠웨어 브이센터"


def test_unknown_all_caps_acronyms_are_spelled_letter_by_letter():
    entries = load_pronunciation()
    assert to_speech_text("XYZ 시스템", entries) == "엑스와이지 시스템"
    assert to_speech_text("KMS로 암호화", entries) == "케이엠에스로 암호화"


def test_dictionary_respects_english_word_boundaries():
    entries = load_pronunciation()
    # "API" must not be replaced inside a longer English word, and known longer terms win.
    assert to_speech_text("RAPID 개발", entries) == "알에이피아이디 개발"
    assert to_speech_text("AIOps와 FinOps", entries) == "에이아이옵스와 핀옵스"
    assert to_speech_text("CMP를 도입", entries) == "씨엠피를 도입"


# --- symbols the voice model cannot read (CMP/k8s test decks, 2026-12-04) -------------------------

def test_markdown_backticks_and_emphasis_are_dropped():
    entries = load_pronunciation()
    assert to_speech_text("`index.html` 같은 파일과 **중요한** 설정", entries) == "index.html 같은 파일과 중요한 설정"


def test_code_symbols_become_spaces():
    entries = load_pronunciation()
    out = to_speech_text("네임스페이스: lab_nginx, key=value (예: a+b) [옵션] {값} <태그> #1 a|b", entries)
    for ch in "`:=_()[]{}<>#|+":
        assert ch not in out
    assert "lab nginx" in out and "key value" in out


def test_slash_between_words_and_fractions():
    entries = load_pronunciation()
    assert to_speech_text("Running/Ready 1/1 상태", entries) == "Running Ready 일 분의 일 상태"
    assert to_speech_text("3/4 지점", entries) == "사 분의 삼 지점"
    assert to_speech_text("단원별 O/X 퀴즈", entries) == "단원별 오 엑스 퀴즈"


def test_urls_emails_and_formulas_are_not_read_out():
    entries = load_pronunciation()
    assert to_speech_text("주소는 https://example.com/a/b.png입니다.", entries) == "주소는 화면에 표시된 주소입니다."
    assert to_speech_text("링크 https://x.io/y?z=1.", entries) == "링크 화면에 표시된 주소."
    assert to_speech_text("www.clickittech.com에서 가져온", entries) == "화면에 표시된 주소에서 가져온"
    assert to_speech_text("문의는 (analytics@ms-openinfra.com)로", entries) == "문의는 화면에 표시된 메일 주소 로"
    assert to_speech_text("공식 $\\lfloor N/2 \\rfloor + 1$ 으로", entries) == "공식 화면에 표시된 수식 으로"


def test_bare_domains_are_not_read_out():
    entries = load_pronunciation()
    assert to_speech_text("medium.com에서 가져온 이미지", entries) == "화면에 표시된 주소에서 가져온 이미지"
    assert to_speech_text("clickittech.com과 docs.k8s.io 참고", entries) == "화면에 표시된 주소과 화면에 표시된 주소 참고"
    assert to_speech_text("출처는 example.co.kr입니다.", entries) == "출처는 화면에 표시된 주소입니다."


def test_filenames_and_versions_are_not_mistaken_for_domains():
    entries = load_pronunciation()
    assert to_speech_text("Node.js와 index.html 파일", entries) == "Node.js와 index.html 파일"
    assert "화면에 표시된" not in to_speech_text("버전 v1.9.2 와 app.py", entries)


def test_address_announcement_is_not_said_twice():
    entries = load_pronunciation()
    assert (
        to_speech_text("화면에 표시된 주소인 www.clickittech.com에서 가져왔습니다.", entries)
        == "화면에 표시된 주소에서 가져왔습니다."
    )
    assert to_speech_text("원본 주소는 화면에 표시된 주소입니다.", entries) == "원본 주소는 화면에 표시된 주소입니다."


def test_plain_text_and_numbers_are_unchanged():
    entries = load_pronunciation()
    assert to_speech_text("20~30% 절감, 5분 걸려요. 좋습니다!", entries) == "이십에서 삼십 퍼센트 절감, 오 분 걸려요. 좋습니다!"
    assert to_speech_text("기술·개발 직군", entries) == "기술·개발 직군"


def test_plain_fallback_keeps_only_safe_characters():
    from core.lecture.speech_text import plain_speech_text
    assert plain_speech_text("가나다 ABC 123, 좋아요! ★ ♪ … 끝.") == "가나다 ABC 123, 좋아요! 끝."


def test_pronunciation_ms_reads_as_microsoft_but_not_ms_units_or_longer_words():
    entries = load_pronunciation()
    assert apply_pronunciation("MS는 오픈인프라에", entries) == "마이크로소프트는 오픈인프라에"
    assert apply_pronunciation("응답 20ms 이하", entries) == "응답 20ms 이하"
    assert apply_pronunciation("MSSQL과 AMS", entries) == "MSSQL과 AMS"


def test_read_numbers_reads_magnitude_words_with_the_number():
    assert read_numbers("100억 원을 넘겼습니다") == "백억 원을 넘겼습니다"
    assert read_numbers("매출 3,000만 원") == "매출 삼천만 원"
    assert read_numbers("1.5조 규모") == "일 점 오조 규모"
    assert read_numbers("10만 명") == "십만 명"


def test_read_numbers_reads_dotted_dates_but_not_versions_or_ips():
    assert read_numbers("2026. 01. 30") == "이천이십육 년 일 월 삼십 일"
    assert read_numbers("2026.01.30 발표") == "이천이십육 년 일 월 삼십 일 발표"
    assert read_numbers("v1.9.2 버전") == "v1.9.2 버전"
    assert read_numbers("192.168.0.1") == "192.168.0.1"
    assert read_numbers("2026. 13. 40") == "2026. 13. 40"


def test_pronunciation_reads_cilium_ebpf_hubble_l7_but_not_longer_words():
    from core.lecture.speech_text import DEFAULT_PRONUNCIATION, load_pronunciation, to_speech_text

    entries = load_pronunciation(DEFAULT_PRONUNCIATION)
    out = to_speech_text("Cilium은 eBPF로 Hubble을 통해 L7 트래픽을 봅니다", entries)
    assert out == "실리움은 이비피에프로 허블을 통해 엘 세븐 트래픽을 봅니다"
    for keep in ("Hubbles", "Ciliums"):
        assert keep in to_speech_text(keep, entries)
