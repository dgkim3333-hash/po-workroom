"""퍼징(속성 시험): 고객 이름 ↔ 고객표 글자 맞추기(short_name · _contains). 가짜 이름만 쓴다."""
import string

from hypothesis import HealthCheck, example, given, settings
from hypothesis import strategies as st

from workroom.customers import _contains, _norm, plain_name, short_from_english, short_name

FUZZ = settings(max_examples=800, deadline=None, derandomize=True, suppress_health_check=[HealthCheck.too_slow])

_NAME_CHARS = string.ascii_letters + string.digits + " .,&()-_/'㈜" + "에이씨엠이주식회사공장한국"
_name = st.text(alphabet=st.one_of(st.sampled_from(_NAME_CHARS), st.characters()), max_size=30)
_ascii_word = st.text(alphabet=string.ascii_lowercase + string.digits, min_size=1, max_size=6)
_short = st.text(alphabet=string.ascii_uppercase, min_size=1, max_size=5)


def _oracle_contains(name: str, key: str) -> bool:
    """_contains 의 문서 그대로 따로 구현: 영문 글자는 앞에 [a-z0-9], (끝이 영문자 · 숫자면) 뒤에 [a-z] 가 붙으면 안 됨."""
    if not key.isascii():
        return key in name
    start = 0
    while True:
        at = name.find(key, start)
        if at < 0:
            return False
        before = name[at - 1] if at > 0 else ""
        after = name[at + len(key)] if at + len(key) < len(name) else ""
        ok_before = not (key[:1].isalnum() and before and before in string.ascii_lowercase + string.digits)
        ok_after = not (key[-1:].isalnum() and after and after in string.ascii_lowercase)
        if ok_before and ok_after:
            return True
        start = at + 1


@FUZZ
@given(_name, st.one_of(_name, _ascii_word))
@example("ACME Co., Ltd.Korea", "acme co., ltd.")
@example("TASK Corp", "sk")
@example("ACME2공장", "acme")
@example("ACME1", "acme")
def test_contains_matches_documented_rule(name, key):
    n, k = _norm(name), _norm(key)
    if not k:
        return
    assert _contains(n, k) == _oracle_contains(n, k)


@FUZZ
@given(st.lists(st.tuples(st.one_of(_name, _ascii_word), _short), max_size=6), _name, st.randoms(use_true_random=False))
def test_short_name_deterministic_and_order_free(rows, customer, rnd):
    table = [(_norm(k), s) for k, s in rows if _norm(k)]
    first = short_name(table, customer)
    assert short_name(table, customer) == first
    shuffled = list(table)
    rnd.shuffle(shuffled)
    assert short_name(shuffled, customer) == first
    if first is not None:
        hits = [k for k, s in table if _oracle_contains(_norm(customer), k)]
        assert hits and first in {s for k, s in table if k in hits}
        assert max(len(k) for k in hits) == max(len(k) for k, s in table if s == first and k in hits)


@FUZZ
@given(st.text(alphabet=string.ascii_letters + string.digits + " .,-&", min_size=1, max_size=25), _ascii_word, _short)
def test_short_name_case_insensitive_ascii(customer, key, short):
    table = [(_norm(key), short)]
    a = short_name(table, customer)
    assert short_name(table, customer.upper()) == a
    assert short_name(table, customer.lower()) == a
    assert short_name(table, customer.swapcase()) == a


@FUZZ
@given(st.text(alphabet=string.ascii_lowercase + string.digits, min_size=1, max_size=3), _ascii_word,
       st.text(alphabet=string.ascii_lowercase, min_size=1, max_size=3))
def test_ascii_key_never_inside_longer_word(left, key, right):
    name = left + key + right   # 앞에 영문자 · 숫자, 뒤에 영문자가 붙은 낱말 안
    expected = _oracle_contains(name, key)   # 다른 자리에 경계가 맞는 key 가 우연히 있을 때만 True
    assert _contains(name, key) == expected
    if key not in (left + key + right)[:len(left)] + (left + key + right)[len(left) + len(key):] and \
            name.count(key) == 1:
        assert not _contains(name, key)


@FUZZ
@given(_name)
def test_name_helpers_never_raise_and_are_stable(name):
    s = short_from_english(name)
    assert short_from_english(s) == s
    p = plain_name(name)
    assert plain_name(p) == p
    assert "(주)" not in p and "㈜" not in p
