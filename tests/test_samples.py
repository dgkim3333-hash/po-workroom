from workroom.records import fingerprint
from workroom.samples import EXPECTED, make_samples


def test_make_samples_creates_five_pdfs(tmp_path):
    paths = make_samples(tmp_path / "out")
    assert len(paths) == 5
    assert all(p.read_bytes().startswith(b"%PDF") for p in paths)
    assert len({fingerprint(p) for p in paths}) == 5


def test_expected_table_covers_samples(tmp_path):
    names = {p.name for p in make_samples(tmp_path)}
    assert set(EXPECTED) == names
    assert sorted(EXPECTED.values()).count("성공") == 2
    assert sorted(EXPECTED.values()).count("확인필요") == 3


def test_datacenter_sample_spans_two_pages(tmp_path):
    paths = {p.name: p for p in make_samples(tmp_path)}
    data = paths["ACME_Datacenter_ADC-77-0412.pdf"].read_bytes()
    assert data.count(b"/Type /Page\n") + data.count(b"/Type /Page ") + data.count(b"/Type /Page>") >= 2 \
        or data.count(b"/Page ") >= 2
