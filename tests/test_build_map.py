import build_map as bm

def test_spec_sections_found():
    secs = bm.spec_sections("tests/fixtures/mini_manual.pdf")
    codes = {s["code"] for s in secs}
    assert "230800" in codes and "220800" in codes

def test_disciplines_from_sections():
    secs = [{"code":"230800","page":1},{"code":"220800","page":2}]
    d = bm.disciplines(secs)
    assert "hvac" in d and "plumbing" in d
