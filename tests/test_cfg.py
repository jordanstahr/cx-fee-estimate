import cfg

def test_equipment_rows_unique_and_keyed():
    rows = cfg.equipment_rows()
    row_nums = [r["row"] for r in rows]
    assert len(row_nums) == len(set(row_nums)), "duplicate row numbers"
    assert all(r.get("key") for r in rows), "every mapped row needs a key"

def test_offices_has_seven_with_coords():
    off = cfg.load("offices")
    assert off["default"] == "omaha"
    assert len(off["offices"]) == 7
    assert all("lat" in o and "lon" in o for o in off["offices"])

def test_known_keys_present():
    keys = set(cfg.equipment_by_key())
    for k in ["rtu_existing", "exhaust_fan", "plumbing_fixtures", "tab_air_systems"]:
        assert k in keys
