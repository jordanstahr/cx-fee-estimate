import pick_office

def test_nearest_office_is_omaha_for_st_joseph():
    o = pick_office.nearest_office(39.7675, -94.8467)   # St. Joseph, MO
    assert o["key"] == "omaha"
    assert round(o["distance_mi"]) <= 130   # true great-circle ~118 mi

def test_short_drive_recommends_drive_no_prompt():
    o = pick_office.nearest_office(39.7675, -94.8467)
    rec = pick_office.travel_recommendation(o, (39.7675, -94.8467))
    assert rec["mode"] == "drive"
    assert rec["expense_inputs"]["E141_flights"] == 0
    assert rec["prompt"] is False

def test_far_trip_with_airports_flags_prompt():
    o = pick_office.nearest_office(26.12, -80.14)        # near Ft Lauderdale
    rec = pick_office.travel_recommendation(o, (47.6, -122.3))  # Seattle
    assert rec["mode"] in ("fly", "ambiguous")
    assert rec["prompt"] is True

def test_default_office_used_when_not_materially_closer():
    office = pick_office.choose_office(39.7675, -94.8467)   # St. Joseph, MO
    assert office["key"] == "omaha"
    assert office["office_prompt"] is False

def test_prompts_when_another_office_materially_closer():
    office = pick_office.choose_office(39.74, -104.99)   # near Denver, CO
    assert office["key"] == "denver"
    assert office["office_prompt"] is True
