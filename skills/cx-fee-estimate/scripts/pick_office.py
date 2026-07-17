"""Office selection + travel-mode reasoning.

Design (spec docs/specs/2026-07-07-cx-fee-estimate-design.md §6):
- Default origin office is Omaha (`offices.yaml`'s `default` key). Only switch to a different
  office when it is *materially* closer to the project (>= 100 mi closer than the default);
  otherwise Omaha is used silently.
- Travel mode (drive/fly) is reasoned from distance bands as a first cut. The bands decide
  whether the recommendation is confident enough to apply silently or needs the user to
  confirm. In the ambiguous/long-haul cases the real drive-vs-fly call also depends on airport
  proximity at both ends, which this script does NOT compute -- that's a human judgment made
  when the orchestrator surfaces the prompt. `nearest_airport` in offices.yaml is reference
  metadata for that judgment call, not an input to any formula here.
"""
import math, argparse, json
import cfg

MATERIAL_MILES = 100  # default office must be at least this much farther than nearest to switch

def _haversine_mi(a, b):
    R = 3958.8
    (lat1, lon1), (lat2, lon2) = a, b
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1); dl = math.radians(lon2 - lon1)
    h = math.sin(dphi/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*R*math.asin(math.sqrt(h))

def nearest_office(lat, lon):
    offices = cfg.load("offices")["offices"]
    best = min(offices, key=lambda o: _haversine_mi((o["lat"], o["lon"]), (lat, lon)))
    d = _haversine_mi((best["lat"], best["lon"]), (lat, lon))
    return {**best, "distance_mi": d}

def choose_office(lat, lon):
    """Pick the origin office: default (Omaha) unless another office is materially closer.

    Returns the chosen office dict plus distance_mi (chosen office -> project), office_prompt
    (True if the orchestrator should confirm the office with the user), and reason.
    """
    config = cfg.load("offices")
    offices = config["offices"]
    default_key = config["default"]
    default_office = next(o for o in offices if o["key"] == default_key)

    nearest = nearest_office(lat, lon)
    default_distance = _haversine_mi((default_office["lat"], default_office["lon"]), (lat, lon))

    if nearest["key"] == default_key or (default_distance - nearest["distance_mi"]) < MATERIAL_MILES:
        chosen = default_office
        distance_mi = default_distance
        office_prompt = False
        reason = f"{default_office['name']} (default) serves this project; no office is materially closer"
    else:
        chosen = nearest
        distance_mi = nearest["distance_mi"]
        office_prompt = True
        delta = default_distance - nearest["distance_mi"]
        reason = (f"nearest office {nearest['name']} is {delta:.0f} mi closer than "
                  f"{default_office['name']} — confirm which office serves this project")

    return {**chosen, "distance_mi": distance_mi, "office_prompt": office_prompt, "reason": reason}

def travel_recommendation(office, project_latlon):
    d = _haversine_mi((office["lat"], office["lon"]), project_latlon)
    # Distance bands are a first-cut recommendation and decide whether to prompt; they are not
    # the final drive-vs-fly answer. The ambiguous and long-haul bands both set prompt=True so
    # the orchestrator confirms the mode with the user, who factors in airport proximity at both
    # ends (see module docstring) -- something this function does not have enough data to judge.
    if d <= 250:
        mode, prompt, reason = "drive", False, f"{d:.0f} mi drivable from {office['name']}"
    elif d >= 500:
        mode, prompt, reason = "fly", True, f"{d:.0f} mi from {office['name']}; fly (confirm trips/nights)"
    else:
        mode, prompt, reason = "ambiguous", True, f"{d:.0f} mi from {office['name']}; drive vs fly depends on airport proximity"
    drive = mode == "drive"
    # round-trip DRIVING miles: great-circle underestimates road distance, so apply a
    # ~1.2 road-circuity factor (e.g. Omaha->St. Joseph ~118 gc -> ~280 rt road miles),
    # rounded to the nearest 10.
    rt_mi = round(d * 2 * 1.2 / 10) * 10 or 10
    expense = {
        "F140_miles": rt_mi if drive else 0, "E140_flights": 0 if drive else 1,
        "F141_miles": rt_mi if drive else 0, "E141_flights": 0 if drive else 1,
        "H141_site_days": 3, "I141_nights": 2 if (not drive or d > 120) else 1,
    }
    return {"mode": mode, "distance_mi": d, "reason": reason,
            "office": office["name"], "expense_inputs": expense, "prompt": prompt}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lat", type=float, required=True)
    ap.add_argument("--lon", type=float, required=True)
    a = ap.parse_args()
    office = choose_office(a.lat, a.lon)
    travel = travel_recommendation(office, (a.lat, a.lon))
    result = {"office_selection": office, "travel": travel}
    print(json.dumps(result, indent=2))

if __name__ == "__main__":
    main()
