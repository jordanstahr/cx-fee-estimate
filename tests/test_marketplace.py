import json

def test_plugin_registered():
    mp = json.load(open(".claude-plugin/marketplace.json", encoding="utf-8"))
    names = {p["name"] for p in mp["plugins"]}
    assert "cx-fee-estimate" in names
