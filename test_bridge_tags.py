import httpx
import json
from bridge_tags import CORE, ROOT, classify, save


def test_evidence():
    row = {"abstractNote": "AI assessment in vocational education"}
    sample = dict(scope="direct", tags=["Assessment", "Unknown", "Research Gap"], core=True,
                  quote=row["abstractNote"], reason="נימוק")
    def generate(prompt):
        return json.dumps(sample)
    assert classify(row, [], generate)[0] == ["Assessment", CORE]
    assert not classify({}, [], generate)[0]
    sample["scope"] = "background"
    assert CORE not in classify(row, [], generate)[0]
    sample["quote"] = "fabricated evidence"
    assert not classify(row, [], generate)[0]


def test_save():
    tags = [{"tag":"Existing","type":1},{"tag":"assessment"}]
    def respond(r):
        p = r.url.path
        if p.endswith("current"):
            return httpx.Response(200,json={"access":{"user":{"write":True}}})
        if p.endswith("collections"):
            return httpx.Response(200,json=[{"key":ROOT,"data":{}}])
        if r.method == "PATCH":
            assert p.endswith("/A") and r.headers["If-Unmodified-Since-Version"] == "3"
            assert json.loads(r.content) == {"tags":tags + [{"tag":CORE}]}
            tags.append({"tag":CORE})
            return httpx.Response(204)
        return httpx.Response(200,json={"version":3,"data":{"collections":[ROOT if p.endswith("/A") else "X"],"tags":tags}})
    with httpx.Client(base_url="https://api.zotero.org/users/1/",transport=httpx.MockTransport(respond)) as api:
        result = save(api, {"A":[CORE,"Assessment"], "B":[CORE]})
        assert CORE in result["A"] and "דילוג" in result["B"]
        assert save(api, {"A":[CORE]})["A"] == "כבר קיים"
