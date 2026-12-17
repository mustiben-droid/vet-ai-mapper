import json
import httpx
from bridge_sort import ROOT, PENDING, apply, suggest, targets

def test_rules():
    hits = suggest({"title":"Germany and the Netherlands","tags":["Singapore"]})
    assert len(hits)==4
    assert PENDING in suggest({"title":"CAD"})
    assert "Israel" in suggest({}, "Israel "*4)

def test_additive():
    folders={ROOT:{"name":"Research"},"SG":{"name":"סינגפור","parentCollection":ROOT}}
    items={"A":[ROOT,"OTHER"],"B":["OTHER"]}
    def handler(r):
        path=r.url.path
        if path=="/collections":
            if r.method=="GET":
                return httpx.Response(200,json=[dict(key=k,data=v) for k,v in folders.items()])
            folders["DE"]=json.loads(r.content)[0]
            return httpx.Response(200,json={"successful":{"0":{"key":"DE"}}})
        old=items[path.split("/")[-1]]
        if r.method=="PATCH":
            assert r.headers["If-Unmodified-Since-Version"]=="5"
            old[:]=json.loads(r.content)["collections"]
            return httpx.Response(204)
        return httpx.Response(200,json={"version":5,"data":{"collections":old}})
    with httpx.Client(base_url="https://example.test",transport=httpx.MockTransport(handler)) as api:
        changes={"A":["Singapore","Germany"],"B":["Israel"]}
        assert apply(api,targets(folders),changes)==(1,1)
        assert apply(api,targets(folders),changes)==(0,1)
        assert items=={"A":[ROOT,"OTHER","DE","SG"],"B":["OTHER"]}
        assert len(folders)==3
