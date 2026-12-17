from unittest.mock import Mock, patch
import httpx
from bridge_import import ROOT
from bridge_audit import audit, complete, fetch, readable
from research_bridge import catalog

def test_boundary():
    folders = {ROOT:dict(name="VET"), "X":dict(name="Thesis"),
               "SG":dict(name="Singapore",parentCollection=ROOT),
               "B":dict(name="Books",parentCollection="SG")}
    client = Mock()
    client.everything.side_effect=lambda x:x
    client.collection_items_top.side_effect=lambda k:[dict(key="A",data=dict(itemType="report",collections=["X","B"]))]
    row=catalog(client,folders,[ROOT],True)["A"]
    assert row["countries"]==["Singapore"] and "X" not in row["collection_keys"]
    assert client.collection_items_top.call_count==3
    try:
        catalog(client,folders,["X"],False)
    except ValueError:
        return
    raise AssertionError("outside scope accepted")


def test_public_source():
    assert fetch("https://example.invalid/")["status"]=="host_not_allowed"
    url="https://www.ite.edu.sg/example"
    def response(*args,**kwargs):
        yield httpx.Response(200,request=httpx.Request("GET",url),headers={"content-type":"text/html"},
                              content=b"<html><body><article><p>"+b"course description for technical students. "*20+b"</p></article></body></html>")
    from contextlib import contextmanager
    with patch("bridge_audit.httpx.stream",contextmanager(response)):
        row=dict(zotero_key="A",title="Study",url=url)
        complete(row)
        assert readable(row["online"])
        result=audit([row,dict(row,zotero_key="B")])
        assert result["coverage"][-1]["אתר"]==2 and len(result["candidates"])==1
