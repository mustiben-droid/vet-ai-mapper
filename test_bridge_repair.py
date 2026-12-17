from unittest.mock import patch
import httpx
from bridge_repair import repair, ROOT
from bridge_import import pdf_link
from bridge_audit import evidence


def test_scoped_repair():
    url = "https://www.vdma.eu/documents/file.pdf/id?x=1"
    assert pdf_link(url)
    def response(req):
        path = req.url.path
        if path.endswith("current"):
            data = {"access":{"user":{"write":True}}}
        elif path.endswith("collections"):
            data = [{"key":ROOT,"data":{}}]
        elif path.endswith("children"):
            data = [{"data":{"itemType":"attachment","filename":"a.pdf"}}] if "/B/" in path else []
        else:
            data = {"data":{"itemType":"report","url":url,"collections":[ROOT if not path.endswith("C") else "OUT"]}}
        return httpx.Response(200,json=data)
    with httpx.Client(base_url="https://api.zotero.org/users/12/",transport=httpx.MockTransport(response)) as api:
        with patch("bridge_repair.attach",return_value=True) as upload:
            repair(api, "12", "dummy", dict.fromkeys("ABC",url))
            upload.assert_called_once_with("12","dummy","A",url)
    assert evidence({"url":"https://www.getleo.ai/example","tags":[{"tag":"Industry Practice"}]})=="דיווח ספק או שותף"
