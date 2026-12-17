from streamlit.testing.v1 import AppTest


def test_automatic_review():
    app = AppTest.from_string("""
import bridge_tags as t
from unittest.mock import patch
import json
s = "Vocational AI pilot with participant results"
rows = {"A":{"title":"Pilot","abstractNote":s,"tags":["curriculum"]},
        "B":{"title":"No evidence","tags":[]}}
def generate(prompt):
    return json.dumps(dict(tags=["Curriculum","Implementation","Empirical Evidence"],
                           reason="test",quote=s,scope="direct",core=True))
with patch.object(t.zotero,"Zotero",return_value=None):
    t.render_tags(lambda *a:rows,lambda *a:[],lambda c:({},{t.ROOT:{}}),generate)
""")
    app.secrets["ZOTERO_USER_ID"] = "123"
    app.secrets["ZOTERO_API_KEY"] = "fake"
    app.run()
    app.button[0].click().run()
    app.button[1].click().run()
    app.checkbox[1].check().run()
    assert len(app.multiselect) == 1
    app.button[2].click().run()
    expected = ["Implementation","Empirical Evidence","★ VET CORE"]
    assert app.multiselect[1].value == expected
    assert app.multiselect[2].value == []
    app.multiselect[1].set_value(["Implementation"]).run()
    assert not app.warning
    app.button[3].click().run()
    assert app.multiselect[1].value == expected
    app.multiselect[1].set_value([]).run()
    app.button[2].click().run()
    assert app.multiselect[1].value == expected
    assert not app.exception
