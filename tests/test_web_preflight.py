"""Run the web page's embedded Python without downloading the browser runtime."""
import json
from pathlib import Path

import pytest
from helpers import add_slide, new_prs, save, tb

PAGE = Path(__file__).resolve().parents[1] / "web" / "index.html"
pytestmark = pytest.mark.skipif(not PAGE.is_file(), reason="Web viewer is absent from this package")


def test_web_preflight_delivery(tmp_path):
    html = PAGE.read_text(encoding="utf-8")
    source = html.split('<script type="text/plain" id="pycode">', 1)[1].split("</script>", 1)[0]
    program, call = source.strip().rsplit("\n", 1)
    p = new_prs()
    tb(add_slide(p), 12.8, 3, 3, 0.5, "off canvas text", size=18)
    env = {"deck_path": save(p, tmp_path, "deck.pptx"), "deck_name": "검사 <1>.pptx"}
    exec(compile(program, str(PAGE), "exec"), env)
    for enabled in (False, True, False):
        env["delivery_enabled"] = enabled
        doc = json.loads(eval(compile(call, str(PAGE), "eval"), env))
        assert doc["file"] == env["deck_name"] and doc["lang"] == "ko"
        assert doc["schema_version"] == "2.0" and doc["canvas"]["width_in"] > 0
        assert doc["summary"]["pass"] is not enabled
        assert doc["summary"]["policy"].get("delivery", False) is enabled
        assert doc["summary"]["warn_count"] == int(not enabled)
        assert doc["capabilities"]["render_contrast"] == "not_requested"
        [overflow] = [f for f in doc["findings"] if f["code"] == "W16"]
        assert overflow["severity"] == ("error" if enabled else "warning")
