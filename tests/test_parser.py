"""Run:  python -m pytest tests   (or: python tests/test_parser.py)"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import field_report as fr  # noqa: E402

CFG = json.loads((ROOT / "config" / "keywords.json").read_text(encoding="utf-8"))
SAMPLE = ROOT / "samples" / "chat_export" / "WhatsApp Chat with North District Crew.txt"


def test_android_us_export():
    msgs, order = fr.parse_chat(SAMPLE.read_text(encoding="utf-8"))
    assert order == "mdy" and len(msgs) == 39
    photos = [m for m in msgs if m["file"]]
    assert len(photos) == 9
    assert photos[0]["text"] == "WO-24017 rooftop unit before cleaning, coil very dirty"
    multi = next(m for m in msgs if m["text"].startswith("WO-24026 problem"))
    assert multi["text"].count("\n") == 2
    assert sum(m["omitted"] for m in msgs) == 1
    assert msgs[0]["dt"].strftime("%Y-%m-%d %H:%M") == "2026-11-18 07:02"


def test_iphone_export_day_first():
    text = (
        "[18.11.26, 07:52:10] Dana Ruiz: Morning team\n"
        "‎[18.11.26, 08:15:42] Alex Morgan: ‎<attached: 00000004-PHOTO-2026-11-18-08-15-42.jpg>\n"
        "[18.11.26, 08:16:03] Alex Morgan: WO-24017 before cleaning\n"
        "[19.11.26, 09:12:00] Sam Bailey: WO-24026 fixed.\nCompleted\n"
    )
    msgs, order = fr.parse_chat(text)
    assert order == "dmy" and len(msgs) == 4
    assert msgs[1]["file"] == "00000004-PHOTO-2026-11-18-08-15-42.jpg"
    assert msgs[3]["dt"].strftime("%Y-%m-%d %H:%M:%S") == "2026-11-19 09:12:00"
    assert msgs[3]["text"] == "WO-24026 fixed.\nCompleted"


def test_turkish_android_export():
    text = (
        "18.11.2026 07:48 - Ali Yılmaz: WO-24017 sahadayım\n"
        "18.11.2026 09:10 - Ali Yılmaz: IMG-20261118-WA0007.jpg (dosya ekli)\n"
        "WO-24017 arıza: kontaktör yanık\n"
        "18.11.2026 10:30 - Ali Yılmaz: WO-24017 tamamlandı\n"
    )
    msgs, order = fr.parse_chat(text)
    fr.enrich(msgs, CFG)
    assert order == "dmy"
    assert msgs[1]["file"] == "IMG-20261118-WA0007.jpg"
    assert [m["type"] for m in msgs] == ["Started", "Issue", "Completed"]
    assert fr.job_states(msgs)["WO-24017"]["status"] == "Completed"


def test_job_inheritance_and_status():
    msgs, _ = fr.parse_chat(SAMPLE.read_text(encoding="utf-8"))
    fr.enrich(msgs, CFG)
    after = next(m for m in msgs if m["text"] == "After cleaning")
    assert after["job"] == "WO-24017" and after["inferred"]
    day1 = fr.job_states(msgs, until=msgs[0]["dt"].date())
    assert day1["WO-24026"]["status"] == "Open issue"
    assert fr.job_states(msgs)["WO-24026"]["status"] == "Completed"


def test_ai_summary_request():
    import anthropic
    import httpx2

    seen = {}

    def handler(request):
        seen.update(json.loads(request.content))
        return httpx2.Response(200, json={
            "id": "msg_test", "type": "message", "role": "assistant", "model": seen["model"],
            "content": [{"type": "text", "text": json.dumps({"bullets": ["3 jobs completed", "WO-24026 open"]})}],
            "stop_reason": "end_turn", "stop_sequence": None, "usage": {"input_tokens": 900, "output_tokens": 60},
        })

    client = anthropic.Anthropic(api_key="test", http_client=httpx2.Client(transport=httpx2.MockTransport(handler)))
    msgs, _ = fr.parse_chat(SAMPLE.read_text(encoding="utf-8"))
    fr.enrich(msgs, CFG)
    bullets = fr.ai_summary(msgs[:10], "claude-haiku-5-5", client=client)
    assert bullets == ["3 jobs completed", "WO-24026 open"]
    assert seen["output_config"]["format"]["type"] == "json_schema"
    assert "WO-24017" in seen["messages"][0]["content"]


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok ", name)
