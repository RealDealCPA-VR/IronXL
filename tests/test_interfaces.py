"""CLI exit codes, MCP server protocol, and the local UI API."""
import json
import threading
import urllib.parse
import urllib.request

import generator as G
import pytest

from ironxl.runtime import cli, mcp_server


def run(*argv):
    return cli.main([str(a) for a in argv])


def test_cli_full_flow_exit_codes(tmp_path, reference, data2026, capsys):
    bp = tmp_path / "r.ixl"
    assert run("learn", reference, "--out", bp) == 0
    assert run("plan", bp, "--data", data2026["tb"], data2026["monthly"], "--period", "2026",
               "--out", tmp_path / "p.json") == 2                          # review (alias / expansion / missing)
    assert run("recreate", tmp_path / "p.json", "--out", tmp_path / "x.xlsx") == 2   # strict: refuses draft
    from conftest import section10_rules
    (tmp_path / "rules.json").write_text(json.dumps(section10_rules(bp)))
    assert run("amend", bp, "--rules", tmp_path / "rules.json") == 0
    assert run("plan", bp, "--data", data2026["tb_full"], data2026["monthly"], "--period", "2026",
               "--out", tmp_path / "p2.json") == 0
    assert run("recreate", tmp_path / "p2.json", "--out", tmp_path / "ok.xlsx") == 0
    assert run("verify", tmp_path / "ok.xlsx", "--plan", tmp_path / "p2.json", "--json") == 0
    out = capsys.readouterr().out
    assert '"status": "verified"' in out
    assert run("diff", reference, tmp_path / "ok.xlsx", "--json") == 0
    assert run("inspect", bp, "--cell", "TB!C4") == 0
    assert run("capabilities") == 0


def test_cli_invalid_and_unsupported(tmp_path):
    assert run("learn", tmp_path / "missing.xlsx", "--out", tmp_path / "x.ixl") == 5
    enc = tmp_path / "enc.xlsx"
    enc.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(512))
    assert run("learn", enc, "--out", tmp_path / "x.ixl") == 3


def test_cli_verification_failure_exit_code(tmp_path, amended, data2026):
    import ironxl
    p = ironxl.plan(amended, [data2026["tb_full"], data2026["monthly"]], period="2026", out=tmp_path / "p.json")
    res = ironxl.recreate(p, tmp_path / "ok.xlsx")
    # verifying an output against the wrong plan must fail (exit 4)
    p_other = ironxl.plan(amended, [data2026["tb"], data2026["monthly"]], period="2026", out=tmp_path / "other.json")
    assert run("verify", res.output_path, "--plan", tmp_path / "other.json") == 4


def test_mcp_protocol(tmp_path, reference, monkeypatch, data2026):
    monkeypatch.setenv("IRONXL_WORKSPACE", str(tmp_path))
    r = mcp_server.handle({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
    assert r["result"]["serverInfo"]["name"] == "ironxl"
    tools = mcp_server.handle({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})["result"]["tools"]
    assert {t["name"] for t in tools} >= {"ironxl_learn", "ironxl_plan", "ironxl_recreate", "ironxl_verify",
                                          "ironxl_inspect", "ironxl_diff", "ironxl_amend"}
    res = mcp_server.handle({"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {
        "name": "ironxl_learn", "arguments": {"reference": "reference.xlsx", "out": "r.ixl"}}})
    assert res["result"]["isError"] is False
    res = mcp_server.handle({"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {
        "name": "ironxl_plan", "arguments": {"blueprint": "r.ixl", "data": ["tb_2026.csv", "monthly_2026.csv"],
                                             "period": "2026", "out": "p.json"}}})
    assert res["result"]["structuredContent"]["status"] == "review"
    esc = mcp_server.handle({"jsonrpc": "2.0", "id": 5, "method": "tools/call", "params": {
        "name": "ironxl_inspect", "arguments": {"blueprint": "../../etc/passwd"}}})
    assert esc["result"]["isError"] is True
    assert mcp_server.handle({"jsonrpc": "2.0", "id": 6, "method": "nope"})["error"]["code"] == -32601


def test_ui_server_learn_plan_recreate(tmp_path, reference, data2026):
    from ironxl.ui import server
    server._State.workspace = tmp_path / "ws"
    server._State.workspace.mkdir()
    httpd = server.serve(port=0, open_browser=False, block=False)
    port = httpd.server_address[1]
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{port}"

    def post(path, body, raw=False):
        req = urllib.request.Request(base + path, data=body if raw else json.dumps(body).encode(), method="POST")
        return json.loads(urllib.request.urlopen(req).read())
    try:
        html = urllib.request.urlopen(base + "/").read()
        assert b"Learn" in html and b"Recreate" in html and b"Results" in html
        for f in (reference, data2026["tb_full"], data2026["monthly"]):
            post(f"/api/upload?name={f.name}", f.read_bytes(), raw=True)
        j = post("/api/learn", {"reference": "reference.xlsx"})
        assert j["blueprint"] == "reference.ixl"
        j = post("/api/plan", {"blueprint": "reference.ixl", "data": ["tb_2026_full.csv", "monthly_2026.csv"],
                               "period": "2026"})
        assert j["status"] == "review"
        plan1, job1 = j["plan"], j["job"]
        j2 = post("/api/plan", {"blueprint": "reference.ixl", "data": ["tb_2026_full.csv", "monthly_2026.csv"],
                                "period": "2026"})
        assert j2["job"] != job1 and j2["plan"] != plan1                # per-job isolation
        # without allow_partial a plan needing review is refused outright: nothing is written
        j = post("/api/recreate", {"plan": plan1})
        assert j["error"]["error"] == "review_required" and "output" not in j
        j = post("/api/recreate", {"plan": plan1, "allow_partial": True})
        assert j["published"] is True and j["report"]["status"] == "review_required"
        first = j["output"]
        j = post("/api/recreate", {"plan": plan1, "allow_partial": True})
        assert j["output"] != first                                     # never overwrites an earlier result
        assert urllib.request.urlopen(base + "/api/download?name=" + first).read()[:2] == b"PK"
        # uploads never clobber: same name, different bytes -> new name
        assert post("/api/upload?name=tb_2026_full.csv", b"other", raw=True)["name"] == "tb_2026_full-2.csv"
        assert server._ws_path(f"jobs/{job1}/.ironxl-quarantine/x.xlsx")      # quarantined copies inspectable
        for bad in ("../x", "jobs/../../x", "jobs/job-zz/plan.json", "/etc/passwd", f"jobs/{job1}/a/b"):
            with pytest.raises(urllib.error.HTTPError):
                urllib.request.urlopen(base + "/api/download?name=" + urllib.parse.quote(bad))
        req = urllib.request.Request(base + "/", headers={"Host": "evil.example"})
        with pytest.raises(urllib.error.HTTPError):
            urllib.request.urlopen(req)
    finally:
        httpd.shutdown()
        httpd.server_close()
