"""Optional local Codex app-server integration check. No model turn or user configuration."""
import json
import os
from pathlib import Path
import signal
import subprocess
import sys
import tempfile

root = Path.cwd()
demo = root / "samples/Pricing"
args = [root / "tests/fixtures/pricing/fixed-rate.xlsx", "--cases", demo / "pricing.cases.json",
        "--baseline", demo / "pricing.xlsx"]
server = Path(sys.argv[2]).resolve()
with tempfile.TemporaryDirectory(dir=root / "artifacts") as tmp:
    home = Path(tmp)
    (home / "config.toml").write_text(
        "[mcp_servers.sharpcell]\ncommand = " + json.dumps(str(server)) +
        "\nargs = " + json.dumps(list(map(str, args))) + "\n")
    (home / "temp").mkdir()
    env = dict(PATH=os.environ["PATH"], HOME=tmp, CODEX_HOME=tmp, TMPDIR=str(home / "temp"))
    proc = subprocess.Popen([sys.argv[1], "app-server"], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            text=True, env=env, cwd=tmp)
    def send(**params):
        print(json.dumps({"jsonrpc": "2.0", **params}), file=proc.stdin, flush=True)

    def call(i, method, **params):
        send(id=i, method=method, params=params)
        for line in proc.stdout:
            response = json.loads(line)
            if response.get("id") != i or "method" in response:
                continue
            if "error" in response:
                raise RuntimeError(response["error"])
            return response["result"]
        raise RuntimeError("Codex exited early")

    def expired(*_):
        raise TimeoutError("Codex timeout")
    signal.signal(signal.SIGALRM, expired)
    signal.alarm(45)
    try:
        call(1, "initialize", clientInfo={"name":"sharpcell_smoke","version":"0.3.0"}, capabilities={"experimentalApi":True})
        send(method="initialized")
        thread = call(2, "thread/start", ephemeral=True, cwd=tmp, sandbox="read-only", approvalPolicy="never")["thread"]["id"]
        servers = call(3, "mcpServerStatus/list", threadId=thread)["data"]
        names = next(s["tools"] for s in servers if s["name"] == "sharpcell")
        print("Codex discovered", len(names), "tools", flush=True)
        assert len(names) == 13
        for i, name in enumerate(sorted(names), 4):
            params = {}
            if name in ("sharpcell_explain","sharpcell_impact","sharpcell_root_cause","sharpcell_dependencies"):
                params = {"cell":"Quote!D5"}
            if name == "sharpcell_simulate":
                params = {"set":{"Quote!B5":22, "Quote!C5":120}, "outputs":["Quote!D5"]}
            if name == "sharpcell_query":
                params = {"cells":["Quote!D5", "Quote!D10"]}
            if name == "sharpcell_scenarios":
                params = {"scenarios":[{"Quote!B5":22},{"Quote!B5":40}], "outputs":["Quote!D5"]}
            result = call(i,"mcpServer/tool/call", threadId=thread, server="sharpcell", tool=name, arguments=params)
            assert not result.get("isError"), result
            data = result["structuredContent"]
            if name == "sharpcell_simulate":
                assert data["results"][0]["after"] == 2200
            if name == "sharpcell_query":
                assert data["values"]["Quote!D5"] == 16000
            if name == "sharpcell_scenarios":
                assert data["rows"] == [[2200],[4000]]
            if name == "sharpcell_review":
                assert data["regressions"] == 1
            if name == "sharpcell_test":
                assert data["failed"] == 1
            print(name, "OK", flush=True)
    finally:
        signal.alarm(0)
        proc.stdin.close()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()
