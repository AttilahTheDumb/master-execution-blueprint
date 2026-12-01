"""Report only failing checks, material changes and explicitly unavailable checks.

Run beside the evidence directory using a read-only authenticated gh client.
Exit 1 means action is needed; exit 2 means some checks were inaccessible.
"""
import concurrent.futures
import json
from datetime import datetime, timezone, timedelta
import sys
import subprocess
import urllib.parse
import urllib.request

OWNER = "AttilahTheDumb"
REPOSITORIES = (
    "brazen-pattern-engine", "brazen-wear-atelier-static", "obsidian-claude-skills",
    "hermes-agent", "master-execution-blueprint", "claude-coo", "ox-alpha-probe",
    "test-gen-skill",
)


def get(path):
    result = subprocess.run(["gh", "api", path], capture_output=True)
    if result.returncode:
        return None
    return json.loads(result.stdout)


def check(baseline):
    repo = baseline["full_name"]
    prefix = "repos/" + repo
    branch = baseline["default_branch"]
    alerts, missing = [], []
    def read(label, endpoint):
        result = get(prefix + endpoint)
        if result is None:
            missing.append(label)
        return result
    info = read("repository metadata", "")
    if info and info["visibility"] != baseline["visibility"]:
        alerts.append("visibility changed")
    if info is None:
        alerts.append("expected public repository unavailable")
    end = datetime.now(timezone.utc) - timedelta(days=30)
    issues = get("search/issues?q=" + urllib.parse.quote(f"repo:{repo} is:issue is:open label:P0,P1,critical,high"))
    if issues is None:
        missing.append("priority issues")
    elif issues["total_count"]:
        alerts.append(f'{issues["total_count"]} priority issues')
    pulls = read("remediation pull requests", "/pulls?state=open&per_page=100")
    for pr in pulls or []:
        if pr["head"]["ref"].startswith("remediation/") and datetime.fromisoformat(pr["updated_at"].replace("Z", "+00:00")) < end:
            alerts.append(f'stale remediation PR #{pr["number"]}')
    if repo.endswith("/brazen-wear-atelier-static"):
        for route in ["/", "/pages/contact", "/sitemap.xml", "/robots.txt"]:
            try:
                with urllib.request.urlopen("https://brazenwear.com" + route, timeout=12) as res:
                    if res.status != 200:
                        alerts.append(f"storefront route {route} returned {res.status}")
            except Exception as error:
                alerts.append(f"storefront route {route} unavailable ({type(error).__name__})")
    if baseline.get("has_pages"):
        deploys = read("Pages deploy history", "/deployments?environment=github-pages&per_page=1")
        if deploys:
            states = read("Pages deploy status", f"/deployments/{deploys[0]['id']}/statuses?per_page=1")
            if states and states[0]["state"] in {"error", "failure"}:
                alerts.append("Pages deployment failed")
    runs = read("recent default-branch checks", "/actions/runs?per_page=100&branch=" + urllib.parse.quote(branch))
    seen = set()
    for run in (runs or {}).get("workflow_runs", []):
        if run.get("name") == "Weekly portfolio health":
            continue
        key = run["workflow_id"]
        if key in seen or run["status"] != "completed":
            continue
        seen.add(key)
        if run["conclusion"] in {"failure","timed_out","action_required","startup_failure"}:
            alerts.append("failing workflow " + run["html_url"])
    if baseline.get("fork") and repo.endswith("/hermes-agent"):
        compare = get("repos/NousResearch/hermes-agent/compare/AttilahTheDumb:main...main?per_page=1")
        if compare is None:
            missing.append("upstream comparison")
        else:
            print(f'{repo}: upstream ahead by {compare["ahead_by"]} commits', file=sys.stderr)
    return dict(repository=repo, action=alerts, unavailable=missing)


if __name__ == "__main__":
    baselines = [
        dict(full_name=f"{OWNER}/{name}", default_branch="main", visibility="public",
             has_pages=name.startswith("brazen-"), fork=name=="hermes-agent")
        for name in REPOSITORIES
    ]
    with concurrent.futures.ThreadPoolExecutor(3) as pool:
        reports = list(pool.map(check, baselines))
    print(json.dumps(reports, indent=2))
    raise SystemExit(1 if any(r["action"] for r in reports) else 2 if any(r["unavailable"] for r in reports) else 0)
