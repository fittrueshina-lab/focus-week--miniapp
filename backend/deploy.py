#!/usr/bin/env python3
"""Deploy only FOCUS backend/Code.gs to the existing Apps Script deployment."""
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

SCRIPT_ID = "1tNEc49zfudHtFgNkdx88mT7AkDxvDmssGrB5Yp2Yy1rgP0BHTXIGOlby"
DEPLOYMENT_ID = "AKfycby-n94ubk4kkT8ZD_wS-HOJQymH8CIwuC3es0fbIwe8Ywl9TP7yrLvwPA35yDNFl_-MiA"
BASE = "https://script.googleapis.com/v1/projects/" + SCRIPT_ID
URL = "https://script.google.com/macros/s/" + DEPLOYMENT_ID + "/exec"
SOURCE = Path(__file__).with_name("Code.gs")

def request(url, method="GET", token=None, body=None, form=None):
    headers = {"Accept": "application/json"}
    if token:
        headers["Authorization"] = "Bearer " + token
    data = None
    if body is not None:
        data = json.dumps(body, ensure_ascii=False).encode()
        headers["Content-Type"] = "application/json"
    elif form is not None:
        data = urllib.parse.urlencode(form).encode()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
    try:
        with urllib.request.urlopen(
            urllib.request.Request(url, data=data, headers=headers, method=method),
            timeout=45
        ) as response:
            return json.load(response)
    except urllib.error.HTTPError as e:
        # Never print request bodies, authorization headers, or server response bodies.
        raise RuntimeError(f"{method} {urllib.parse.urlsplit(url).hostname}: HTTP {e.code}") from None

def files(content):
    return {f["name"]: {key: f[key] for key in ("name", "type", "source")}
            for f in content["files"]}

def norm(source):
    return source.replace("\r\n", "\n").rstrip()

def comparable(content):
    return {name: (value["type"], norm(value["source"])) for name, value in content.items()}

def deploy(token, source, commit, api=request):
    def call(suffix, method="GET", body=None):
        return api(BASE + suffix, method, token, body)
    endpoint = "/deployments/" + DEPLOYMENT_ID
    current = call(endpoint)
    config = current["deploymentConfig"]
    if current["deploymentId"] != DEPLOYMENT_ID or config["scriptId"] != SCRIPT_ID:
        raise RuntimeError("Unexpected script or deployment identity.")
    old_version = config["versionNumber"]
    if not any(p.get("webApp", {}).get("url") == URL for p in current.get("entryPoints", [])):
        raise RuntimeError("Published URL does not match FOCUS.")
    head = files(call("/content"))
    published = files(call("/content?versionNumber=" + str(old_version)))
    targets = [n for n, f in head.items() if n in ("Код", "Code") and f["type"] == "SERVER_JS"]
    if len(targets) != 1 or head.get("appsscript", {}).get("type") != "JSON":
        raise RuntimeError("Unexpected project structure; inspect manually.")
    name = targets[0]
    if norm(published.get(name, {}).get("source", "")) == norm(source):
        print(f"No deployment needed: backend already published as version {old_version}.")
        return old_version
    desired = {n: dict(f) for n, f in published.items()}
    if name not in desired:
        raise RuntimeError("Published source file is missing.")
    desired[name]["source"] = source
    # Refuse to overwrite manual edits to any source file or manifest.
    if comparable(head) not in (comparable(published), comparable(desired)):
        raise RuntimeError("Unpublished manual edits detected; reconcile before deployment.")
    if comparable(head) != comparable(desired):
        call("/content", "PUT", {"files": list(desired.values())})
    if comparable(files(call("/content"))) != comparable(desired):
        raise RuntimeError("HEAD verification failed; not publishing.")
    description = "FOCUS GitHub " + commit[:12]
    version = call("/versions", "POST", {"description": description})["versionNumber"]
    if comparable(files(call("/content?versionNumber=" + str(version)))) != comparable(desired):
        raise RuntimeError("Version verification failed; not publishing.")
    # Confirm no other release replaced our base during this run.
    if call(endpoint)["deploymentConfig"]["versionNumber"] != old_version:
        raise RuntimeError("Deployment changed concurrently; not publishing.")
    new_config = {key: config[key] for key in ("scriptId", "manifestFileName")}
    new_config.update(versionNumber=version, description=description)
    call(endpoint, "PUT", {"deploymentConfig": new_config})
    verified = call(endpoint)
    if (verified["deploymentConfig"]["versionNumber"] != version
        or not any(p.get("webApp", {}).get("url") == URL for p in verified.get("entryPoints", []))):
        raise RuntimeError("Deployment verification failed; inspect manually.")
    print(f"Published version {version}; previous version {old_version} remains available for rollback.")
    return version

def main():
    source = SOURCE.read_text(encoding="utf-8")
    for marker in ("function doGet(", "function doPost(", "function initialize("):
        if marker not in source:
            raise RuntimeError("Unexpected backend source.")
    secret = os.environ.get("FOCUS_APPS_SCRIPT_OAUTH")
    if not secret:
        raise RuntimeError("FOCUS_APPS_SCRIPT_OAUTH is not configured. No changes were made.")
    credential = json.loads(secret)
    token = request("https://oauth2.googleapis.com/token", "POST", form={
        "client_id": credential["client_id"],
        "client_secret": credential["client_secret"],
        "refresh_token": credential["refresh_token"],
        "grant_type": "refresh_token",
    })["access_token"]
    commit = os.environ.get("GITHUB_SHA", "")
    if not re.fullmatch(r"[0-9a-f]{40}", commit):
        raise RuntimeError("Expected an exact GitHub commit SHA.")
    deploy(token, source, commit)

if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        # Only emit messages intentionally created above. Never print credentials on parse errors.
        print("Deployment stopped: " + (str(error) if isinstance(error, RuntimeError) else type(error).__name__), file=sys.stderr)
        sys.exit(1)
