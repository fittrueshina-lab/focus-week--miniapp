import copy
import unittest
from deploy import BASE, DEPLOYMENT_ID, SCRIPT_ID, URL, deploy

class FakeAPI:
    def __init__(self):
        self.head = [
            {"name":"appsscript","type":"JSON","source":"{}"},
            {"name":"Код","type":"SERVER_JS","source":"old"}
        ]
        self.versions = {2: copy.deepcopy(self.head)}
        self.config = {"scriptId":SCRIPT_ID,"versionNumber":2,"manifestFileName":"appsscript","description":"old"}
        self.writes = []

    def __call__(self, url, method, token, body):
        path = url.removeprefix(BASE)
        if method != "GET":
            self.writes.append((path, method))
        if path == "/deployments/" + DEPLOYMENT_ID:
            if method == "PUT":
                self.config = copy.deepcopy(body["deploymentConfig"])
            return {"deploymentId": DEPLOYMENT_ID, "deploymentConfig": copy.deepcopy(self.config),
                    "entryPoints":[{"webApp":{"url":URL}}]}
        if path == "/content":
            if method == "PUT":
                self.head = copy.deepcopy(body["files"])
            return {"files":copy.deepcopy(self.head)}
        if path.startswith("/content?versionNumber="):
            return {"files":copy.deepcopy(self.versions[int(path.split("=")[1])])}
        if path == "/versions" and method == "POST":
            version = max(self.versions) + 1
            self.versions[version] = copy.deepcopy(self.head)
            return {"versionNumber":version}
        raise AssertionError(path)

class DeploymentTests(unittest.TestCase):
    def test_update_keeps_url_and_manifest(self):
        api = FakeAPI()
        self.assertEqual(deploy("fake", "new", "a"*40, api), 3)
        self.assertEqual(api.versions[3][0], api.versions[2][0])
        self.assertEqual(api.versions[3][1]["source"], "new")
        self.assertEqual(api.config["versionNumber"], 3)
    def test_repeat_is_noop(self):
        api = FakeAPI()
        self.assertEqual(deploy("fake", "old", "a"*40, api), 2)
        self.assertEqual(api.writes, [])
    def test_refuse_manual_edits(self):
        api = FakeAPI()
        api.head[0]["source"] = '{"edited":true}'
        with self.assertRaisesRegex(RuntimeError, "manual edits"):
            deploy("fake", "new", "a"*40, api)
        self.assertEqual(api.writes, [])
    def test_resume_after_head_update(self):
        api = FakeAPI()
        api.head[1]["source"] = "new"
        self.assertEqual(deploy("fake", "new", "a"*40, api), 3)
        self.assertNotIn(("/content","PUT"), api.writes)

if __name__ == "__main__":
    unittest.main()
