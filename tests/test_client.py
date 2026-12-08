import json
import subprocess
import sys
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]


class GraphContract(unittest.TestCase):
    def test_inventory_and_versioned_writes(self):
        index=json.loads((ROOT/"operations.json").read_bytes())
        manifest=json.loads((ROOT/"kiao-broker.json").read_bytes())
        groups=json.loads((ROOT/"inventory.json").read_bytes())["usages"]
        self.assertTrue({c["operationId"] for g in groups for c in g["correspondances"]} <= set(index))
        for op,entry in index.items():
            with self.subTest(op=op):
                doc=json.loads((ROOT/entry["contract"]).read_bytes())
                route=doc["paths"][entry["path"]][entry["method"].lower()]
                self.assertEqual(route["operationId"],op)
                self.assertEqual(doc["servers"],[{"url":"https://graph.microsoft.com"}])
                if op.endswith((".edit",".publish",".rename",".replace")):
                    etag=next(p for p in route["parameters"] if p["name"]=="If-Match")
                    self.assertTrue(etag["required"])
                    self.assertEqual(etag["in"],"header")
                if "requires" in entry:
                    self.assertNotIn(op,manifest["operations"])
                    result=subprocess.run([sys.executable,str(ROOT/"scripts/client.py"),op],input="",capture_output=True,text=True)
                    self.assertEqual(json.loads(result.stderr)["code"],"worker_capability_required")
                else:
                    policy=manifest["operations"][op]
                    self.assertEqual(policy["authentication"]["exchange"],"graph")
                    name=policy["resourceSchema"].split("/")[-1]
                    self.assertIn("site",doc["components"]["schemas"][name]["required"])


if __name__=="__main__":
    unittest.main()
