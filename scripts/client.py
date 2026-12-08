#!/usr/bin/env python3
"""Call a named operation through the execution's private Unix socket."""
import argparse
import base64
import hashlib
import http.client
import json
import os
import socket
import sys
from pathlib import Path
from tempfile import NamedTemporaryFile

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[1]
SERVICE = "sharepoint"


def load_json(raw):
    def unique(pairs):
        value = dict(pairs)
        if len(value) != len(pairs):
            raise ValueError("duplicate member")
        return value
    def invalid(_):
        raise ValueError("non-finite number")
    return json.loads(raw, object_pairs_hook=unique, parse_constant=invalid)


def read_input(stream, maximum=65536):
    data = stream.read(maximum + 1)
    if len(data) > maximum:
        raise ValueError("input too large")
    return data


class PrivateHTTP(http.client.HTTPConnection):
    def connect(self):
        self.sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        self.sock.settimeout(15)
        self.sock.connect(os.environ["KIAO_CHANNEL_SOCKET"])


def write_artifact(response, output, policy, resource):
    if response.getheader("Content-Type") != policy["mediaType"]:
        raise ValueError("unexpected artifact type")
    data = read_input(response, policy["maxBytes"])
    checksum = hashlib.sha256(data).hexdigest()
    if checksum != resource["sha256"]:
        raise ValueError("unexpected artifact digest")
    # Link the verified bytes into place atomically, even if another caller chose this path.
    temp = None
    try:
        with NamedTemporaryFile(dir=output.parent, delete=False) as f:
            temp = f.name
            f.write(data)
        os.link(temp, output)
    finally:
        if temp is not None:
            os.unlink(temp)
    return {"output":str(output),"bytes":len(data),"sha256":checksum}


def send(envelope, output=None, artifact=None):
    data = json.dumps(envelope, separators=(",", ":"), ensure_ascii=False, allow_nan=False).encode()
    if len(data) > 65536:
        raise ValueError("request too large")
    connection = PrivateHTTP("localhost")
    try:
        connection.request("POST", "/delegate/http", body=data, headers={"Content-Type":"application/json"})
        response = connection.getresponse()
        if artifact and 200 <= response.status < 300:
            return 0, write_artifact(response, output, artifact, envelope["resource"])
        if response.status == 204 and envelope["operation"] == "sharepoint.page.publish":
            if response.read(1):
                raise ValueError("expected an empty acknowledgement")
            return 0, {"status":204, "id":envelope["resource"]["page"], "publicationRequested":True}
        body = load_json(read_input(response, 262144))
        if not isinstance(body, dict):
            raise ValueError("invalid response")
        if 200 <= response.status < 300:
            return 0, body
        codes = {"invalid_request","access_denied","not_found","precondition_failed",
                 "upstream_failed","upstream_rate_limited","limit_exceeded","conflict"}
        code = body.get("code")
        return 1, {"status":response.status,"code":code if code in codes else "request_failed"}
    finally:
        connection.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("operation", help="operationId, short name, or list")
    parser.add_argument("--input", type=Path, help="JSON with resource and parameters (default: stdin)")
    parser.add_argument("--output", type=Path, help="new local file for an approved download")
    parser.add_argument("--source", type=Path, help="bounded local file for file.replace")
    args = parser.parse_args()
    operations = load_json((ROOT / "operations.json").read_bytes())
    if args.operation == "list":
        return 0, {op:entry.get("requires","available") for op,entry in operations.items()}
    op = args.operation if args.operation.startswith(SERVICE + ".") else SERVICE + "." + args.operation
    if op not in operations:
        return 2, {"code":"unknown_operation"}
    entry = operations[op]
    artifact = entry.get("artifact")
    if bool(args.output) != bool(artifact) or args.output and os.path.lexists(args.output):
        return 2, {"code":"expected_new_artifact_destination"}
    if args.source and op != "sharepoint.file.replace":
        raise ValueError("unexpected source")
    if args.input:
        with args.input.open("rb") as f:
            call = load_json(read_input(f))
    else:
        call = load_json(read_input(sys.stdin.buffer))
    if not isinstance(call, dict) or set(call) != {"resource","parameters"} or not all(isinstance(v,dict) for v in call.values()):
        raise ValueError("invalid envelope")
    if args.source:
        if "payload" in call["parameters"]:
            raise ValueError("duplicate payload")
        with args.source.open("rb") as stream:
            data = read_input(stream, 32768)
        call["parameters"]["payload"] = base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")
    return send({"integration":SERVICE,"operation":op,**call}, args.output, artifact)


if __name__ == "__main__":
    try:
        status, result = main()
    except (ValueError, KeyError, TypeError, OSError, RecursionError, http.client.HTTPException):
        status, result = 2, {"code":"invalid_input_or_unavailable_channel"}
    print(json.dumps(result, ensure_ascii=False), file=sys.stderr if status else sys.stdout)
    sys.exit(status)
