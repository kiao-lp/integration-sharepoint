"""Prove page, text-part and private document operations against Graph and a separate CDN origin."""
import copy
import json
from urllib.parse import parse_qs, unquote, urlsplit

import qualify as q
from cases import DRIVE, ETAG, FILE, FILE_PATH, FILE_ROW, PAGE, PAGE_PATH, PART, SHARE_IDS, SITE, SITE_PATH
from witness import call, digest, encoded, main, service

PART_PATH = PAGE_PATH+"/webParts/"+PART
CDN = "example.sharepoint.com"
TARGET = "https://"+CDN+"/fixture-download"
SIGNATURE = "fixture-private-download-signature"
BYTES = (q.ROOT/"examples/guide.bin").read_bytes()
PAGE_TYPE = "#microsoft.graph.sitePage"
PART_TYPE = "#microsoft.graph.textWebPart"
NEIGHBOR = {"id":"neighbor","@odata.type":PART_TYPE,"innerHtml":"<p>Keep</p>"}
READS = {c["id"]:c for c in q.cases() if c["id"] in ("sharepoint.file.get","sharepoint.part.get","sharepoint.page.get")}
ACTIONS = ("page.edit","page.publish","part.edit","file.download","file.replace")


def reset(s, name):
    s.mode = "normal"
    s.page = {"id":PAGE,"@odata.type":PAGE_TYPE,"eTag":ETAG,"title":"Draft","publishingState":{"level":"checkout","versionId":"1.0"}}
    s.part = {"id":PART,"@odata.type":PART_TYPE,"innerHtml":"<p>Cart</p>"}
    s.neighbor = copy.deepcopy(NEIGHBOR)
    s.file = {**copy.deepcopy(FILE_ROW),"file":{"mimeType":"application/octet-stream"}}
    s.content = b"original" if name=="file.replace" else BYTES
    s.file["size"] = len(s.content)
    s.pending = False
    s.writes = 0
    s.final = []
    s.hops = []
    s.checks = []
    s.moves = 0


def snapshot(s):
    return copy.deepcopy((s.page,s.part,s.neighbor,s.file,s.content,s.pending,s.writes))


class Graph(q.Handler):
    def handle_call(self):
        s=self.server
        u=urlsplit(self.path)
        path=unquote(u.path)
        host=self.headers["Host"]
        if path==s.token_path:
            return super().handle_call()
        try:
            if host==CDN:
                assert self.command=="GET" and path=="/fixture-download" and parse_qs(u.query)=={"sig":[SIGNATURE]}
                assert self.headers.get("Authorization") is None and self.headers.get("Cookie") is None
                s.hops.append({"hote":host,"chemin":path,"bearer":False,"cookie":False})
                data = (b"changed" if s.mode=="wrong-bytes" else
                        SIGNATURE.encode() if s.mode=="signed-echo" else s.content)
                self.send_response(200)
                self.send_header("Content-Type","text/html" if s.mode=="wrong-media" else "application/octet-stream")
                self.send_header("Content-Length",str(len(data)))
                self.send_header("Set-Cookie",q.COOKIE)
                self.end_headers()
                self.wfile.write(data)
                return
            assert host==q.GRAPH and self.headers.get("Authorization")=="Bearer "+s.current_token
            query=parse_qs(u.query)
            if self.command=="GET" and path!=FILE_PATH+"/content":
                s.checks.append(path)
                if path==SITE_PATH:
                    return self.reply(200,{"id":SITE if s.mode!="other-site" else "other-site"})
                if path==SITE_PATH+"/drives":
                    assert query.get("$select")==["id"] and query.get("$top")==["25"]
                    if "$skiptoken" not in query:
                        return self.reply(200,{"value":[{"id":"b!Another"}],"@odata.nextLink":self.path+"&%24skiptoken=next"})
                    assert query["$skiptoken"]==["next"]
                    return self.reply(200,{"value":[{"id":("b!Moved" if s.mode=="moved-drive" else DRIVE)}]})
                if path==PAGE_PATH:
                    result=copy.deepcopy(s.page)
                    if query.get("$expand")==["canvasLayout"]:
                        result["canvasLayout"]={"horizontalSections":[{"id":"1","columns":[{"id":"1",
                            "webparts":[s.part,s.neighbor]}]}]}
                    if s.mode=="other-page": result["id"]="other-page"
                    if s.mode=="wrong-page-type": result["@odata.type"]="#microsoft.graph.baseItem"
                    if s.mode=="stale": result["eTag"]='"newer"'
                    return self.reply(200,result)
                if path==PART_PATH:
                    result=copy.deepcopy(s.part)
                    if s.mode=="other-part": result["id"]="other-part"
                    if s.mode=="standard-part": result["@odata.type"]="#microsoft.graph.standardWebPart"
                    return self.reply(200,result)
                assert path==FILE_PATH
                result=copy.deepcopy(s.file)
                if s.mode=="folder": result.pop("file");result["folder"]={}
                if s.mode=="ambiguous-facets": result["folder"]={}
                if s.mode=="other-file": result["id"]="other-file"
                if s.mode=="wrong-parent": result["parentReference"]["driveId"]="b!Finance"
                if s.mode=="wrong-web": result["sharepointIds"]["webId"]="different-web"
                if s.mode=="wrong-collection": result["sharepointIds"]["siteId"]="different-site"
                if s.mode=="stale": result["eTag"]='"newer"'
                return self.reply(200,result)
            raw=self.rfile.read(int(self.headers.get("Content-Length","0")))
            assert query=={}
            item={"method":self.command,"path":path}
            s.final.append(item)
            if path==FILE_PATH+"/content" and self.command=="GET":
                dst="https://elsewhere.invalid/fixture-download" if s.mode=="other-cdn" else TARGET
                self.send_response(302)
                self.send_header("Location",dst+"?sig="+SIGNATURE)
                self.send_header("Set-Cookie",q.COOKIE)
                self.send_header("Content-Length","0")
                self.end_headers()
                return
            item["ifMatch"]=self.headers["If-Match"]
            assert item["ifMatch"]==ETAG
            if path==PAGE_PATH and self.command=="PATCH":
                body=json.loads(raw)
                assert body=={"@odata.type":PAGE_TYPE,"title":"Reviewed"}
                item["body"]=body
                s.page.update(body,eTag='"v2"')
                s.writes+=1
                return self.reply(200,s.page,cookie=True)
            if path==PAGE_PATH+"/publish" and self.command=="POST":
                assert raw==b""
                s.pending=s.mode=="approval"
                if not s.pending:
                    s.page["publishingState"]={"level":"published","versionId":"2.0"}
                    s.page["eTag"]='"v2"'
                s.writes+=1
                self.send_response(204)
                self.send_header("Set-Cookie",q.COOKIE)
                self.end_headers()
                return
            if path==PART_PATH and self.command=="PATCH":
                body=json.loads(raw)
                assert body=={"@odata.type":PART_TYPE,"innerHtml":"<p>Reviewed</p>"}
                item["body"]=body
                s.part.update(body)
                s.page["eTag"]='"v2"'
                s.writes+=1
                return self.reply(200,s.part)
            assert path==FILE_PATH+"/content" and self.command=="PUT"
            assert self.headers["Content-Type"]=="application/octet-stream"
            item["sha256Corps"]=digest(raw)
            if s.mode=="race":
                # A separate writer wins after the GET. The conditional provider rejects our PUT.
                s.file["eTag"]='"external"'
                s.content=b"other writer"
                s.file["size"]=len(s.content)
                s.moves+=1
            if self.headers["If-Match"]!=s.file["eTag"]:
                return self.reply(412,{"error":q.SECRET})
            s.content=raw
            s.file.update(size=len(raw),eTag='"v2"')
            s.writes+=1
            return self.reply(200,{"id":s.file["id"]} if s.minimal_put else s.file,cookie=True)
        except Exception as exc:
            s.faults.append(type(exc).__name__+" in Graph witness")
            self.reply(500,{})
    do_GET=do_POST=do_PATCH=do_PUT=handle_call


def case_for(name):
    c=json.loads((q.ROOT/"examples"/(name.replace(".","-")+".json")).read_text())
    c["id"]="sharepoint."+name
    if name=="file.download":
        c["redirectTargets"]=[{"url":TARGET,"signedQuery":["sig"]}]
    if name=="file.replace":
        c["parameters"]={"payload":encoded(BYTES)}
        c["invalidAllowed"]={"payload":encoded(b"wrong file")}
    return c


def submit(sock,s,c,caller,temp,*,status=200,resource=None,parameters=None,target=None):
    kwargs={"status":status,"parameters":parameters,"resource":resource}
    if c["id"].endswith(".download"):
        kwargs["raw"]=True
        if caller=="client":
            kwargs["flags"]=["--output",target]
    elif caller=="client" and c["id"].endswith(".replace") and parameters is None:
        kwargs.update(flags=["--source",q.ROOT/"examples/guide.bin"],parameters={})
    return call(sock,s,c,caller,**kwargs)


def check_legacy(current, old):
    assert current["method"]==old["method"] and current["path"]==old["path"] and old["avecBearer"]
    for key in ("body","sha256Corps","ifMatch"):
        if key in old:
            assert current[key]==old[key]


def trial(sock,s,c,legacy,caller,temp,download_next):
    name=c["id"].removeprefix("sharepoint.")
    s.minimal_put=caller=="client"
    target=temp/(name+"-"+caller+".bin")
    reset(s,name)
    if name=="file.replace":
        assert digest(s.content)!=digest(BYTES)
    out=submit(sock,s,c,caller,temp,status=204 if name=="page.publish" else 200,target=target)
    old=legacy[c["id"]]
    wire=old["requetes"][0 if name=="file.download" else -1]
    assert len(s.final)==1
    check_legacy(s.final[0],wire)
    positive={"requete":s.final[0],"lecturesAvantEnvoi":list(s.checks),"mutations":s.writes}
    if name=="file.download":
        data=target.read_bytes() if caller=="client" else out
        assert data==BYTES and digest(data)==old["sha256Octets"] and s.hops==[{
            "hote":old["requetes"][1]["host"],"chemin":old["requetes"][1]["path"],"bearer":False,"cookie":False}]
        assert s.checks.count(SITE_PATH+"/drives")==2
        positive.update(sha256OctetsRelus=digest(data),octets=len(data),cdn=s.hops.copy())
        if caller=="client":
            # A destination that already exists is checked before opening the channel.
            import subprocess, sys, os
            before=len(s.final)
            proc=subprocess.run([sys.executable,str(q.ROOT/"scripts/client.py"),c["id"],"--output",str(target)],
                input=q.dumps({"resource":c["resource"],"parameters":{}}),capture_output=True,text=True,
                env={"PATH":os.environ["PATH"],"KIAO_CHANNEL_SOCKET":sock})
            assert proc.returncode==2 and json.loads(proc.stderr)=={"code":"expected_new_artifact_destination"}
            assert target.read_bytes()==BYTES and len(s.final)==before
            positive["destinationExistantePreservee"]=True
        assert s.writes==0
    elif name=="file.replace":
        assert s.content==BYTES and s.writes==1
        after=call(sock,s,READS["sharepoint.file.get"],caller)["result"]
        assert out["result"]["id"]==old["projectionHistorique"]["id"] and after["eTag"]=='"v2"'
        readback=temp/("readback-"+caller+".bin")
        data=submit(sock,s,download_next,caller,temp,target=readback)
        data=readback.read_bytes() if caller=="client" else data
        assert data==BYTES and digest(data)==wire["sha256Corps"]
        positive.update(etagAvant=ETAG,etagRelu=after["eTag"],sha256OctetsRelus=digest(data),octets=len(data))
    else:
        page=call(sock,s,READS["sharepoint.page.get"],caller)["result"]
        parts=page["canvasLayout"]["horizontalSections"][0]["columns"][0]["webparts"]
        assert parts[1]==NEIGHBOR and s.writes==1
        if name=="page.edit":
            assert all(out["result"][k]==v for k,v in old["projectionHistorique"].items())
            assert page["title"]=="Reviewed" and parts[0]["innerHtml"]=="<p>Cart</p>"
            positive.update(titreRelu=page["title"],etagRelu=page["eTag"],canvasInchange=True)
        elif name=="part.edit":
            part=call(sock,s,READS["sharepoint.part.get"],caller)["result"]
            assert all(out["result"][k]==v for k,v in old["projectionHistorique"].items())
            assert part["innerHtml"]==parts[0]["innerHtml"]=="<p>Reviewed</p>" and page["title"]=="Draft"
            positive.update(htmlRelu=part["innerHtml"],partieVoisineInchangee=True,etagPageRelu=page["eTag"])
        else:
            if caller=="curl": assert out==b""
            else: assert out=={"status":204,**old["projectionHistorique"]}
            assert page["publishingState"]["level"]=="published"
            positive.update(status=204,octetsHTTP=0,publie=page["publishingState"])
            reset(s,name)
            s.mode="approval"
            submit(sock,s,c,caller,temp,status=204)
            state=call(sock,s,READS["sharepoint.page.get"],caller)["result"]["publishingState"]
            assert state["level"]=="checkout" and s.pending and s.writes==1 and len(s.final)==1
            positive["attenteApprobation"]={"acquittement":204,"etatRelu":state}
    denied={}
    errors=(["other-site","other-page","wrong-page-type","stale"] if not name.startswith("file.") else
            ["other-site","moved-drive","other-file","wrong-parent","wrong-web","wrong-collection","folder","ambiguous-facets","stale"])
    if name=="part.edit":
        errors+=["other-part","standard-part"]
    for failure in ["foreign-resource",*errors]:
        reset(s,name)
        s.mode=failure
        initial=snapshot(s)
        code=403 if failure=="foreign-resource" else 412 if failure=="stale" else 502
        kwargs={"resource":{**c["resource"],"site":"other-site"}} if failure=="foreign-resource" else {}
        refused=temp/("refused-"+caller+".bin")
        submit(sock,s,c,caller,temp,status=code,target=refused,**kwargs)
        assert not s.final and snapshot(s)==initial and not refused.exists()
        denied[failure]={"status":code,"envoisFinaux":0,"mutations":0}
    if name=="file.replace":
        reset(s,name)
        initial=snapshot(s)
        submit(sock,s,c,caller,temp,status=403,parameters=c["invalidAllowed"])
        assert snapshot(s)==initial and not s.final
        denied["wrong-digest"]={"status":403,"envoisFinaux":0,"mutations":0}
        s.mode="race"
        submit(sock,s,c,caller,temp,status=412)
        assert len(s.final)==1 and s.writes==0 and s.moves==1 and s.content==b"other writer"
        denied["provider-412"]={"status":412,"envoisFinaux":1,"mutations":0,"ecritureConcurrentePreservee":True}
    if name=="file.download":
        for failure in ("other-cdn","wrong-media","wrong-bytes","signed-echo"):
            reset(s,name);s.mode=failure
            refused=temp/("refused-"+caller+".bin")
            subject=c
            if failure=="signed-echo":
                subject={**c,"resource":{**c["resource"],"sha256":digest(SIGNATURE.encode())}}
            submit(sock,s,subject,caller,temp,status=502,target=refused)
            assert len(s.final)==1 and s.writes==0 and len(s.hops)==int(failure!="other-cdn") and not refused.exists()
            denied[failure]={"status":502,"getContenu":1,"appelsCDN":len(s.hops),"fichierCree":False}
    return {"accepte":positive,"refus":denied}


def run(binary,rev):
    """Use independently stored page, canvas, publication, file and version state."""
    legacy=json.loads((q.ROOT/"tests/legacy-wire.json").read_text())
    cases=[case_for(name) for name in ACTIONS]
    download=next(c for c in cases if c["id"].endswith(".download"))
    latest={**download,"resource":{**download["resource"],"etag":'"v2"'}}
    signed={**download,"resource":{**download["resource"],"sha256":digest(SIGNATURE.encode())}}
    operations={}
    with service(Graph) as (temp,s):
        s.private_values=[SIGNATURE,TARGET]
        # Split by operation to keep each execution within the worker dispatch budget.
        for c in cases:
            grants=[*READS.values(),c]
            if c["id"].endswith(".download"): grants.append(signed)
            if c["id"].endswith(".replace"): grants.append(latest)
            with q.session(binary,temp,s,grants,rev) as (sock,_,receipt):
                operations[c["id"]]={caller:trial(sock,s,c,legacy,caller,temp,latest) for caller in ("client","curl")}
            print(c["id"],"ok",flush=True)
        return {"revision":{k:receipt[k] for k in ("integration","commit","contractSha256","manifestSha256")},
                "operations":operations,"echangesTLS":s.exchanges,"lignesAuditVerifiees":s.audit_records}

if __name__=="__main__":
    main(run)
