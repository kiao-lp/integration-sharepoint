"""Run the original Graph CLI on the two-site fixture and record the public intersection."""
import argparse
import hashlib
import io
import json
import sys
import tempfile
from email.message import Message
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import parse_qs,unquote,urlsplit

sys.dont_write_bytecode=True
from cases import cases,SITE,LIST,PAGE,PART,DRIVE,FILE,FOLDER,ETAG,PAGE_PATH,FILE_PATH


def arguments(c, tmp):
    _,group,op=c["id"].split(".")
    if group=="search":return ["search","guide","--kind",op,"--from","0","--limit","2"]
    if group=="site":return ["site",op,SITE if op=="get" else "Engineering"]
    if group=="page":return ["page",op,SITE]+(["--limit","25"] if op=="list" else [PAGE])
    if group=="list":
        return ["list",op,SITE]+([LIST] if op=="columns" else [])+["--limit","25"]
    if group=="item":
        if op=="edit":
            path=tmp/"fields.json";path.write_text(json.dumps(c["body"]))
            return ["item","edit",SITE,LIST,"7","--etag",ETAG,"--fields-file",str(path)]
        return ["item",op,SITE,LIST]+(["--limit","25"] if op=="list" else ["7"])
    if group=="drive":return ["drive","list",SITE,"--limit","25"]
    if op.startswith("list"):return ["file","list",DRIVE,"--limit","25"]+(["--folder",FOLDER] if op=="list" else [])
    if op=="get":return ["file","get",DRIVE,FILE]
    return ["file","rename",DRIVE,FILE,"--etag",ETAG,"--name","reviewed.docx"]


class Wire:
    def __init__(self,responses):
        self.queue=list(responses)
        self.records=[]
    def open(self,req,timeout):
        url=urlsplit(req.full_url)
        data=req.data.read() if hasattr(req.data,"read") else req.data
        rec={"method":req.get_method(),"host":url.hostname,"path":unquote(url.path),"query":parse_qs(url.query)}
        if data is not None:
            if req.get_header("Content-type")=="application/json":rec["body"]=json.loads(data)
            else:rec["sha256Corps"]=hashlib.sha256(data).hexdigest()
        if req.get_header("If-match"):rec["ifMatch"]=req.get_header("If-match")
        rec["avecBearer"]=bool(req.get_header("Authorization"))
        self.records.append(rec)
        obj=self.queue.pop(0)
        if isinstance(obj,Exception):raise obj
        if hasattr(obj,"read"):return obj
        return io.BytesIO(json.dumps(obj).encode())


def capture(source):
    sys.path.insert(0,str(source/"scripts"))
    import sharepoint
    from sharepoint_client import GraphClient,SharePointError
    evidence={}
    def replay(argv,replies):
        wire=Wire(replies)
        client=GraphClient({"accessToken":"fixture","searchRegion":"EUR"},opener=wire)
        args=sharepoint.parser().parse_args(argv)
        output=args.run(client,args)
        assert not wire.queue
        return wire.records,output
    with tempfile.TemporaryDirectory() as work:
        tmp=Path(work)
        for case in cases():
            if case["id"]=="sharepoint.part.get":
                continue  # Auxiliary read in the historical part-edit sequence below.
            rec,old=replay(arguments(case,tmp),[case["reply"]])
            if case["id"].startswith("sharepoint.search."):
                common={"items":old["items"],"more":old["nextFrom"] is not None}
            elif "items" in old:common={"items":old["items"]}
            elif case["id"]=="sharepoint.item.edit":common={"fields":old}
            else:common={"result":old}
            assert common==case["public"],case["id"]
            assert len(rec)==1 and (rec[0]["method"],rec[0]["path"])==(case["method"],case["path"]),case["id"]
            if case["mutation"]:
                assert rec[0]["ifMatch"]==case["etag"] and rec[0]["body"]==case["body"]
            evidence[case["id"]]={"requetes":rec,"projectionCommune":common}
        body=tmp/"edit.html";body.write_text("<p>Reviewed</p>")
        for op,args,replies in [
            ("page.edit",["page","edit",SITE,PAGE,"--etag",ETAG,"--title","Reviewed"],[{"eTag":ETAG},{"id":PAGE,"title":"Reviewed"}]),
            ("page.publish",["page","publish",SITE,PAGE,"--etag",ETAG],[{"eTag":ETAG},io.BytesIO(b"")]),
            ("part.edit",["part","edit",SITE,PAGE,PART,"--etag",ETAG,"--html-file",str(body)],
                      [{"id":PART,"innerHtml":"<p>Cart</p>"},{"eTag":ETAG},{"id":PART,"innerHtml":"<p>Reviewed</p>"}])]:
            rec,old=replay(args,replies)
            evidence["sharepoint."+op]={"requetes":rec,"projectionHistorique":old}
            if op=="part.edit":
                evidence["sharepoint.part.get"]={"requetes":rec[:1],"projectionCommune":{"result":{"id":PART,"innerHtml":"<p>Cart</p>"}}}
            try:
                replay(args,(replies[:1] if op=="part.edit" else [])+[{"eTag":'"v2"'}])
            except SharePointError as error:
                assert error.details.get("status")==412
            else:raise AssertionError("legacy stale edit")
        data=b"\x00\xffA"
        source_file=tmp/"document.bin";source_file.write_bytes(data)
        rec,old=replay(["file","replace",DRIVE,FILE,"--etag",ETAG,"--source",str(source_file)],
                [{"eTag":ETAG,"file":{}},{"id":FILE}])
        assert rec[1]["sha256Corps"]==hashlib.sha256(data).hexdigest() and rec[1]["ifMatch"]==ETAG
        evidence["sharepoint.file.replace"]={"requetes":rec,"projectionHistorique":old}
        headers=Message();headers["Location"]="https://example.sharepoint.com/fixture-download"
        redirect=HTTPError("https://graph.microsoft.com"+FILE_PATH+"/content",302,"Found",headers,io.BytesIO())
        contents=io.BytesIO(data);contents.headers={"Content-Length":str(len(data))}
        target=tmp/"download.bin"
        rec,_=replay(["file","download",DRIVE,FILE,"--output",str(target)],[redirect,contents])
        assert target.read_bytes()==data and not rec[1]["avecBearer"]
        evidence["sharepoint.file.download"]={"requetes":rec,"sha256Octets":hashlib.sha256(data).hexdigest()}
    return evidence


if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("source",type=Path);p.add_argument("output",type=Path)
    a=p.parse_args()
    a.output.write_text(json.dumps(capture(a.source.resolve()),indent=2,ensure_ascii=False)+"\n")
