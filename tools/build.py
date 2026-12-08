"""Build Graph operations for the site and tenant verified by the owner."""
import json
import re
from uuid import UUID

from contract import ROOT, Package, array, choice, each, equal, fixed, integer, obj, parameter, resource, string

cfg = json.loads((ROOT / "examples/scope.json").read_text())
for name in ("tenant","web","collection"):
    assert str(UUID(cfg[name])) == cfg[name]
assert re.fullmatch(r"[a-z0-9-]+\.sharepoint\.com",cfg["hostname"])
assert re.fullmatch(r"/sites/[A-Za-z0-9_-]+",cfg["relativePath"])
assert all(re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", col) for col in cfg["columns"])
site_id = ",".join(cfg[key] for key in ("hostname","collection","web"))
site_url = "https://" + cfg["hostname"] + cfg["relativePath"]
token_url = "https://login.microsoftonline.com/" + cfg["tenant"] + "/oauth2/v2.0/token"
scheme = {"type":"oauth2","flows":{"clientCredentials":{"tokenUrl":token_url,"scopes":{}}}}
pkg = Package("sharepoint","graphApplication",scheme,"https://graph.microsoft.com",
              {"site":fixed(site_id)}, "0.2.0")
site = "/v1.0/sites/{site}"
page = site + "/pages/{page}/microsoft.graph.sitePage"
listing = site + "/lists/{list}"
entry = listing + "/items/{item}"
drive = "/v1.0/drives/{drive}"
file = drive + "/items/{file}"
guid = string(128,r"^[A-Za-z0-9_!.,-]+$")
word = string(255)
text = {"type":"string","maxLength":8192}
etag = string(192, r'^(W/)?"[A-Za-z0-9{},._:-]+"$')
ids = {"site":fixed(site_id),"page":choice(cfg["pages"]),"part":choice(cfg["parts"]),
       "list":choice(cfg["lists"]),"item":string(12,r"^[1-9][0-9]*$"),"drive":choice(cfg["drives"]),
       "file":choice(cfg["files"]),"folder":choice(cfg["folders"])}
state = obj({"level":word,"versionId":word}, [], open=True)
share_ids = obj({"siteId":fixed(cfg["collection"]),"webId":fixed(cfg["web"]),"tenantId":fixed(cfg["tenant"])},
                ["siteId","webId"],open=True)
field_values = obj({name:text for name in cfg["columns"]},[],open=True)
site_row = obj({"id":fixed(site_id),"displayName":word,"name":word},["id"],open=True)
layout_part = obj({"id":guid,"@odata.type":word,"innerHtml":text},["id"],open=True)
column = obj({"id":guid,"webparts":array(layout_part,32),"webParts":array(layout_part,32)},["id"],open=True)
section = obj({"id":guid,"columns":array(column,16)},["id"],open=True)
canvas = obj({"horizontalSections":array(section,32),"verticalSection":obj({"webparts":array(layout_part,32)},[],open=True)},[],open=True)
page_row = obj({"id":guid,"title":text,"name":word,"description":text,"eTag":etag,"@odata.etag":etag,
                "publishingState":state,"canvasLayout":canvas},["id"],open=True)
drive_row = obj({"id":ids["drive"],"name":word,"driveType":word},["id","name"],open=True)
file_row = obj({"id":guid,"name":word,"eTag":etag,"size":integer(0,2**53-1),
    "parentReference":obj({"driveId":ids["drive"]},["driveId"],open=True),"sharepointIds":share_ids},
    ["id","parentReference","sharepointIds"],open=True)
list_row = obj({"id":ids["list"],"name":word,"displayName":word},["id"],open=True)
col_row = obj({"id":guid,"name":choice(cfg["columns"]),"displayName":word,
    "text":obj({},[],open=True),"choice":obj({"choices":array(word)},[],open=True)},["id","name"],open=True)
item_row = obj({"id":ids["item"],"eTag":etag,"fields":field_values},["id","fields"],open=True)
cursor_schema = string(8192)


def params(path):
    return [("path",key,ids[key],resource(key),True) for key in re.findall(r"\{(\w+)\}",path)]


def constant_query(key,value):
    return ("query",key,fixed(value),fixed(value),True)


def operation(name,method,path, *, query=(), condition=False, resources=None, **kwargs):
    names = re.findall(r"\{(\w+)\}",path)
    res = {k:ids[k] for k in names}
    res.update(resources or {})
    args = params(path) + list(query)
    if condition:
        res["etag"] = etag
        args.append(("header","If-Match",etag,resource("etag"),True))
    pkg.operation(name,method,path,params=args,resources=res,**kwargs)


def single(name,path,schema, *, query=(), equals=(), extra=None):
    operation(name,"GET",path,query=query,response=schema,public=obj({"result":schema}),
              select={"result":""},equals=equals,resources=extra)


def collection(name,path,row, *, query=(), checks=(), extra=None):
    body = obj({"value":array(row,50),"@odata.nextLink":cursor_schema},["value"],open=True)
    operation(name,"GET",path,query=[constant_query("$top","25"),*query],response=body,
        public=obj({"items":array(row,200)}),select={"items":"/value"},page=True,rows=checks,resources=extra)


def search():
    for kind in ("page","file","item"):
        entity = "listItem" if kind == "item" else "driveItem"
        template = '({searchTerms}) AND Path:"' + site_url + '"' + (" AND FileType:aspx" if kind == "page" else "")
        requested = ["id","name","sharepointIds","parentReference"]
        search_request = obj({"entityTypes":fixed([entity]),"query":obj({"queryString":choice(cfg["searchTerms"]),
            "queryTemplate":fixed(template)}),"region":fixed(cfg["searchRegion"]),"from":integer(0,1000),
            "size":integer(1,25),"fields":fixed(requested)})
        resource_row = obj({"id":guid,"name":word,"sharepointIds":share_ids},["id","sharepointIds"],open=True)
        result_hit = obj({"hitId":word,"resource":resource_row},["resource"],open=True)
        container = obj({"hits":array(result_hit,25),"moreResultsAvailable":{"type":"boolean"}},
                         ["hits","moreResultsAvailable"],open=True)
        # Exactly one request, one result group and one hit container. All rows are checked.
        group = obj({"hitsContainers":array(container,1,1)},open=True)
        query_body = obj({"requests":array(search_request,1,1)})
        bindings = {"entityTypes":fixed([entity]),"query/queryString":parameter("term"),"query/queryTemplate":fixed(template),
                    "from":parameter("offset"),"size":parameter("limit"),"region":fixed(cfg["searchRegion"]),"fields":fixed(requested)}
        operation("search." + kind,"POST","/v1.0/search/query",file="contracts/search-" + kind + ".json",
            body=query_body,bindings={"body#/requests/0/" + k:v for k,v in bindings.items()},
            response=obj({"value":array(group,1,1)},open=True),
            public=obj({"items":array(result_hit,25),"more":{"type":"boolean"}}),
            select={"items":"/value/0/hitsContainers/0/hits","more":"/value/0/hitsContainers/0/moreResultsAvailable"},
            rows=[each("/value/0/hitsContainers/0/hits","/resource/sharepointIds/webId","web")],
            resources={"web":fixed(cfg["web"])})


digest = string(64, r"^[0-9a-f]{64}$")
drives = array(ids["drive"], 1, 1)
page_type = fixed("#microsoft.graph.sitePage")
part_type = fixed("#microsoft.graph.textWebPart")
native_binary = {"type":"string", "format":"binary"}
file_keys = {"site":ids["site"], "drives":drives, "file":ids["file"], "etag":etag, "sha256":digest}


def guard(name, version=False):
    check = {"operationId": "sharepoint.check." + name}
    if version:
        check["version"] = {"body": "/etag", "resource": "/etag"}
    return check


def checked_reads():
    fields = {**file_keys, "page":ids["page"], "part":ids["part"]}
    doc = "contracts/preflight.json"
    def read(name, path, required, response, public, select, equals, *, extra=(), bindings=None):
        path_params = [(loc, key, schema, (bindings or {}).get(key, source), req)
                       for loc,key,schema,source,req in params(path)]
        pkg.operation("check." + name, "GET", path, file=doc, resource_schema=obj(fields, required),
            params=[*path_params,*extra], response=response, public=public, select=select, equals=equals, internal=True)
    value = obj({"id":guid})
    read("site", site, ["site"], site_row, value, {"id":"/id"}, [equal("/id","site")])
    version = obj({"etag":etag})
    read("page", page, ["site","page","etag"], obj({"id":guid,"@odata.type":page_type,"eTag":etag}, open=True),
         version, {"etag":"/eTag"}, [equal("/id","page")])
    read("part", page+"/webParts/{part}", ["site","page","part"],
         obj({"id":guid,"@odata.type":part_type}, open=True), value, {"id":"/id"}, [equal("/id","part")])
    drive_id = obj({"id":guid})
    page_of_drives = obj({"value":array(obj({"id":guid}, open=True),50),"@odata.nextLink":cursor_schema}, ["value"], open=True)
    pkg.operation("check.drives","GET",site+"/drives",file=doc,internal=True,
        resource_schema=obj(fields, ["site","drives"]), params=[*params(site),constant_query("$select","id"),constant_query("$top","25")],
        page=True, response=page_of_drives, public=obj({"items":array(drive_id,1,1)}), select={"items":"/value"},
        filter_rows={"items":{"allow":"/drives","fields":{"/id":""}}})
    file_meta = obj({"id":guid,"parentReference":obj({"driveId":guid},open=True),
                     "sharepointIds":share_ids,"eTag":etag,"file":obj({}, [], open=True)}, open=True)
    file_meta["not"] = {"required":["folder"]}
    read("file", file, list(file_keys), file_meta, version, {"etag":"/eTag"},
         [equal("/id","file"),equal("/parentReference/driveId","drives/0")],
         extra=[constant_query("$select","id,parentReference,sharepointIds,eTag,file,folder")],
         bindings={"drive":resource("drives/0")})


def site_content():
    single("site.get",site,site_row,equals=[equal("/id","site")])
    collection("site.search","/v1.0/sites",site_row,query=[constant_query("search",cfg["relativePath"].split("/")[-1])],
               checks=[each("/value","/id","site")])
    collection("page.list",site + "/pages/microsoft.graph.sitePage",page_row,
               query=[constant_query("$select","id,name,title,publishingState,eTag")])
    single("page.get",page,page_row,query=[constant_query("$expand","canvasLayout")],equals=[equal("/id","page")])
    changes = obj({"@odata.type":page_type,"title":text,"description":text},["@odata.type"])
    changes["minProperties"] = 2
    operation("page.edit","PATCH",page,condition=True,body=changes,bindings={"body#/@odata.type":page_type,
              "body#/title":parameter("title"),"body#/description":parameter("description")},
              response=page_row,public=obj({"result":page_row}),select={"result":""},equals=[equal("/id","page")],
              preflight=[guard("site"),guard("page",True)])
    operation("page.publish","POST",page + "/publish",condition=True,status=204,empty=True,preflight=[guard("site"),guard("page",True)])
    part_path = page + "/webParts/{part}"
    single("part.get",part_path,layout_part,equals=[equal("/id","part")])
    operation("part.edit","PATCH",part_path,condition=True,body=obj({"@odata.type":part_type,"innerHtml":text}),
              bindings={"body#/@odata.type":part_type,"body#/innerHtml":parameter("html")},
              response=layout_part,public=obj({"result":layout_part}),select={"result":""},
              equals=[equal("/id","part")],preflight=[guard("site"),guard("part"),guard("page",True)])
    collection("list.list",site + "/lists",list_row)
    column_filter = " or ".join("name eq '" + col + "'" for col in cfg["columns"])
    collection("list.columns",listing + "/columns",col_row,query=[constant_query("$filter",column_filter)])
    columns = ",".join(cfg["columns"])
    expand = constant_query("$expand","fields($select=" + columns + ")")
    collection("item.list",listing + "/items",item_row,query=[expand])
    single("item.get",entry,item_row,query=[expand],equals=[equal("/id","item")])
    fields = obj({k:text for k in cfg["columns"]},[])
    fields["minProperties"] = 1
    operation("item.edit","PATCH",entry + "/fields",condition=True,body=fields,bindings={"body#":parameter("fields")},
              response=field_values,public=obj({"fields":field_values}),select={"fields":""})


def documents():
    collection("drive.list",site + "/drives",drive_row)
    select = constant_query("$select","id,name,size,eTag,sharepointIds,parentReference")
    collection("file.list",drive + "/items/{folder}/children",file_row,query=[select],
               checks=[each("/value","/parentReference/driveId","drive")])
    collection("file.list_root",drive + "/root/children",file_row,query=[select],
               checks=[each("/value","/parentReference/driveId","drive")])
    identity = [equal("/id","file"),equal("/parentReference/driveId","drive")]
    single("file.get",file,file_row,query=[select],equals=identity)
    operation("file.rename","PATCH",file,condition=True,query=[select],body=obj({"name":string(180,r"^[A-Za-z0-9_-][A-Za-z0-9_. -]*$")}),
        bindings={"body#/name":parameter("name")},response=file_row,public=obj({"result":file_row}),
        select={"result":""},equals=identity)
    checked = [guard("site"),guard("drives"),guard("file",True)]
    content_path = file+"/content"
    target = [("path","drive",ids["drive"],resource("drives/0"),True),
              ("path","file",ids["file"],resource("file"),True)]
    media = "application/octet-stream"
    pkg.operation("file.download","GET",content_path,resource_schema=obj(file_keys),params=target,
        response=native_binary,response_media=media,preflight=checked,redirects=1,
        artifact={"mediaType":media,"maxBytes":1048576,"sha256FromResource":"/sha256"},
        extra_responses={"302":{"description":"Private temporary download",
                                "headers":{"Location":{"schema":{"type":"string","format":"uri"}}}}})
    written = obj({"id":guid,"size":integer(0,2**53-1),"eTag":etag}, ["id"])
    pkg.operation("file.replace","PUT",content_path,resource_schema=obj(file_keys),
        params=[*target,("header","If-Match",etag,resource("etag"),True)],body=native_binary,
        request_media=media,native={"mediaType":media,"maxBytes":32768,"base64urlFromParameters":"/payload","sha256FromResource":"/sha256"},
        preflight=checked,response={**written,"additionalProperties":True},public=obj({"result":written}),select={"result":""},
        equals=[equal("/id","file")])


if __name__ == "__main__":
    search()
    checked_reads()
    site_content()
    documents()
    pkg.write()
