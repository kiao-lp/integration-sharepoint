"""Reviewed Graph wire requests for the Engineering site fixture."""
SITE="example.sharepoint.com,22222222-2222-4222-8222-222222222222,33333333-3333-4333-8333-333333333333"
WEB=SITE.split(",")[2]
LIST="44444444-4444-4444-8444-444444444444"
PAGE="55555555-5555-4555-8555-555555555555"
PART="66666666-6666-4666-8666-666666666666"
DRIVE="b!Engineering"
FILE="01ENGINEERINGGUIDE"
FOLDER="01ENGINEERINGFOLDER"
ETAG='"v1"'
SITE_PATH="/v1.0/sites/"+SITE
LIB="/v1.0/drives/"+DRIVE
PAGE_PATH=SITE_PATH+"/pages/"+PAGE+"/microsoft.graph.sitePage"
ITEM_PATH=SITE_PATH+"/lists/"+LIST+"/items/7"
FILE_PATH=LIB+"/items/"+FILE
SHARE_IDS={"siteId":SITE.split(",")[1],"webId":WEB}
FILE_ROW={"id":FILE,"name":"guide.docx","eTag":ETAG,"size":3,"parentReference":{"driveId":DRIVE},"sharepointIds":SHARE_IDS}


def call(op,method,path,r,p,query,body,reply,public, *, condition=None):
    return {"id":"sharepoint."+op,"resource":{"site":SITE,**r},"parameters":p,"kind":"rest",
            "method":method,"path":path,"query":query,"body":body,"reply":reply,"public":public,
            "mutation":method in ("PATCH","PUT") or op=="page.publish","etag":condition}


def cases():
    for kind in ("page","file","item"):
        entity="listItem" if kind=="item" else "driveItem"
        template='({searchTerms}) AND Path:"https://example.sharepoint.com/sites/Engineering"'
        if kind=="page":
            template+=" AND FileType:aspx"
        body={"requests":[{"query":{"queryString":"guide","queryTemplate":template},"region":"EUR","size":2,"from":0,
              "fields":["id","name","sharepointIds","parentReference"],"entityTypes":[entity]}]}
        hits=[{"hitId":"hit-1","resource":{"id":FILE,"name":"guide","sharepointIds":SHARE_IDS}}]
        result={"value":[{"hitsContainers":[{"hits":hits,"moreResultsAvailable":False}]}]}
        yield call("search."+kind,"POST","/v1.0/search/query",{"web":WEB},{"term":"guide","limit":2,"offset":0},{},body,result,
                   {"items":hits,"more":False})
    base={"id":SITE,"displayName":"Engineering"}
    page={"id":PAGE,"title":"Engineering Guide","eTag":ETAG,"publishingState":{"level":"checkout","versionId":"1.1"}}
    item={"id":"7","eTag":ETAG,"fields":{"Title":"Guide","Status":"Open"}}
    def one(op,path,r,q,result):
        return call(op,"GET",path,r,{},q,None,result,{"result":result})
    def listing(op,path,r,q,row):
        return call(op,"GET",path,r,{},{"$top":"25",**q},None,{"value":[row]},{"items":[row]})
    yield one("site.get",SITE_PATH,{},{},base)
    yield listing("site.search","/v1.0/sites",{},{"search":"Engineering"},base)
    yield listing("page.list",SITE_PATH+"/pages/microsoft.graph.sitePage",{},
                  {"$select":"id,name,title,publishingState,eTag"},page)
    yield one("page.get",PAGE_PATH,{"page":PAGE},{"$expand":"canvasLayout"},
              {**page,"canvasLayout":{"horizontalSections":[{"id":"1","columns":[{"id":"1","webparts":[{"id":PART,"innerHtml":"<p>Cart</p>"}]}]}]}})
    yield one("part.get",PAGE_PATH+"/webParts/"+PART,{"page":PAGE,"part":PART},{},{"id":PART,"innerHtml":"<p>Cart</p>"})
    yield listing("list.list",SITE_PATH+"/lists",{},{},{"id":LIST,"name":"Tasks"})
    yield listing("list.columns",SITE_PATH+"/lists/"+LIST+"/columns",{"list":LIST},{"$filter":"name eq 'Title' or name eq 'Status'"},{"id":"column","name":"Status","choice":{"choices":["Open","Done"]}})
    query={"$expand":"fields($select=Title,Status)"}
    yield listing("item.list",SITE_PATH+"/lists/"+LIST+"/items",{"list":LIST},query,item)
    yield one("item.get",ITEM_PATH,{"list":LIST,"item":"7"},query,item)
    yield call("item.edit","PATCH",ITEM_PATH+"/fields",{"list":LIST,"item":"7","etag":ETAG},
               {"fields":{"Status":"Done"}},{},{"Status":"Done"},{"Status":"Done"},{"fields":{"Status":"Done"}},condition=ETAG)
    yield listing("drive.list",SITE_PATH+"/drives",{},{},{"id":DRIVE,"name":"Engineering Library"})
    select={"$select":"id,name,size,eTag,sharepointIds,parentReference"}
    yield listing("file.list",LIB+"/items/"+FOLDER+"/children",{"drive":DRIVE,"folder":FOLDER},select,FILE_ROW)
    yield listing("file.list_root",LIB+"/root/children",{"drive":DRIVE},select,FILE_ROW)
    yield one("file.get",FILE_PATH,{"drive":DRIVE,"file":FILE},select,FILE_ROW)
    updated={**FILE_ROW,"name":"reviewed.docx","eTag":'"v2"'}
    yield call("file.rename","PATCH",FILE_PATH,{"drive":DRIVE,"file":FILE,"etag":ETAG},{"name":"reviewed.docx"},
               select,{"name":"reviewed.docx"},updated,{"result":updated},condition=ETAG)
