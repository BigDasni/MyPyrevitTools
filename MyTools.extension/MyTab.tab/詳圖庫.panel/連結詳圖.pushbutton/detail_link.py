# -*- coding: utf-8 -*-
from __future__ import unicode_literals
import os, io, json, re, hashlib
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit import DB

ROOT = u'D:\\Transfer\\詳圖資料庫\\Details_Library'
UNITS = {'mm':DB.ImportUnit.Millimeter,'cm':DB.ImportUnit.Centimeter,'m':DB.ImportUnit.Meter}

def read(path):
    with io.open(path,'r',encoding='utf-8-sig') as f:
        return json.load(f)

def resolve(selection,expected="detail-link-v1"):
    data=read(selection)
    if data.get('format')!=expected or not data.get('items'):
        raise ValueError(u'請選取由詳圖搜尋頁匯出的 Revit_Selection 清單')
    index={d['detail_id']:d for d in read(os.path.join(ROOT,'index.json'))}
    jobs=[]
    seen=set()
    for item in data['items']:
        key=item['id']
        if key in seen: continue
        seen.add(key)
        d=index[key]
        if d.get('index_warning') or item.get('review') in [u'淘汰',u'重複']:
            raise ValueError(key+u' 狀態不符')
        name=d['files'].get('dwg') or d['files']['dxf']
        path=os.path.abspath(os.path.join(ROOT,d['path'],name))
        if not path.lower().startswith(ROOT.lower()+'\\') or not path.lower().endswith(('.dwg','.dxf')):
            raise ValueError(key+u' CAD 路徑錯誤')
        with open(path,'rb') as f:
            digest=hashlib.sha256(f.read()).hexdigest()
        if digest!=d.get('cad_hash') or digest!=item['cad_hash']:
            raise ValueError(key+u' 檔案已變更，請更新索引並重新選圖')
        unit=item.get('unit')
        scale=item.get('scale')
        verified=unit in UNITS and type(scale) in (int,long) and 1<=scale<=24000
        title=re.sub(r'[\\/:{}\[\]|;<>?*~\x00-\x1f]',u'－',d['title']).strip()
        jobs.append((key,key+' '+title,path,unit if verified else 'mm',scale if verified else 1,verified))
    return jobs

def linked_path(doc,inst):
    ext=DB.ExternalFileUtils.GetExternalFileReference(doc,inst.GetTypeId())
    return DB.ModelPathUtils.ConvertModelPathToUserVisiblePath(ext.GetAbsolutePath())

def validate(doc,v,inst,path):
    if not isinstance(inst,DB.ImportInstance) or not inst.IsLinked or inst.OwnerViewId!=v.Id or not inst.ViewSpecific:
        raise ValueError('View-specific CAD link missing')
    if os.path.normcase(linked_path(doc,inst))!=os.path.normcase(path):
        raise ValueError('CAD path mismatch')
    box=inst.get_BoundingBox(v)
    if not box or box.Max.X<=box.Min.X or box.Max.Y<=box.Min.Y or inst.IsHidden(v):
        raise ValueError('No visible extents')
    return [round((box.Max.X-box.Min.X)*304.8,2),round((box.Max.Y-box.Min.Y)*304.8,2)]

def apply_links(doc,jobs):
    if doc.IsFamilyDocument or doc.IsReadOnly: raise ValueError(u'請開啟可編輯的 Revit 專案')
    family=next(t for t in DB.FilteredElementCollector(doc).OfClass(DB.ViewFamilyType) if t.ViewFamily==DB.ViewFamily.Drafting)
    views={v.Name.lower():v for v in DB.FilteredElementCollector(doc).OfClass(DB.View) if isinstance(v,DB.ViewDrafting)}
    existing={}
    for inst in DB.FilteredElementCollector(doc).OfClass(DB.ImportInstance):
        if inst.IsLinked and inst.ViewSpecific:
            try: existing[os.path.normcase(linked_path(doc,inst))]=inst
            except Exception: continue
    tx=DB.Transaction(doc,u'詳圖庫 - 建立詳圖及連結 CAD')
    tx.Start()
    rows=[]
    try:
        for key,title,path,unit,scale,verified in jobs:
            inst=existing.get(os.path.normcase(path))
            if inst is not None:
                v=doc.GetElement(inst.OwnerViewId)
                if not isinstance(v,DB.ViewDrafting):
                    raise ValueError(key+u' 已連結至其他類型視圖')
                state='existing'
            else:
                if any(n==title.lower() or n.startswith(key.lower()+' ') for n in views):
                    raise ValueError(key+u' 既有視圖未連結相同檔案，請先核對')
                v=DB.ViewDrafting.Create(doc,family.Id)
                v.Name=title
                v.Scale=scale
                doc.Regenerate()
                opts=DB.DWGImportOptions()
                opts.ThisViewOnly=True
                opts.Unit=UNITS[unit]
                opts.Placement=DB.ImportPlacement.Origin
                opts.ColorMode=DB.ImportColorMode.BlackAndWhite
                outid=clr.Reference[DB.ElementId]()
                if not doc.Link(path,opts,v,outid):
                    raise ValueError(key+' Link failed')
                doc.Regenerate()
                inst=doc.GetElement(outid.Value)
                state='created'
            size=validate(doc,v,inst,path)
            rows.append(dict(id=key,view=v.Name,view_id=v.Id.IntegerValue,instance_id=inst.Id.IntegerValue,state=state,extent_mm=size,path=path))
        if tx.Commit()!=DB.TransactionStatus.Committed: raise ValueError('Commit failed')
    except:
        if tx.GetStatus()==DB.TransactionStatus.Started: tx.RollBack()
        raise
    return rows
