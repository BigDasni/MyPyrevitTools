# -*- coding: utf-8 -*-
from __future__ import unicode_literals
import clr,json,re
clr.AddReference('RevitAPI')
from Autodesk.Revit import DB
from Autodesk.Revit.DB.ExtensibleStorage import Schema,SchemaBuilder,Entity
from System import Guid,String
G=Guid('71b8129a-0e46-44cd-a8fd-3db13a170243')
B=DB.BuiltInParameter
def pt(x,y):
    return DB.XYZ(x/304.8,y/304.8,0)
def state(s):
    schema=Schema.Lookup(G)
    if schema:
        ent=s.GetEntity(schema)
        if ent.IsValid():return json.loads(ent.Get[String](schema.GetField('Data')))
    return {}
def save(s,data):
    schema=Schema.Lookup(G)
    if not schema:
        b=SchemaBuilder(G)
        b.SetSchemaName('DetailTitleBars')
        b.AddSimpleField('Data',String)
        schema=b.Finish()
    e=Entity(schema)
    e.Set[String](schema.GetField('Data'),String(json.dumps(data)))
    s.SetEntity(e)
def caption(v):
    t=v.get_Parameter(B.VIEW_DESCRIPTION)
    title=(t.AsString() or '').strip() if t else ''
    return ' '.join((title or re.sub(r'^(?:N-)?[A-Z]{2,5}-\d+\s+','',v.Name)).split())
def collect(d,s,grid):
    x,y,w,h,cols,rows,bh=grid
    cells={}
    for i in s.GetAllViewports():
        p=d.GetElement(i)
        v=d.GetElement(p.ViewId)
        if not isinstance(v,DB.ViewDrafting):continue
        a=p.GetBoxCenter()
        u=(a.X*304.8-x)/w
        z=(y-a.Y*304.8)/h
        if not(0<=u<cols and 0<=z<rows):continue
        k=(int(u),int(z))
        if k in cells:raise ValueError(u'同一格有兩張詳圖，請先將視埠中心移到不同格。\n'+v.Name)
        cells[k]=(p,p.get_Parameter(B.VIEWPORT_DETAIL_NUMBER).AsString(),caption(v))
    return cells
def typename(t):
    return t.get_Parameter(B.SYMBOL_NAME_PARAM).AsString()
def labeltype(d):
    name=u'詳圖標題框 3mm'
    for t in DB.FilteredElementCollector(d).OfClass(DB.TextNoteType):
        if typename(t)==name:return t
    t=d.GetElement(d.GetDefaultElementTypeId(DB.ElementTypeGroup.TextNoteType)).Duplicate(name)
    t.get_Parameter(B.TEXT_SIZE).Set(3.0/304.8)
    t.get_Parameter(B.TEXT_FONT).Set('Microsoft JhengHei')
    return t
def hide(d,p):
    t=d.GetElement(p.GetTypeId())
    if not t.get_Parameter(B.VIEWPORT_ATTR_SHOW_LABEL).AsInteger():return
    name=u'詳圖框 無標題 '+str(t.Id.IntegerValue)
    for i in p.GetValidTypes():
        other=d.GetElement(i)
        if typename(other)==name and other.get_Parameter(B.VIEWPORT_ATTR_SHOW_LABEL).AsInteger()==0:
            p.ChangeTypeId(i)
            return
    clone=t.Duplicate(name)
    clone.get_Parameter(B.VIEWPORT_ATTR_SHOW_LABEL).Set(0)
    p.ChangeTypeId(clone.Id)
def draw(d,s,grid,center=False,remove=False):
    prev=state(s)
    cells={} if remove else collect(d,s,grid)
    if not remove and not cells:raise ValueError(u'指定範圍內沒有詳圖視埠。')
    tx=DB.Transaction(d,u'詳圖標題框')
    tx.Start()
    try:
        for uid in prev.get('marks',[]):
            el=d.GetElement(uid)
            if el and el.OwnerViewId==s.Id and isinstance(el,(DB.TextNote,DB.DetailCurve)):
                d.Delete(el.Id)
        originals={}
        active=set(p.UniqueId for p,num,n in cells.values())
        for uid,pair in prev.get('types',{}).items():
            p=d.GetElement(uid)
            if p and p.OwnerViewId==s.Id and d.GetElement(p.GetTypeId()).UniqueId==pair[1]:
                if uid in active:originals[uid]=pair
                elif d.GetElement(pair[0]):p.ChangeTypeId(d.GetElement(pair[0]).Id)
        if remove:
            if prev:s.DeleteEntity(Schema.Lookup(G))
        else:
            x,y,w,h,cols,rows,bh=grid
            marks=[]
            tt=labeltype(d)
            def line(a,b,c,e):
                marks.append(d.Create.NewDetailCurve(s,DB.Line.CreateBound(pt(a,b),pt(c,e))).UniqueId)
            def textat(value,cx,cy,width):
                opt=DB.TextNoteOptions(tt.Id)
                opt.HorizontalAlignment=DB.HorizontalTextAlignment.Center
                opt.VerticalAlignment=DB.VerticalTextAlignment.Middle
                n=DB.TextNote.Create(d,s.Id,pt(cx,cy),value,opt)
                d.Regenerate()
                if n.Width*304.8>width-3 or n.Height*304.8>bh-2:
                    raise ValueError(u'標題超出框線，請加寬或縮短 Title on Sheet：'+value)
                marks.append(n.UniqueId)
            nw=min(18.,w*.23)
            for j in range(rows):
                bottom=y-(j+1)*h
                for yy in (bottom,bottom+bh):line(x,yy,x+w*cols,yy)
                for i in range(cols+1):line(x+i*w,bottom,x+i*w,bottom+bh)
                for i in range(cols):
                    if (i,j) not in cells:continue
                    p,num,name=cells[i,j]
                    left=x+i*w
                    orig=d.GetElement(p.GetTypeId()).UniqueId
                    hide(d,p)
                    originals.setdefault(p.UniqueId,[orig,d.GetElement(p.GetTypeId()).UniqueId])
                    if center:p.SetBoxCenter(pt(left+w/2,bottom+(h+bh)/2))
                    d.Regenerate()
                    line(left+nw,bottom,left+nw,bottom+bh)
                    textat(num,left+nw/2,bottom+bh/2,nw)
                    textat(name,left+(w+nw)/2,bottom+bh/2,w-nw)
            for i in s.GetAllViewports():
                p=d.GetElement(i)
                b=p.GetBoxOutline()
                a,c=b.MinimumPoint,b.MaximumPoint
                if c.X*304.8<=x or a.X*304.8>=x+w*cols:continue
                for j in range(rows):
                    by=y-(j+1)*h
                    if a.Y*304.8<by+bh and c.Y*304.8>by:
                        raise ValueError(u'視埠與標題框重疊，請調整範圍或位置：'+d.GetElement(p.ViewId).Name)
            save(s,dict(grid=grid,marks=marks,types=originals))
        if tx.Commit()!=DB.TransactionStatus.Committed:raise ValueError(u'無法完成標題框')
    except:
        if tx.GetStatus()==DB.TransactionStatus.Started:tx.RollBack()
        raise

