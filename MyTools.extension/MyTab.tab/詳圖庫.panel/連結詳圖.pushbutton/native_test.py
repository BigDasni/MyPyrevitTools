# -*- coding: utf-8 -*-
from __future__ import unicode_literals
from detail_link import *
import math
DIR=os.path.join(ROOT,u'原生註記測試')
def xyz(x,y):
    return DB.XYZ(x/304.8,y/304.8,0)
def note_type(doc,size):
    name=u'羅東測試 {0} mm'.format(size)
    types=list(DB.FilteredElementCollector(doc).OfClass(DB.TextNoteType))
    for t in types:
        if t.get_Parameter(DB.BuiltInParameter.SYMBOL_NAME_PARAM).AsString()==name:
            return t
    t=doc.GetElement(doc.GetDefaultElementTypeId(DB.ElementTypeGroup.TextNoteType)).Duplicate(name)
    t.get_Parameter(DB.BuiltInParameter.TEXT_SIZE).Set(size/304.8)
    t.get_Parameter(DB.BuiltInParameter.TEXT_FONT).Set('Microsoft JhengHei')
    t.get_Parameter(DB.BuiltInParameter.TEXT_WIDTH_SCALE).Set(0.85)
    return t

def native_links(doc,jobs):
    table=read(os.path.join(DIR,'notes.json'))
    converted=[]
    for k,title,path,unit,scale,verified in jobs:
        g=os.path.join(DIR,k+'_geometry.dxf')
        for file,field in [(path,'source'),(g,'geometry')]:
            with open(file,'rb') as f:
                if hashlib.sha256(f.read()).hexdigest()!=table[k][field]:raise ValueError(k+u' 測試版本不同，請更新註記')
        converted.append(('N-'+k,'N-'+title,g,'mm',1,False))
    group=DB.TransactionGroup(doc,u'原生註記測試')
    group.Start()
    tx=None
    try:
        rows=apply_links(doc,converted)
        tx=DB.Transaction(doc,u'建立原生文字與引線')
        tx.Start()
        for r in rows:
            if r['state']!='created':continue
            v=doc.GetElement(DB.ElementId(r['view_id']))
            for a in table[r['id'][2:]]['notes']:
                vertical=a['vertical']
                opt=DB.TextNoteOptions(note_type(doc,1.5 if vertical else 1.8).Id)
                if vertical or a.get('angle'):
                    opt.Rotation=math.radians(a.get('angle',90))
                    opt.HorizontalAlignment=DB.HorizontalTextAlignment.Center
                    opt.VerticalAlignment=DB.VerticalTextAlignment.Middle
                n=DB.TextNote.Create(doc,v.Id,xyz(a['x'],a['y']),a['text'],opt)
                doc.Regenerate()
                if a['leaders']:
                    n.LeaderLeftAttachment=DB.LeaderAtachement.TopLine
                for j,(x,y,elbow) in enumerate(a['leaders']):
                    right=a.get('right') and a['right'][j]
                    l=n.AddLeader(DB.TextNoteLeaderTypes.TNLT_STRAIGHT_R if right else DB.TextNoteLeaderTypes.TNLT_STRAIGHT_L)
                    l.End=xyz(x,y)
                    l.Elbow=xyz(elbow,l.Anchor.Y*304.8)
        if tx.Commit()!=DB.TransactionStatus.Committed:raise ValueError('Text failed')
        group.Assimilate()
        return rows
    except:
        if tx and tx.GetStatus()==DB.TransactionStatus.Started:tx.RollBack()
        group.RollBack()
        raise
