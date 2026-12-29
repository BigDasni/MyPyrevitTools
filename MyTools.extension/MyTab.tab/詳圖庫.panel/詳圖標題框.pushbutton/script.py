# -*- coding: utf-8 -*-
from __future__ import unicode_literals
__doc__=u'在目前圖紙建立固定的詳圖編號與圖名框。修改圖名或編號後請更新標題框。'
import sys,os
sys.path.insert(0,os.path.dirname(__file__))
from pyrevit import forms,revit,script
from Autodesk.Revit.Exceptions import OperationCanceledException
from title_bars import DB,state,collect,draw
d=revit.doc
s=d.ActiveView
if not isinstance(s,DB.ViewSheet):
    forms.alert(u'請先開啟圖紙並退出視埠編輯。')
    script.exit()
try:
    prev=state(s)
    action=u'重新指定範圍'
    if prev:
        action=forms.CommandSwitchWindow.show([u'更新編號與名稱',action,u'移除標題框並還原視埠類型'],message=u'每張圖紙一組標題框。更新會重建本工具的框線與文字。')
        if not action:script.exit()
    if action.startswith(u'移除'):
        if forms.alert(u'移除本工具的框線與文字並還原視埠類型？視埠位置會保留。',yes=True,no=True):
            draw(d,s,None,remove=True)
    else:
        center=False
        if action.startswith(u'更新'):
            grid=prev['grid']
        else:
            fields=forms.ask_for_string(default='3,2,14',prompt=u'欄數、列數、標題框高（紙面 mm），以逗號分隔。下一步請點選可排圖區的左上角與右下角，避開圖戳。',title=u'詳圖標題框')
            if not fields:script.exit()
            a,b,c=fields.replace(u'，',',').split(',')
            cols,rows,bh=int(a),int(b),float(c)
            if not(1<=cols<=20 and 1<=rows<=20 and 8<=bh<=50):raise ValueError(u'欄、列各 1 至 20，框高 8 至 50 mm。')
            pick=revit.uidoc.Selection.PickPoint
            p=pick(u'點選排圖範圍左上角')
            q=pick(u'點選排圖範圍右下角（避開圖戳）')
            w=abs(q.X-p.X)*304.8/cols
            h=abs(q.Y-p.Y)*304.8/rows
            if w<40 or h<bh+10:raise ValueError(u'範圍過小，請減少欄列數或重選範圍。')
            grid=[min(q.X,p.X)*304.8,max(q.Y,p.Y)*304.8,w,h,cols,rows,bh]
            mode=forms.CommandSwitchWindow.show([u'只排標題，保留視埠位置',u'將詳圖置中到各格並排標題'],message=u'每格 {:.1f} × {:.1f} mm。按視埠中心判定所屬格。'.format(w,h))
            if not mode:script.exit()
            center=mode.startswith(u'將')
        cells=collect(d,s,grid)
        if not cells:raise ValueError(u'範圍內沒有詳圖。')
        lines=[u'第 {} 列 第 {} 欄    {}  {}'.format(j+1,i+1,cells[i,j][1],cells[i,j][2]) for i,j in sorted(cells,key=lambda k:k[::-1])]
        msg=u'圖紙 {}，共 {} 張詳圖。{}\n'.format(s.SheetNumber,len(lines),u'會移動視埠。' if center else u'保留視埠位置。')+'\n'.join(lines[:18])
        if prev:msg+=u'\n原有工具框線及文字將重建，手動修改的框內文字會被取代。'
        msg+=u'\n原視埠標題會隱藏。變更編號或 Title on Sheet 後請再執行更新。繼續？'
        if forms.alert(msg,yes=True,no=True):draw(d,s,grid,center)
except OperationCanceledException:
    pass
except Exception as ex:
    forms.alert(u'未完成詳圖標題框\n'+unicode(ex))

