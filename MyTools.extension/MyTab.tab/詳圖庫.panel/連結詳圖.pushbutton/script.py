# -*- coding: utf-8 -*-
from __future__ import unicode_literals
import os,sys
sys.path.insert(0,os.path.dirname(__file__))
from pyrevit import forms,revit,script
from detail_link import resolve, apply_links, ROOT, read
fn=forms.pick_file(file_ext='json',init_dir=ROOT,title=u'選取 Revit_Selection.json')
if not fn: script.exit()
try:
    native=read(fn).get('format')=='detail-native-v1'
    if native:
        from native_test import native_links
        jobs=resolve(fn,'detail-native-v1')
    else:
        jobs=resolve(fn)
    uncertain=[j[0] for j in jobs if not j[-1]]
    question=u'專案：{0}\n共 {1} 筆，連結母庫 CAD，已有相同連結會略過。\n不排圖、不儲存專案。'.format(revit.doc.Title,len(jobs))
    if native:
        question=question.replace(u'連結母庫 CAD',u'連結無文字副本並建立原生文字與引線')
    if uncertain:
        question+=u'\n\n{0} 筆未校尺，以毫米及 1:1 試連結，請勿直接出圖。'.format(len(uncertain))
    question+='\n\n'+', '.join(j[0] for j in jobs[:32])+u'\n\n繼續建立 Drafting Views？'
    if forms.alert(question,yes=True,no=True):
        rows=(native_links if native else apply_links)(revit.doc,jobs)
        count=sum(r['state']=='created' for r in rows)
        forms.alert(u'新增 {0} 張，已有 {1} 張。請在專案瀏覽器的詳圖檢查。'.format(count,len(rows)-count))
except Exception as ex:
    forms.alert(u'無法完成連結\n'+unicode(ex))
